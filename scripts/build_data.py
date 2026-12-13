"""
BIM 混凝土成本自動估算：把 Forma Takeoff 匯出的體積 × 最新單價，產生網頁用的 data.json。

輸入（都在 data/ 資料夾）：
  quantities.xlsx 或 quantities.csv  ← Forma Takeoff 匯出或 Revit 明細表，模型改版時覆蓋這一份就好
  model_info.json                    ← 模型名稱、備註、工地區域、各構件混凝土強度
  rebar.json                         ← 各類型構件的鋼筋比（kg/m³，練習假設）、損耗率
  changelog.json                    ← 網站更新日誌（手動維護，新的寫在最上面）

單價（自動下載，皆為政府開放資料）：
  基準價：公共工程委員會「大宗資材之混凝土價格調查」各強度、各區域單價
          （先抓工程會網站「大宗資材市場價格」每月 PDF 報表，抓不到再用開放資料 CSV；需要 pip install pypdf）
  調整：  主計總處「營造工程物價指數」水泥及其製品類指數，每月更新
  最新單價 = 基準價 × 最新月份指數 ÷ 基準價月份指數

鋼筋（練習假設）：
  鋼筋重量 = 各類型體積 × 鋼筋比，再加損耗＋搭接
  單價 = 工程會「大宗資材之鋼筋價格調查」基準價 × 主計總處「金屬製品類」指數調整

碳排（6D 永續）：
  預設採用建研所《低碳（低蘊含碳）建築評估手冊》（LEBR）附錄一 P-LCC 2022 係數（data/carbon_lebr.json）
  蘊含碳 = 體積 × 各強度預拌混凝土係數（kgCO2e/m³）＋ 含損耗的鋼筋重量 × 鋼筋係數（kgCO2e/kg）
  設環境變數 CARBON_SOURCE=moenv 可改回環境部「碳足跡排放係數」開放資料

自動維護（不要手動改）：
  versions.json      ← 偵測到 quantities 內容變動時，自動新增一個版本
  price_cache.json   ← 最近一次成功下載的價格資料，網站連不上時拿來備用
  carbon_cache.json  ← 最近一次成功下載的碳排係數，網站連不上時拿來備用

輸出：
  data.json          ← 給 index.html 讀取
"""

import csv
import hashlib
import io
import json
import os
import re
import ssl
import sys
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone

sys.stdout.reconfigure(encoding="utf-8")  # Windows 終端機預設 cp950，印不出 m³

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data")
OUTPUT_FILE = os.path.join(ROOT, "data.json")
CACHE_FILE = os.path.join(DATA_DIR, "price_cache.json")
CARBON_CACHE_FILE = os.path.join(DATA_DIR, "carbon_cache.json")
LEBR_FILE = os.path.join(DATA_DIR, "carbon_lebr.json")  # 建研所 LEBR 碳排係數（預設）

TW = timezone(timedelta(hours=8))

PCC_FILE_URL = "https://pcic.pcc.gov.tw/pwc-web/api/service/opendata-file/document/"
PCC_PRICE_URL = PCC_FILE_URL + urllib.parse.quote("預拌混凝土.csv")
PCC_HOST = urllib.parse.urlparse(PCC_FILE_URL).hostname
PCC_HINT = "（GitHub 的主機在海外，工程會網站常連不上；在自己電腦執行一次 build_data.py 再上傳即可更新）"
PCC_REBAR_URL = PCC_FILE_URL + urllib.parse.quote("鋼筋.csv")  # data.gov.tw/dataset/6820
# 開放資料 CSV 常常好幾個月沒更新；工程會網站「大宗資材市場價格」(tec0404a) 每月都會放新的 PDF 報表，比 CSV 新很多
PCC_API = "https://pcic.pcc.gov.tw/pwc-web/api/service/"
PCC_REPORT_TYPES = ["B", "C"]  # B 預拌混凝土價格趨勢、C 鋼筋價格趨勢（網頁下拉選單的代碼）
DGBAS_INDEX_URL = "https://ws.dgbas.gov.tw/001/Upload/461/relfile/11525/230553/pr0501a1m.xml"
INDEX_ITEM = "水泥及其製品類"
REBAR_INDEX_ITEM = "金屬製品類"
# 模板與磚沒有政府公布的單價，用 data/rates.json 的基準價 × 主計總處個別項目指數調整。
# 先找個別項目，指數檔沒有個別項目時退回所屬的中分類
EXTRA_INDEX_ITEMS = {
    "formwork": ["普通模板", "木材及其製品類", "木材"],
    "brick": ["瓦片及紅磚", "紅磚", "磚瓦瓷類", "磚"],
}
# 預設 api_key 是政府資料開放平臺（data.gov.tw/dataset/28176）公開的共用金鑰，每天全部使用者合計只能呼叫 5000 次，
# 常常被用完；到 data.moenv.gov.tw 註冊自己的金鑰後，設成環境變數 MOENV_API_KEY（GitHub 放在 Secrets）就會改用自己的
MOENV_PUBLIC_KEY = "4c89a32a-a214-461b-bf29-30ff32a61a8a"
CFP_URL = ("https://data.moenv.gov.tw/api/v2/cfp_p_02?api_key=" + (os.environ.get("MOENV_API_KEY") or MOENV_PUBLIC_KEY)
           + "&limit=1000&offset={offset}&format=CSV")
# 只取一般預拌混凝土，例如「預拌混凝土(280 kgf/cm2)」；水中、自充填、加飛灰爐石等特殊配比不算
CFP_CONCRETE = re.compile(r"^預拌混凝土\((\d{2,3})\s*kgf/cm2\)$")
CARBON_REBAR_KEY = "rebar"  # carbon_cache.json 裡放鋼筋係數的欄位，其他欄位都是混凝土強度

DEFAULT_GRADE = "280"
DEFAULT_REGION = "北區"
HISTORY_MONTHS = 12

# Takeoff 匯出的欄位名稱可能是中文或英文，這裡列出可接受的名稱
# 新版 Takeoff 有時匯出簡體欄位名稱，一併接受（網頁 index.html 的上傳也用同一套規則）
COLUMN_ALIASES = {
    "category": ["計量類型", "類別", "構件類別", "计量类型", "类别", "构件类别", "Takeoff type", "Category", "Classification"],
    "spec": ["材質", "規格", "材料", "材质", "规格", "Material"],
    "volume": ["體積 (M3)", "體積", "體積(m3)", "體積 (m³)", "体积 (M3)", "体积", "体积(m3)", "Volume (M3)", "Volume"],
    "count": ["個數", "个数", "Count"],  # Takeoff 詳細資料一列就是一個構件，沒有這欄時每列算 1 個
    "item": ["行項名稱", "行项名称", "Item name"],  # 只取「體積」這個行項，避免日後加了面積等行項被加進來
    "type": ["類型", "族群與類型", "类型", "族与类型", "Type"],  # 例如 45X75、30cm，用來對照鋼筋比
}
VOLUME_ITEMS = {"體積", "体积", "volume"}
# Takeoff「Inventory」摘要頁：名稱欄是「樓板 - 體積」這種行項，數量欄是體積
SUMMARY_ALIASES = {
    "name": ["名稱", "名称", "Name"],
    "quantity": ["數量", "数量", "Quantity"],
    "count": ["實例", "实例", "Instances", "Count"],
    "unit": ["單位", "单位", "Unit"],
}
DETAIL_SHEETS = ("詳細資料", "詳細資訊", "详细信息", "详细资料", "Details")

# 把 Revit/Takeoff 的類別名稱歸到四大類
CATEGORY_KEYWORDS = {
    "floors": ["樓板", "楼板", "板", "floor", "slab"],
    "columns": ["柱", "column"],
    "beams": ["梁", "樑", "構架", "构架", "framing", "beam"],
    "walls": ["牆", "墙", "wall"],
}

logs = []


def log(tag, msg):
    now = datetime.now(TW).strftime("%H:%M:%S")
    # 網頁用 innerHTML 顯示紀錄，「<urlopen error ...>」這種角括號會被當成標籤吃掉，所以換成全形
    msg = str(msg).replace("<", "＜").replace(">", "＞")
    logs.append({"time": now, "tag": tag, "msg": msg})
    print(f"[{now}] {tag} {msg}")


def today():
    # BUILD_DATE 只用來測試（模擬不同日期執行），平常不用設定
    return os.environ.get("BUILD_DATE") or datetime.now(TW).strftime("%Y-%m-%d")


def load_model_info():
    path = os.path.join(DATA_DIR, "model_info.json")
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def load_rebar_config():
    path = os.path.join(DATA_DIR, "rebar.json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def load_changelog():
    path = os.path.join(DATA_DIR, "changelog.json")
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return json.load(f)


# ---------- 讀取 Takeoff 匯出檔 ----------

def rows_to_table(rows):
    rows = [r for r in rows if any(r)]
    if len(rows) < 2:
        return []
    header, body = rows[0], rows[1:]
    return [dict(zip(header, r)) for r in body]


def read_tables(path):
    """回傳每一頁的表格，逐構件明細頁排最前面。"""
    if path.endswith(".xlsx"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        # Takeoff 匯出檔第一頁是摘要，逐構件明細在「詳細資料 - …」（簡體版「详细信息 - …」）那一頁
        sheets = sorted(wb.worksheets, key=lambda ws: not ws.title.startswith(DETAIL_SHEETS))
        tables = [rows_to_table([[("" if c is None else str(c)).strip() for c in r]
                                 for r in ws.iter_rows(values_only=True)]) for ws in sheets]
    else:
        with open(path, encoding="utf-8-sig", newline="") as f:
            tables = [rows_to_table([[c.strip() for c in r] for r in csv.reader(f)])]
    return [t for t in tables if t]


def summary_to_table(table):
    """摘要頁轉成一般明細格式：「樓板 - 體積」那列的數量就是樓板體積。"""
    def get(row, field):
        for name in SUMMARY_ALIASES[field]:
            if row.get(name):
                return row[name]
        return None
    out = []
    for row in table:
        m = re.match(r"^(.+?)\s*[-－–]\s*(體積|体积|volume)\s*$", get(row, "name") or "", re.I)
        if not m:
            continue
        unit = (get(row, "unit") or "").lower()
        if unit and not re.search(r"m3|m³|立方", unit):
            continue
        out.append({"計量類型": m.group(1), "體積 (M3)": get(row, "quantity") or "0", "個數": get(row, "count") or "0"})
    return out


def pick(row, field):
    for name in COLUMN_ALIASES[field]:
        if name in row and row[name] != "":
            return row[name]
    return None


# 磚牆只有面積，成本在網頁的「計算成果與分區」算，這裡不當混凝土
BRICK_WORDS = ["磚", "砖", "brick", "masonry"]


def classify(category):
    text = (category or "").lower()
    if any(w in text for w in BRICK_WORDS):
        return None
    for key, words in CATEGORY_KEYWORDS.items():
        if any(w in text for w in words):
            return key
    return None


def parse_grade(text):
    m = re.search(r"(\d{3})\s*kgf", text or "")
    return m.group(1) if m else None


def normalize_type(text):
    """「45 x 75」「45×75」都當成 45X75；「30 CM」當成 30cm。"""
    text = re.sub(r"\s+", "", text or "").upper().replace("×", "X")
    return re.sub(r"CM$", "cm", text)


def to_number(value):
    return float(re.sub(r"[^\d.\-]", "", value or "0") or 0)


def parse_rows(rows, grades):
    elements, types = {}, {}
    for row in rows:
        item = pick(row, "item")
        if item and item.strip().lower() not in VOLUME_ITEMS:
            continue
        key = classify(pick(row, "category"))
        if not key:
            continue
        spec = pick(row, "spec") or ""
        # Takeoff 匯出檔沒有混凝土強度，可在 model_info.json 的 "grades" 指定，例如 {"columns": "350"}
        grade = parse_grade(spec) or str(grades.get(key, DEFAULT_GRADE))
        el = elements.setdefault(key, {
            "volume": 0.0, "count": 0, "grade": grade,
            "spec": spec or f"{grade} kgf/cm² 預拌混凝土",
        })
        volume = to_number(pick(row, "volume"))
        count = int(to_number(pick(row, "count") or "1"))
        el["volume"] += volume
        el["count"] += count
        # 同一類型分布在不同樓層，合併成一列，之後用來對照鋼筋比
        t = types.setdefault((key, normalize_type(pick(row, "type"))), {"volume": 0.0, "count": 0})
        t["volume"] += volume
        t["count"] += count

    return elements, types


def load_quantities(grades):
    for name in ("quantities.xlsx", "quantities.csv"):
        path = os.path.join(DATA_DIR, name)
        if os.path.exists(path):
            break
    else:
        raise FileNotFoundError("找不到 data/quantities.xlsx 或 data/quantities.csv")

    with open(path, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()[:12]

    tables = read_tables(path)
    for table in tables + [summary_to_table(t) for t in tables]:
        elements, types = parse_rows(table, grades)
        if elements:
            break
    else:
        raise ValueError(f"{name} 裡找不到樓板、柱、梁或牆的體積，請確認欄位名稱")

    for el in elements.values():
        el["volume"] = round(el["volume"], 2)

    log("TAKEOFF", f"讀取 {name}：{len(elements)} 類構件，總體積 {sum(e['volume'] for e in elements.values()):,.2f} m³")
    return digest, elements, types


# ---------- 單價（政府開放資料） ----------

def ssl_context():
    # 政府網站常漏送中繼憑證，所以額外載入 scripts/certs/ 裡的 TWCA 中繼憑證；仍是完整驗證
    # 主計總處 2026 年改用「TWCA CYBER Root CA」，舊版 Windows 沒有這張根憑證，有裝 certifi 就一併載入
    ctx = ssl.create_default_context()
    try:
        import certifi
        ctx.load_verify_locations(cafile=certifi.where())
    except ImportError:
        pass
    cert_dir = os.path.join(ROOT, "scripts", "certs")
    for name in sorted(os.listdir(cert_dir)):
        if name.endswith(".pem"):
            ctx.load_verify_locations(cafile=os.path.join(cert_dir, name))
    return ctx


def fetch_missing_intermediate(host):
    """網站換憑證、又漏送中繼憑證時，照憑證裡寫的「CA Issuers」網址把中繼憑證抓回來存到 scripts/certs/。
    抓回來的憑證還是要能接到受信任的根憑證才會通過驗證，所以不會降低安全性。"""
    import socket
    from cryptography import x509
    from cryptography.x509.oid import AuthorityInformationAccessOID, ExtensionOID

    # 先不驗證地拿到網站憑證，只為了讀出中繼憑證的下載網址
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    with socket.create_connection((host, 443), timeout=30) as sock:
        with ctx.wrap_socket(sock, server_hostname=host) as tls:
            leaf = x509.load_der_x509_certificate(tls.getpeercert(binary_form=True))

    aia = leaf.extensions.get_extension_for_oid(ExtensionOID.AUTHORITY_INFORMATION_ACCESS).value
    url = next(d.access_location.value for d in aia
               if d.access_method == AuthorityInformationAccessOID.CA_ISSUERS)
    with urllib.request.urlopen(url, timeout=60) as res:
        raw = res.read()
    pem = raw.decode() if raw.startswith(b"-----") else ssl.DER_cert_to_PEM_cert(raw)

    name = re.sub(r"[^\w.-]", "_", os.path.basename(urllib.parse.urlparse(url).path)).rsplit(".", 1)[0]
    with open(os.path.join(ROOT, "scripts", "certs", f"auto_{name}.pem"), "w") as f:
        f.write(pem)
    log("CERT", f"{host} 憑證缺中繼憑證，已自動從 {url} 補上")


unreachable_hosts = set()  # 這次執行已經連不上的網站，同一個網站不再重試，省下每次 60 秒的等待


def download(url):
    host = urllib.parse.urlparse(url).hostname
    if host in unreachable_hosts:
        raise ConnectionError(f"{host} 剛才已連線逾時，這次略過")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (bim-concrete-cost)"})
    try:
        with urllib.request.urlopen(req, timeout=60, context=ssl_context()) as res:
            return res.read()
    except (urllib.error.URLError, TimeoutError) as e:
        reason = getattr(e, "reason", e)
        if isinstance(reason, TimeoutError):
            unreachable_hosts.add(host)
            raise ConnectionError(f"連線 {host} 逾時") from e
        if not isinstance(reason, ssl.SSLCertVerificationError):
            raise
        fetch_missing_intermediate(host)
    with urllib.request.urlopen(req, timeout=60, context=ssl_context()) as res:
        return res.read()


def post_json(url, body):
    req = urllib.request.Request(url, data=json.dumps(body).encode("utf-8"), method="POST", headers={
        "Content-Type": "application/json", "Accept": "application/json, */*",
        "User-Agent": "Mozilla/5.0 (bim-concrete-cost)"})
    with urllib.request.urlopen(req, timeout=60, context=ssl_context()) as res:
        return res.read()


def fetch_survey_reports():
    """工程會網站「大宗資材市場價格」：回傳 {'concrete': (月份, PDF 文字), 'rebar': (月份, PDF 文字)}，各取最新一期。
    流程同網頁：查詢清單 → getFileManual 拿 cipherId → adm-files/downloadFile 下載 PDF。"""
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError("沒有安裝 pypdf（pip install pypdf），讀不了工程會的 PDF 報表")
    if PCC_HOST in unreachable_hosts:
        raise ConnectionError(f"{PCC_HOST} 剛才已連線逾時，這次略過")
    now = datetime.now(TW)
    start = f"{now.year - 1}-{now.month:02d}-01T00:00:00.000Z"
    end = f"{now.year}-{now.month:02d}-01T00:00:00.000Z"
    body = {"tecPrice": PCC_REPORT_TYPES, "publicReportTypeList": PCC_REPORT_TYPES, "yearMonthStart": start, "yearMonthEnd": end}
    try:
        rows = json.loads(post_json(PCC_API + "tec-material-prices/tec0404/queryYearMonth?page=0&size=50", body))["content"]
    except (urllib.error.URLError, TimeoutError) as e:
        if isinstance(getattr(e, "reason", e), TimeoutError):
            unreachable_hosts.add(PCC_HOST)
            raise ConnectionError(f"連線 {PCC_HOST} 逾時") from e
        raise
    out = {}
    for kind, name in (("concrete", "預拌混凝土"), ("rebar", "鋼筋")):
        found = sorted((r for r in rows if name in (r.get("publicReportTypeName") or "")),
                       key=lambda r: (r["year"], r["month"]), reverse=True)
        if not found:
            continue
        r = found[0]
        files = json.loads(download(PCC_API + f"tec-material-bias/getFileManual/{r['tecMaterialBiasId']}"))
        pdf = post_json(PCC_API + "adm-files/downloadFile", {"id": files[0]["cipherId"]})
        text = "\n".join(pg.extract_text(extraction_mode="layout") or "" for pg in PdfReader(io.BytesIO(pdf)).pages)
        out[kind] = (f"{r['year']}-{r['month']:02d}", text)
    return out


REGIONS = ("北區", "中區", "南區", "花蓮", "台東")


def parse_concrete_report(text, region):
    """預拌混凝土價格調查 PDF：每個品項一組（北區、中區、南區、花蓮、台東各一行），品項名稱夾在這幾行中間。
    以「北區」那一行切組，組內找 xxxkgf/cm2 當強度，取指定區域的價格。"""
    groups, cur = [], None
    for line in text.splitlines():
        if re.search(r"北區\s+[\d,]+", line):
            cur = {"text": "", "prices": {}}
            groups.append(cur)
        if cur is None:
            continue
        cur["text"] += line
        m = re.search(r"(" + "|".join(REGIONS) + r")\s+([\d,]+)\s", line + " ")
        if m:
            cur["prices"][m.group(1)] = to_number(m.group(2))
    prices = {}
    for g in groups:
        if "預拌混凝土材料費" not in g["text"] or region not in g["prices"]:
            continue
        grade = re.search(r"(\d{3})\s*kgf", g["text"])
        if grade:
            prices[grade.group(1)] = g["prices"][region]
    return prices


def parse_rebar_report(text, region, spec):
    """鋼筋價格調查 PDF：一行一個品項「產品，鋼筋，SD420W，熱軋，D32mm， T 北區 中區 南區」。同規格取最細的。"""
    header = next((l for l in text.splitlines() if "北區" in l and "中區" in l), "")
    cols = [r for r in sorted(REGIONS, key=lambda r: header.find(r)) if header.find(r) >= 0]
    found = []
    for line in text.splitlines():
        m = re.search(r"(產品，鋼筋，[^，]+，[^，]+，D(\d+)mm)，?\s+T\s+([\d,\s]+)", line)
        if not m or f"，{spec}，" not in m.group(1) + "，" or region not in cols:
            continue
        nums = re.findall(r"[\d,]+", m.group(3))
        i = cols.index(region)
        if i < len(nums):
            found.append((int(m.group(2)), m.group(1) + "，工地交貨", to_number(nums[i])))
    if not found:
        return None
    _, item, price = min(found)
    return item, price


def roc_to_month(roc):
    """民國年月 11504 → 2025-04"""
    roc = roc.strip()
    return f"{int(roc[:-2]) + 1911}-{roc[-2:]}"


def decode_csv(raw):
    # 工程會的檔案有時是 UTF-8、有時是 Big5
    for enc in ("utf-8-sig", "big5"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("無法辨識 CSV 編碼")


def fetch_base_prices(region):
    """工程會預拌混凝土價格調查：回傳 (基準月份, {強度: 單價})，只取最新一期、指定區域。"""
    text = decode_csv(download(PCC_PRICE_URL))

    by_period = {}
    for row in csv.DictReader(io.StringIO(text)):
        item = row.get("調查項目", "")
        if "預拌混凝土材料費" not in item or row.get("調查地區", "").strip() != region:
            continue
        grade = parse_grade(item)
        if grade:
            by_period.setdefault(roc_to_month(row["調查時間"]), {})[grade] = to_number(row["價格"])

    if not by_period:
        raise ValueError(f"價格檔裡找不到「{region}」的預拌混凝土資料")
    period = max(by_period)
    return period, by_period[period]


def fetch_rebar_base_price(region, spec):
    """工程會鋼筋價格調查（元/T）：回傳 (基準月份, 調查項目, 單價)，只取最新一期、指定區域。
    同一規格有好幾種直徑時取最細的，比較接近梁柱常用的竹節鋼筋。"""
    text = decode_csv(download(PCC_REBAR_URL))

    found = []
    for row in csv.DictReader(io.StringIO(text)):
        item = row.get("調查項目", "")
        price = (row.get(region) or "").strip()
        m = re.search(r"D(\d+)mm", item)
        if f"，{spec}，" not in item or not price or not m:
            continue
        found.append((roc_to_month(row["調查時間"]), -int(m.group(1)), item, to_number(price)))

    if not found:
        raise ValueError(f"鋼筋價格檔裡找不到「{region}」的 {spec}")
    period, _, item, price = max(found)
    return period, item, price


def fetch_price_indices():
    """主計總處營造工程物價指數：回傳 {類別: {"2026-08": 123.24, ...}}（水泥及其製品類、金屬製品類，原始值）。"""
    root = ET.fromstring(download(DGBAS_INDEX_URL))
    indices = {INDEX_ITEM: {}, REBAR_INDEX_ITEM: {}}
    for obs in root.iter("Obs"):
        if obs.findtext("TYPE") != "原始值":
            continue
        item = obs.findtext("Item") or ""
        value = (obs.findtext("Item_VALUE") or "").strip()
        for name, series in indices.items():
            if name in item and value:
                y, m = obs.findtext("TIME_PERIOD").split("M")
                series[f"{y}-{m}"] = float(value)
    for name, series in indices.items():
        if not series:
            raise ValueError(f"物價指數檔裡找不到「{name}」")
    return indices, extra_indices(root)


def extra_indices(root):
    """模板、紅磚用的指數：{"formwork": {"name": "普通模板", "series": {...}}, ...}，找不到的略過。"""
    # 指數檔的項目名稱可能帶編號（例如「11.瓦片及紅磚」），所以先比完全相同，再比「包含」
    by_item = {}
    for obs in root.iter("Obs"):
        if obs.findtext("TYPE") != "原始值":
            continue
        item = (obs.findtext("Item") or "").strip()
        value = (obs.findtext("Item_VALUE") or "").strip()
        if item and value:
            y, m = obs.findtext("TIME_PERIOD").split("M")
            by_item.setdefault(item, {})[f"{y}-{m}"] = float(value)
    found = {}
    for key, names in EXTRA_INDEX_ITEMS.items():
        for name in names:
            item = name if name in by_item else next((i for i in by_item if name in i), None)
            if item:
                # 「(三)磚瓦瓷類(指數基期：民國110年=100)」→「磚瓦瓷類」
                label = re.sub(r"^\([一二三四五六七八九十]+\)|\(指數基期.*\)$", "", item).strip()
                found[key] = {"name": label or item, "series": by_item[item]}
                break
    if len(found) < len(EXTRA_INDEX_ITEMS):
        log("INFO", "物價指數檔裡有的項目：" + "、".join(by_item))
    return found


def load_price_data(region, rebar_spec):
    cache = {}
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            cache = json.load(f)

    try:
        base_period, base_prices = fetch_base_prices(region)
        log("PRICE", f"工程會基準價（{base_period}・{region}）280 kgf = NT$ {base_prices.get('280', 0):,.0f}")
        if cache.get("region") == region and base_period < cache.get("base_period", ""):
            log("PRICE", f"工程會開放資料只到 {base_period}，比快取的 {cache['base_period']} 舊，保留快取")
        else:
            cache.update({"region": region, "base_period": base_period, "base_prices": base_prices})
    except Exception as e:
        if cache.get("region") != region:
            raise
        log("WARN", f"工程會價格下載失敗（{e}），改用上次的資料"
                    + (PCC_HINT if os.environ.get("GITHUB_ACTIONS") and PCC_HOST in str(e) else ""))

    # 再看工程會網站的每月 PDF 報表，比開放資料新就用它
    reports = {}
    try:
        reports = fetch_survey_reports()
    except Exception as e:
        log("WARN", f"工程會「大宗資材市場價格」報表下載失敗（{e}），沿用開放資料或上次的資料")
    if "concrete" in reports:
        period, text = reports["concrete"]
        prices = parse_concrete_report(text, region)
        if not prices.get("280"):
            log("WARN", f"工程會 {period} 預拌混凝土報表讀不到{region} 280 kgf 價格，略過")
        elif cache.get("region") == region and period < cache.get("base_period", ""):
            log("PRICE", f"工程會報表最新 {period}，比目前的 {cache['base_period']} 舊，保留")
        else:
            cache.update({"region": region, "base_period": period, "base_prices": prices})
            log("PRICE", f"工程會大宗資材報表（{period}・{region}）280 kgf = NT$ {prices['280']:,.0f}")

    rebar = cache.setdefault("rebar", {})
    if "rebar" in reports:
        period, text = reports["rebar"]
        got = parse_rebar_report(text, region, rebar_spec)
        if not got:
            log("WARN", f"工程會 {period} 鋼筋報表讀不到{region} {rebar_spec}，略過")
        elif rebar.get("region") == region and "base_price" in rebar and period < rebar.get("base_period", ""):
            log("REBAR", f"工程會鋼筋報表最新 {period}，比目前的 {rebar['base_period']} 舊，保留")
        else:
            rebar.update({"region": region, "base_period": period, "item": got[0], "base_price": got[1]})
            log("REBAR", f"工程會大宗資材報表（{period}・{region}）{got[0]} = NT$ {got[1]:,.0f} / T")
    try:
        period, item, price = fetch_rebar_base_price(region, rebar_spec)
        log("REBAR", f"工程會鋼筋基準價（{period}・{region}）{item} = NT$ {price:,.0f} / T")
        if rebar.get("region") == region and "base_price" in rebar and period < rebar.get("base_period", ""):
            log("REBAR", f"工程會鋼筋開放資料只到 {period}，比快取的 {rebar['base_period']} 舊，保留快取")
        else:
            rebar.update({"region": region, "base_period": period, "item": item, "base_price": price})
    except Exception as e:
        # 鋼筋單價抓不到不中斷，混凝土照常計算
        if rebar.get("region") == region and "base_price" in rebar:
            log("WARN", f"工程會鋼筋價格下載失敗（{e}），改用上次的資料"
                    + (PCC_HINT if os.environ.get("GITHUB_ACTIONS") and PCC_HOST in str(e) else ""))
        else:
            rebar.pop("base_price", None)
            log("WARN", f"工程會鋼筋價格下載失敗（{e}），也沒有快取，改用 rebar.json 的參考價")

    try:
        indices, extra = fetch_price_indices()
        index = indices[INDEX_ITEM]
        latest = max(index)
        log("PRICE", f"主計總處水泥類指數 最新 {latest} = {index[latest]}")
        log("REBAR", f"主計總處金屬製品類指數 最新 {latest} = {indices[REBAR_INDEX_ITEM].get(latest)}")
        cache["index"] = index
        rebar["index"] = indices[REBAR_INDEX_ITEM]
        for key, label in (("formwork", "模板"), ("brick", "紅磚")):
            if key in extra:
                s = extra[key]["series"]
                log("PRICE", f"主計總處{extra[key]['name']}指數（{label}用）最新 {max(s)} = {s[max(s)]}")
            else:
                log("WARN", f"物價指數檔裡找不到{label}用的指數，{label}單價不調整")
        if extra:
            cache["extra_index"] = extra
    except Exception as e:
        if "index" not in cache:
            raise
        log("WARN", f"物價指數下載失敗（{e}），改用上次的資料")

    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)
    return cache


def prices_for(month, cache):
    """把基準價依指數換算到指定月份。基準月份沒有指數時，直接用基準價。"""
    index = cache["index"]
    base_idx = index.get(cache["base_period"])
    ratio = index[month] / base_idx if base_idx and month in index else 1.0
    return {g: round(p * ratio) for g, p in cache["base_prices"].items()}


def cost_of(elements, prices):
    fallback = prices.get(DEFAULT_GRADE) or next(iter(prices.values()))
    return sum(el["volume"] * prices.get(el["grade"], fallback) for el in elements.values())


# ---------- 鋼筋（練習假設） ----------

def rebar_price_for(month, cache, fallback_price):
    """回傳 (元/T, 是否為政府資料)。鋼筋基準價依金屬製品類指數換算到指定月份。"""
    rebar = cache.get("rebar", {})
    if "base_price" not in rebar:
        return fallback_price, False
    index = rebar.get("index", {})
    base_idx = index.get(rebar["base_period"])
    ratio = index[month] / base_idx if base_idx and month in index else 1.0
    return round(rebar["base_price"] * ratio), True


def rebar_of(types, config):
    """各類型體積 × 鋼筋比，回傳每列明細（重量單位：公噸，未含損耗）。"""
    rows = []
    for (key, type_name), t in types.items():
        ratio = config["ratios"].get(key, {}).get(type_name)
        if ratio is None:
            log("WARN", f"rebar.json 沒有 {key} {type_name or '（無類型）'} 的鋼筋比，這列鋼筋以 0 計")
            ratio = 0
        rows.append({
            "category": key, "type": type_name, "count": t["count"],
            "volume": round(t["volume"], 2), "ratio": ratio,
            "weight_t": round(t["volume"] * ratio / 1000, 2),
        })
    return rows


def rebar_summary(types, config, cache, month, previous, concrete_cost):
    rows = rebar_of(types, config)
    net = sum(r["weight_t"] for r in rows)
    gross = net * (1 + config["loss_rate"])
    price, official = rebar_price_for(month, cache, config["fallback_price"])
    previous_price, _ = rebar_price_for(previous, cache, config["fallback_price"])
    cost = round(gross * price)
    rc = cache.get("rebar", {})
    index = rc.get("index", {})
    log("REBAR", f"鋼筋 {net:,.1f} t，含損耗 {config['loss_rate']:.0%} 為 {gross:,.1f} t，"
                 f"× NT$ {price:,} / T = NT$ {cost:,}")
    return {
        "rows": rows,
        "net_weight_t": round(net, 1),
        "loss_rate": config["loss_rate"],
        "loss_note": config.get("loss_note", ""),
        "gross_weight_t": round(gross, 1),
        "price": price,
        "previous_price": previous_price,  # 上個月單價，網頁算「本月成本變動」用
        "is_official": official,
        "price_month": month if official else None,
        "base_period": rc.get("base_period") if official else None,
        "base_price": rc.get("base_price") if official else None,
        "base_index": index.get(rc.get("base_period")) if official else None,
        "latest_index": index.get(month) if official else None,
        "item": rc.get("item") if official else None,
        "source": ("工程會「大宗資材之鋼筋價格調查」× 主計總處營造工程物價指數「金屬製品類」"
                   if official else "參考市場行情，非政府資料"),
        "price_note": config.get("price_note", "") if official else "",
        "assumption": config.get("_說明", ""),
        "cost": cost,
        "concrete_cost": concrete_cost,
        "total_cost": concrete_cost + cost,
    }


# ---------- 碳排係數（環境部開放資料） ----------

def fetch_carbon_factors(rebar_spec):
    """回傳 ({強度: {"factor": kgCO2e/m³, "year": 公告年, "source": 公告單位}}, 鋼筋係數)。
    同一強度有多筆時取最新年份；同一年有多筆時取平均。"""
    rows, offset = [], 0
    while True:
        text = download(CFP_URL.format(offset=offset)).decode("utf-8-sig")
        # 額度用完時，環境部仍回 HTTP 200，內容只有一句「…每日呼叫API的次數不可大於5000次。」
        if "name" not in text.split("\n", 1)[0]:
            if "次數" in text or "API" in text:
                raise ValueError("環境部 API 今日呼叫次數已滿（共用金鑰每天 5000 次）；"
                                 "可到 data.moenv.gov.tw 註冊自己的金鑰，設成環境變數 MOENV_API_KEY")
            raise ValueError(f"環境部回傳的不是係數表：{text[:60]}")
        page = list(csv.DictReader(io.StringIO(text)))
        rows += page
        if len(page) < 1000:
            break
        offset += 1000

    found = {}
    for row in rows:
        m = CFP_CONCRETE.match(row.get("name", "").strip())
        if not m or "m3" not in row.get("unit", ""):
            continue
        year = int(row["announcementyear"])
        best = found.get(m.group(1))
        if best is None or year > best["year"]:
            found[m.group(1)] = {"year": year, "values": [float(row["coe"])], "sources": {row["departmentname"]}}
        elif year == best["year"]:
            best["values"].append(float(row["coe"]))
            best["sources"].add(row["departmentname"])

    if not found:
        raise ValueError("碳足跡係數檔裡找不到預拌混凝土")
    concrete = {g: {"factor": round(sum(f["values"]) / len(f["values"]), 1), "year": f["year"],
                    "source": "、".join(sorted(f["sources"]))}
                for g, f in sorted(found.items(), key=lambda kv: int(kv[0]))}
    return concrete, pick_rebar_factor(rows, rebar_spec)


def pick_rebar_factor(rows, spec):
    """鋼筋係數（kgCO2e/kg）：優先取品名含規格（例如 SD420W）的鋼筋，沒有才用不分型號的鋼筋。
    取最新公告年份，同年多筆取平均；不鏽鋼等特殊鋼材不算。"""
    rebar = [r for r in rows if "鋼筋" in r.get("name", "") and "不鏽鋼" not in r["name"]
             and "kg" in r.get("unit", "")]
    candidates = [r for r in rebar if spec in r["name"]] or rebar
    if not candidates:
        return None
    year = max(int(r["announcementyear"]) for r in candidates)
    latest = [r for r in candidates if int(r["announcementyear"]) == year]
    return {
        "factor": round(sum(float(r["coe"]) for r in latest) / len(latest), 3),
        "name": "、".join(sorted({r["name"] for r in latest})),
        "year": year,
        "source": "、".join(sorted({r["departmentname"] for r in latest})),
    }


def load_carbon_factors(rebar_spec):
    """回傳 (混凝土各強度係數, 鋼筋係數或 None)。
    預設用建研所 LEBR 的係數（data/carbon_lebr.json）；環境變數 CARBON_SOURCE=moenv 時改用環境部開放資料。"""
    if os.environ.get("CARBON_SOURCE", "lebr").lower() != "moenv":
        return load_lebr_factors()
    try:
        factors, rebar = fetch_carbon_factors(rebar_spec)
        with open(CARBON_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump({**factors, CARBON_REBAR_KEY: rebar}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        if not os.path.exists(CARBON_CACHE_FILE):
            raise
        log("WARN", f"碳排係數下載失敗（{e}），改用上次的資料")
        with open(CARBON_CACHE_FILE, encoding="utf-8") as f:
            factors = json.load(f)
        rebar = factors.pop(CARBON_REBAR_KEY, None)
    f280 = factors.get(DEFAULT_GRADE)
    if f280:
        log("CARBON", f"環境部碳足跡係數 280 kgf = {f280['factor']} kgCO2e/m³（{f280['year']} 年公告）")
    if rebar:
        log("CARBON", f"環境部碳足跡係數 {rebar['name']} = {rebar['factor']} kgCO2e/kg（{rebar['year']} 年公告）")
    else:
        log("WARN", "碳足跡係數檔裡找不到鋼筋，鋼筋碳排不計")
    return factors, rebar


def load_lebr_factors():
    with open(LEBR_FILE, encoding="utf-8") as f:
        lebr = json.load(f)
    src, year = lebr["source"], lebr["year"]
    factors = {g: {"factor": c["factor"], "year": year, "source": src, "psi": c["psi"]} for g, c in lebr["concrete"].items()}
    rebar = {**lebr["rebar"], "year": year, "source": src}
    log("CARBON", f"建研所 LEBR 係數 280 kgf（{factors[DEFAULT_GRADE]['psi']} psi）= {factors[DEFAULT_GRADE]['factor']} kgCO2e/m³、"
                  f"{rebar['name']} = {rebar['factor']} kgCO2e/kg（{src}）")
    return factors, rebar


def carbon_of(elements, factors):
    """回傳公噸 CO2e。"""
    fallback = factors.get(DEFAULT_GRADE) or next(iter(factors.values()))
    return sum(el["volume"] * factors.get(el["grade"], fallback)["factor"] for el in elements.values()) / 1000


# ---------- 版本 ----------

def update_versions(date, digest, elements, info):
    path = os.path.join(DATA_DIR, "versions.json")
    versions = []
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            versions = json.load(f)

    if versions and versions[-1]["hash"] == digest and versions[-1]["elements"] == elements:
        log("MODEL", f"體積檔案沒有變動，沿用 {versions[-1]['version']}")
        return versions

    if versions and versions[-1]["hash"] == digest:
        # 同一份檔案，只是強度設定改了：更新目前版本，不另開新版本
        versions[-1]["elements"] = elements
        log("MODEL", f"混凝土強度設定變更，更新 {versions[-1]['version']}")
    else:
        versions.append({
            "version": f"V{len(versions) + 1}",
            "model_name": info.get("model_name", "quantities"),
            "note": info.get("note", ""),
            "author": info.get("author", ""),
            "detected_at": date,
            "hash": digest,
            "elements": elements,
        })
        log("MODEL", f"偵測到新的體積檔案，建立 {versions[-1]['version']}（{versions[-1]['model_name']}）")

    with open(path, "w", encoding="utf-8") as f:
        json.dump(versions, f, ensure_ascii=False, indent=2)
    return versions


# ---------- 主程式 ----------

def main():
    date = today()
    info = load_model_info()
    region = info.get("region", DEFAULT_REGION)
    log("INFO", f"開始估算（{date}）")

    digest, elements, types = load_quantities(info.get("grades", {}))
    versions = update_versions(date, digest, elements, info)
    rebar_config = load_rebar_config()

    cache = load_price_data(region, (rebar_config or {}).get("price_spec", "SD420W"))
    months = sorted(cache["index"])
    latest, previous = months[-1], months[-2]
    prices = prices_for(latest, cache)
    carbon_factors, rebar_carbon = load_carbon_factors((rebar_config or {}).get("price_spec", "SD420W"))
    log("PRICE", f"換算後 {latest} 單價：" + "、".join(f"{g} kgf NT$ {prices[g]:,}" for g in ("210", "280", "350") if g in prices))

    # 每個版本都用「目前單價」計算，版本之間才能公平比較
    for v in versions:
        v["total_volume"] = round(sum(e["volume"] for e in v["elements"].values()), 2)
        v["element_count"] = sum(e["count"] for e in v["elements"].values())
        v["cost_at_current_price"] = round(cost_of(v["elements"], prices))
        v["carbon_tco2e"] = round(carbon_of(v["elements"], carbon_factors), 1)

    # 成本走勢：目前模型 × 過去 12 個月的單價
    latest_version = versions[-1]
    cost_history = [
        {"month": m, "cost": round(cost_of(latest_version["elements"], prices_for(m, cache)))}
        for m in months[-HISTORY_MONTHS:]
    ]

    # 鋼筋只算目前模型（舊版本的體積檔沒有「類型」欄）
    rebar = rebar_config and rebar_summary(types, rebar_config, cache, latest, previous,
                                           latest_version["cost_at_current_price"])
    if rebar and rebar_carbon:
        # 用含損耗的重量（實際採購量）；係數單位 kgCO2e/kg，所以 公噸 × 係數 = 公噸 CO2e
        rebar["carbon"] = {**rebar_carbon, "tco2e": round(rebar["gross_weight_t"] * rebar_carbon["factor"], 1)}

    log("SUCCESS", f"{latest_version['version']} 總體積 {latest_version['total_volume']:,.2f} m³，"
                   f"混凝土成本 NT$ {latest_version['cost_at_current_price']:,}，"
                   + (f"混凝土＋鋼筋 NT$ {rebar['total_cost']:,}，" if rebar else "")
                   + f"混凝土蘊含碳 {latest_version['carbon_tco2e']:,.1f} tCO2e"
                   + (f"，鋼筋蘊含碳 {rebar['carbon']['tco2e']:,.1f} tCO2e" if rebar and rebar.get("carbon") else ""))

    output = {
        "generated_at": datetime.now(TW).strftime("%Y-%m-%d %H:%M"),
        "is_sample": bool(info.get("is_sample")),
        "region": region,
        "price_month": latest,
        "base_period": cache["base_period"],
        "base_index": cache["index"].get(cache["base_period"]),
        "latest_index": cache["index"][latest],
        "prices": prices,
        "previous_prices": prices_for(previous, cache),
        "versions": versions,
        "cost_history": cost_history,
        "carbon_factors": carbon_factors,
        "rebar": rebar,
        # 網頁「上傳體積檔預覽」用：在瀏覽器裡照同樣的公式重算
        "calc": {
            "base_period": cache["base_period"],
            "base_prices": cache["base_prices"],
            "index": {m: cache["index"][m] for m in months[-HISTORY_MONTHS:]},
            "grades": info.get("grades", {}),
            "rebar_ratios": (rebar_config or {}).get("ratios", {}),
            "extra_index": cache.get("extra_index", {}),
            # 鋼筋（金屬製品類）逐月指數：網頁畫各材料成本走勢用
            "rebar_index": {m: v for m, v in cache.get("rebar", {}).get("index", {}).items() if m in months[-HISTORY_MONTHS:]},
        },
        "changelog": load_changelog(),
        "logs": logs,
    }
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
