@echo off
rem 學校桌機每月自動更新單價（工程會網站只接受國內連線，GitHub Actions 抓不到）
rem 由 Windows 工作排程器「BIM 成本每月更新」執行；紀錄寫在 %LOCALAPPDATA%\bim-monthly-update.log
chcp 65001 >nul
set PYTHONUTF8=1
set LOG=%LOCALAPPDATA%\bim-monthly-update.log
cd /d "%~dp0.."
echo ===== %date% %time% ===== >> "%LOG%"
git pull --rebase --autostash origin main >> "%LOG%" 2>&1
python scripts\build_data.py >> "%LOG%" 2>&1
if errorlevel 1 goto :eof
git add data.json data/versions.json data/price_cache.json data/carbon_cache.json scripts/certs/ >> "%LOG%" 2>&1
git diff --cached --quiet && (echo 沒有變動 >> "%LOG%" & goto :eof)
git commit -m "自動更新成本估算（學校桌機）%date%" >> "%LOG%" 2>&1
git push origin HEAD:main >> "%LOG%" 2>&1 || (git pull --rebase origin main >> "%LOG%" 2>&1 & git push origin HEAD:main >> "%LOG%" 2>&1)
