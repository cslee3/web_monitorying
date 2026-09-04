@echo off
setlocal
cd /d %~dp0

for /f "tokens=1-3 delims=-" %%a in ("%date%") do set YMD=%%a%%b%%c

rem ë²ˆë“¤?ï¿? OneDrive ï¿???ï¿½ì‹œ?ï¿½ë”)?ï¿½ì„œ ?ï¿½ì„± ??OneDrive ?ï¿½ê¸°???ï¿½ê¸ˆ?ï¿½ë¡œ zip ?ï¿½íŒ¨ ë°©ï¿½?
set DEST=%TEMP%\webmonitoring
set ZIP=%TEMP%\webmonitoring_%YMD%.zip
set OUT=%~dp0webmonitoring_%YMD%.zip

if exist "%DEST%" rd /s /q "%DEST%"
if exist "%ZIP%"  del /q "%ZIP%"
if exist "%OUT%"  del /q "%OUT%"
mkdir "%DEST%"

copy /Y "serve.py"          "%DEST%" > nul
copy /Y "reader_ssf.py"     "%DEST%" > nul
copy /Y "reader_sso.py"     "%DEST%" > nul
copy /Y "logger.py"         "%DEST%" > nul
copy /Y "common.py"         "%DEST%" > nul
copy /Y "db_manager.py"     "%DEST%" > nul
copy /Y "db_initializer.py" "%DEST%" > nul
copy /Y "export_html.py"    "%DEST%" > nul
copy /Y "copy_position.py"  "%DEST%" > nul
copy /Y "build_layout.py"   "%DEST%" > nul
copy /Y "view_log.bat"      "%DEST%" > nul
copy /Y "start_mysql.bat"   "%DEST%" > nul
copy /Y "unblock_excel.py"  "%DEST%" > nul
copy /Y "chart.umd.js"      "%DEST%" > nul

xcopy /Y /I /Q "templates" "%DEST%\templates"

rem layout_*.json = build_layout.py »êÃâ¹°(Æ²). ÀÖÀ¸¸é °°ÀÌ ½Ç¾î º¸³½´Ù.
rem  ¿¢¼¿ ¼­½ÄÀÌ ¹Ù²î¸é ¼­¹ö ÄÜ¼Ö¿¡¼­ t -> y ·Î ´Ù½Ã ¶ß¸é µÈ´Ù.
if exist "layout_ssf.json" copy /Y "layout_ssf.json" "%DEST%" > nul
if exist "layout_sso.json" copy /Y "layout_sso.json" "%DEST%" > nul
rem archive ?ï¿½ë”??ë²ˆë“¤?ï¿½ì„œ ?ï¿½ì™¸ (?ï¿??ï¿½ì—??export/archive ???ï¿½ë™ ?ï¿½ì„±??
rem static ?ï¿½ë”???ï¿½ê±°??(welcome/index.html ?ï¿½ê¸°ï¿??ì°¸ì¡°ï¿???ï¿½ìŒ)

rem dividend ?ï¿½ë”ï¿??ë²ˆë“¤???ï¿½í•¨ (DART ?ï¿½íƒ = ?ï¿½ì‡„ï¿???ï¿½ì˜??.
rem  dividend_kind(KIND ?ï¿½íƒ)???ï¿½ï¿½?ï¿???ï¿½ìš© ?ï¿½êµ¬??ë²ˆë“¤?ï¿½ì„œ ?ï¿½ì™¸?ï¿½ë‹¤.
rem  MM ?ï¿½ë¬´Â·ARB ì¢…ëª© ëª©ë¡?ï¿? dividend\mm_obligation_stocks.py ?ï¿½ë‚˜ï¿???ï¿½ì¼(KIND???ï¿½ê±¸ ì°¸ì¡°).
mkdir "%DEST%\dividend"
copy /Y "dividend\dart_web.py"             "%DEST%\dividend" > nul
copy /Y "dividend\dividend_record.py"      "%DEST%\dividend" > nul
copy /Y "dividend\dividend_store.py"       "%DEST%\dividend" > nul
copy /Y "dividend\dividend_watcher.py"     "%DEST%\dividend" > nul
copy /Y "dividend\mm_obligation_stocks.py" "%DEST%\dividend" > nul
copy /Y "dividend\csv_to_db.py"            "%DEST%\dividend" > nul
copy /Y "dividend\dividend_export.csv"     "%DEST%\dividend" > nul
copy /Y "dividend\README.md"               "%DEST%\dividend" > nul

powershell -NoProfile -Command "Compress-Archive -Path '%DEST%' -DestinationPath '%ZIP%'"

rem ?ï¿½ì„±??zipï¿???ï¿½ë¡œ?ï¿½íŠ¸ ?ï¿½ë”ï¿??ë³µì‚¬ ???ï¿½ì‹œï¿???ï¿½ë¦¬
copy /Y "%ZIP%" "%OUT%" > nul
rd /s /q "%DEST%"
del /q "%ZIP%"

echo Done: %OUT%
pause

