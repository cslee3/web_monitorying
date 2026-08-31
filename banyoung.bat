@echo off
setlocal
cd /d %~dp0

for /f "tokens=1-3 delims=-" %%a in ("%date%") do set YMD=%%a%%b%%c

rem 번들?�? OneDrive �???�시?�더)?�서 ?�성 ??OneDrive ?�기???�금?�로 zip ?�패 방�?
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
copy /Y "chart.umd.js"      "%DEST%" > nul

xcopy /Y /I /Q "templates" "%DEST%\templates"
rem archive ?�더??번들?�서 ?�외 (?�??�에??export/archive ???�동 ?�성??
rem static ?�더???�거??(welcome/index.html ?�기�??참조�???�음)

rem dividend ?�더�??번들???�함 (DART ?�택 = ?�쇄�???�영??.
rem  dividend_kind(KIND ?�택)???��?�???�용 ?�구??번들?�서 ?�외?�다.
rem  MM ?�무·ARB 종목 목록?�? dividend\mm_obligation_stocks.py ?�나�???�일(KIND???�걸 참조).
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

rem ?�성??zip�???�로?�트 ?�더�??복사 ???�시�???�리
copy /Y "%ZIP%" "%OUT%" > nul
rd /s /q "%DEST%"
del /q "%ZIP%"

echo Done: %OUT%
pause

