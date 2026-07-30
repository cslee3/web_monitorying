@echo off
setlocal
cd /d %~dp0

for /f "tokens=1-3 delims=-" %%a in ("%date%") do set YMD=%%a%%b%%c

rem 번들은 OneDrive 밖(임시폴더)에서 생성 — OneDrive 동기화 잠금으로 zip 실패 방지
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
copy /Y "view_log.bat"      "%DEST%" > nul
copy /Y "chart.umd.js"      "%DEST%" > nul

xcopy /Y /I /Q "templates" "%DEST%\templates"
rem archive 폴더는 번들에서 제외 (대상에서 export/archive 시 자동 생성됨)
rem static 폴더는 제거됨 (welcome/index.html 폐기로 참조처 없음)

rem dividend 폴더만 번들에 포함 (DART 스택 = 폐쇄망 운영용).
rem  dividend_kind(KIND 스택)는 외부망 전용 도구라 번들에서 제외한다.
rem  MM 의무·ARB 종목 목록은 dividend\mm_obligation_stocks.py 하나로 통일(KIND도 이걸 참조).
mkdir "%DEST%\dividend"
copy /Y "dividend\dart_web.py"             "%DEST%\dividend" > nul
copy /Y "dividend\dividend_store.py"       "%DEST%\dividend" > nul
copy /Y "dividend\dividend_watcher.py"     "%DEST%\dividend" > nul
copy /Y "dividend\mm_obligation_stocks.py" "%DEST%\dividend" > nul
copy /Y "dividend\dividend_export.csv"     "%DEST%\dividend" > nul

powershell -NoProfile -Command "Compress-Archive -Path '%DEST%' -DestinationPath '%ZIP%'"

rem 완성된 zip만 프로젝트 폴더로 복사 후 임시본 정리
copy /Y "%ZIP%" "%OUT%" > nul
rd /s /q "%DEST%"
del /q "%ZIP%"

echo Done: %OUT%
pause
