@echo off
REM 编译 MTH301 Interim Report (XeLaTeX)
cd /d "C:\Users\98097\WorkBuddy\2026-10-05-16-36-21\latex_report"

REM 尝试定位 xelatex
set "XELATEX="
for %%p in (
  "C:\Users\98097\AppData\Local\Programs\MiKTeX\miktex\bin\x64\xelatex.exe"
  "C:\Program Files\MiKTeX\miktex\bin\x64\xelatex.exe"
) do if exist %%p set "XELATEX=%%~p"

if "%XELATEX%"=="" (
  echo [ERROR] xelatex not found
  exit /b 1
)
echo Using: %XELATEX%

REM 编译两次以解析交叉引用
"%XELATEX%" -interaction=nonstopmode -enable-installer main.tex
"%XELATEX%" -interaction=nonstopmode -enable-installer main.tex

echo.
echo ===== LOG TAIL =====
if exist main.log (
  findstr /C:"Output written" main.log
  findstr /C:"Error" main.log
  findstr /C:"Warning" main.log | findstr /V "fontspec" 
)
echo Done.
