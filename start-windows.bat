@echo off
rem Double-click to start SameMoney. Keep this window open while you use the page.
cd /d "%~dp0"
where uv >nul 2>nul
if errorlevel 1 (
  echo SameMoney needs uv, a free tool that fetches Python for it.
  echo.
  echo To install it, open PowerShell and run:
  echo     winget install --id=astral-sh.uv -e
  echo Then close this window and start SameMoney again.
  echo More ways: https://docs.astral.sh/uv/getting-started/installation/
  echo.
  pause
  exit /b 1
)
uv run --frozen --no-dev samemoney %*
echo.
pause
