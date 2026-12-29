@echo off
rem 通用執行腳本（Windows）：打開資料夾裡的 main.py
rem 只負責打開程式，不會安裝或下載任何東西。
rem 新專案用法：和「安裝_Windows.bat」一起放進專案資料夾。
rem 只有一個可選設定：下面的 GUI。
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem 程式是圖形視窗（例如 PyQt、Tkinter）：保持 1，不會多開黑色視窗。
rem 程式是在命令列視窗裡顯示文字、輸入文字的：改成 0。
set "GUI=1"

if not exist ".venv\Scripts\python.exe" goto :not_installed
if not exist ".venv\.pyproject.toml" goto :not_installed
fc /b pyproject.toml ".venv\.pyproject.toml" >nul 2>&1
if errorlevel 1 goto :not_installed
if exist uv.lock (
    if not exist ".venv\.uv.lock" goto :not_installed
    fc /b uv.lock ".venv\.uv.lock" >nul 2>&1
    if errorlevel 1 goto :not_installed
)

if not exist main.py goto :no_main

if "%GUI%"=="1" (
    start "" ".venv\Scripts\pythonw.exe" main.py
    exit /b 0
)
".venv\Scripts\python.exe" main.py
set "RC=%errorlevel%"
echo.
pause
exit /b %RC%

:not_installed
echo 還沒有安裝（或套件清單有更新），請先雙擊「安裝_Windows.bat」。
echo.
pause
exit /b 1

:no_main
echo 這個資料夾裡找不到 main.py。
echo.
pause
exit /b 1
