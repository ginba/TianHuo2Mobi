@echo off
rem 通用安裝腳本（Windows）：適用於任何「main.py + pyproject.toml」的 Python 程式
rem 只需要雙擊一次，不必自己安裝 Python。
rem 會自動準備 uv（Python 管理工具），再由 uv 在本資料夾建立 .venv，
rem 依 pyproject.toml（和 uv.lock）準備好 Python 和所需套件。需要網路。
rem 連不上國外網站（例如在中國大陸）時，會自動改用國內鏡像下載。
rem 已經安裝好的話，不會重複安裝；pyproject.toml 或 uv.lock 有更新時，會自動補裝。
rem 安裝好後，請用「執行_Windows.bat」打開程式。
rem
rem 新專案用法：把本檔和「執行_Windows.bat」放進專案資料夾，
rem 資料夾裡要有 main.py 和 pyproject.toml，不需要改本檔任何內容。
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem 國內鏡像：套件和 uv 用清華、阿里雲的 PyPI 鏡像，Python 用南京大學的鏡像
set "PYPI_MIRRORS=https://pypi.tuna.tsinghua.edu.cn/simple https://mirrors.aliyun.com/pypi/simple"
set "PYTHON_MIRROR=https://mirror.nju.edu.cn/github-release/astral-sh/python-build-standalone"

if not exist pyproject.toml (
    echo 這個資料夾裡找不到 pyproject.toml，無法安裝。
    goto :end
)

call :installed
if not errorlevel 1 goto :already

rem 連得上 Google 就用官方網站；連不上（例如在中國大陸）就直接用國內鏡像。
rem 官方網站下載失敗時，也會自動改用國內鏡像。
rem 想強制用國內鏡像：先執行  set USE_MIRROR=1  再執行本檔。
if "%USE_MIRROR%"=="1" goto :mirror
curl.exe -s -o nul --connect-timeout 5 --max-time 8 https://www.google.com >nul 2>&1
if errorlevel 1 goto :mirror

rem ---------- 方法一：從官方網站下載 ----------
set "UV="
where uv >nul 2>&1 && set "UV=uv"
if not defined UV if exist "%USERPROFILE%\.local\bin\uv.exe" set "UV=%USERPROFILE%\.local\bin\uv.exe"
if not defined UV if exist "%USERPROFILE%\.cargo\bin\uv.exe" set "UV=%USERPROFILE%\.cargo\bin\uv.exe"
if defined UV goto :official_sync
echo 正在下載 uv……
powershell -NoProfile -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
if exist "%USERPROFILE%\.local\bin\uv.exe" set "UV=%USERPROFILE%\.local\bin\uv.exe"
if not defined UV goto :mirror

:official_sync
echo.
echo 正在準備 Python 和所需套件，第一次需要幾分鐘，請稍候……
rem 只用 uv 自己下載的 Python，不受電腦上其他 Python 影響
"%UV%" sync --python-preference only-managed || goto :mirror
call :mark_installed
if not errorlevel 1 goto :done

rem ---------- 方法二：從國內鏡像下載 ----------
:mirror
echo.
echo 改用國內鏡像下載。
rem 鏡像只保留較新的 Python，舊版 uv 找不到，所以這裡一律用從鏡像下載的最新版 uv
".uv\uv.exe" --version >nul 2>&1
if not errorlevel 1 goto :mirror_sync
echo 正在從國內鏡像下載 uv……
rem uv 也發布在 PyPI 上：從 PyPI 鏡像下載最新版 uv 的 wheel（其實是 zip 檔），解開取出 uv.exe
powershell -NoProfile -ExecutionPolicy ByPass -c "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol='Tls12'; $a='amd64'; if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') {$a='arm64'}; New-Item -ItemType Directory -Force .uv | Out-Null; Add-Type -AssemblyName System.IO.Compression.FileSystem; foreach ($i in $env:PYPI_MIRRORS.Split(' ')) { try { $h=(Invoke-WebRequest -UseBasicParsing -TimeoutSec 120 ($i+'/uv/')).Content; $m=[regex]::Matches($h,'href=[\x22'']([^\x22''#]*uv-(\d+\.\d+\.\d+)-py3-none-win_'+$a+'\.whl)') | Sort-Object {[version]$_.Groups[2].Value} | Select-Object -Last 1; if (-not $m) {continue}; $u=$m.Groups[1].Value; if ($u -notmatch '^http') {$u=$i.Substring(0,$i.Length-7)+'/'+$u.Replace('../../','')}; Invoke-WebRequest -UseBasicParsing -TimeoutSec 600 $u -OutFile .uv\uv.zip; $z=[IO.Compression.ZipFile]::OpenRead((Resolve-Path .uv\uv.zip).Path); $e=$z.Entries | Where-Object {$_.FullName -like '*.data/scripts/uv.exe'} | Select-Object -First 1; [IO.Compression.ZipFileExtensions]::ExtractToFile($e,(Join-Path (Resolve-Path .uv).Path 'uv.exe'),$true); $z.Dispose(); Remove-Item .uv\uv.zip; exit 0 } catch { Write-Host $_ } }; exit 1"
".uv\uv.exe" --version >nul 2>&1
if errorlevel 1 goto :failed

:mirror_sync
echo.
echo 正在準備 Python 和所需套件，第一次需要幾分鐘，請稍候……
set "UV_PYTHON_INSTALL_MIRROR=%PYTHON_MIRROR%"
for %%I in (%PYPI_MIRRORS%) do (
    set "UV_DEFAULT_INDEX=%%I"
    ".uv\uv.exe" sync --python-preference only-managed && call :mark_installed && goto :done
)
rem 最後一招：Python 下載不到時，改用電腦上已經有、符合版本要求的 Python
echo.
echo 換一種方式再試一次：改用電腦上已有的 Python……
for %%I in (%PYPI_MIRRORS%) do (
    set "UV_DEFAULT_INDEX=%%I"
    ".uv\uv.exe" sync --python-preference managed && call :mark_installed && goto :done
)
goto :failed

rem 已安裝且套件清單沒有變動：結束代碼 0；否則 1。
rem 做法：安裝成功時，把 pyproject.toml 和 uv.lock 複製一份存在 .venv 裡，
rem 之後拿現在的檔案和那份複本比對，內容不同就代表套件清單有更新。
:installed
if not exist ".venv\Scripts\python.exe" exit /b 1
if not exist ".venv\.pyproject.toml" exit /b 1
fc /b pyproject.toml ".venv\.pyproject.toml" >nul 2>&1
if errorlevel 1 exit /b 1
if exist uv.lock (
    if not exist ".venv\.uv.lock" exit /b 1
    fc /b uv.lock ".venv\.uv.lock" >nul 2>&1
    if errorlevel 1 exit /b 1
)
exit /b 0

:mark_installed
if not exist ".venv\Scripts\python.exe" exit /b 1
copy /y pyproject.toml ".venv\.pyproject.toml" >nul
if exist uv.lock copy /y uv.lock ".venv\.uv.lock" >nul
exit /b 0

:done
echo.
echo 安裝完成。請雙擊「執行_Windows.bat」打開程式。
goto :end

:already
echo 已經安裝好了，不需要再安裝。
echo 請雙擊「執行_Windows.bat」打開程式。
goto :end

:failed
echo.
echo 安裝失敗，請檢查網路連線後，再雙擊本檔案。
echo 如果還是不行，請刪掉資料夾裡的 .venv，再試一次。

:end
echo.
pause
