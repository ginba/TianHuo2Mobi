#!/bin/bash
# 通用安裝腳本（macOS）：適用於任何「main.py + pyproject.toml」的 Python 程式
# 只需要雙擊一次，不必自己安裝 Python。
# 會自動準備 uv（Python 管理工具），再由 uv 在本資料夾建立 .venv，
# 依 pyproject.toml（和 uv.lock）準備好 Python 和所需套件。需要網路。
# 連不上國外網站（例如在中國大陸）時，會自動改用國內鏡像下載。
# 已經安裝好的話，不會重複安裝；pyproject.toml 或 uv.lock 有更新時，會自動補裝。
# 安裝好後，請用「執行_Mac.command」打開程式。
#
# 新專案用法：把本檔和「執行_Mac.command」放進專案資料夾，
# 資料夾裡要有 main.py 和 pyproject.toml，不需要改本檔任何內容。
cd "$(dirname "$0")"

# 國內鏡像：套件和 uv 用清華、阿里雲的 PyPI 鏡像，Python 用南京大學的鏡像
PYPI_MIRRORS="https://pypi.tuna.tsinghua.edu.cn/simple https://mirrors.aliyun.com/pypi/simple"
PYTHON_MIRROR="https://mirror.nju.edu.cn/github-release/astral-sh/python-build-standalone"

finish() {
    echo
    read -n 1 -s -r -p "按任意鍵關閉"
    echo
    exit "$1"
}

# 依賴指紋：pyproject.toml 和 uv.lock 的內容。內容變了，就代表要重新安裝。
deps_hash() {
    cat pyproject.toml uv.lock 2>/dev/null | shasum -a 256 | cut -d' ' -f1
}

installed() {
    [ -x .venv/bin/python ] && [ -f .venv/.deps_hash ] &&
        [ "$(cat .venv/.deps_hash)" = "$(deps_hash)" ]
}

mark_installed() {
    [ -x .venv/bin/python ] && deps_hash > .venv/.deps_hash
}

done_ok() {
    echo
    echo "安裝完成。請雙擊「執行_Mac.command」打開程式。"
    finish 0
}

if [ ! -f pyproject.toml ]; then
    echo "這個資料夾裡找不到 pyproject.toml，無法安裝。"
    finish 1
fi

if installed; then
    echo "已經安裝好了，不需要再安裝。"
    echo "請雙擊「執行_Mac.command」打開程式。"
    finish 0
fi

# ---------- 方法一：從官方網站下載 ----------
install_official() {
    local uv=""
    for cand in "$(command -v uv 2>/dev/null)" "$HOME/.local/bin/uv" "$HOME/.cargo/bin/uv"; do
        if [ -n "$cand" ] && [ -x "$cand" ]; then
            uv="$cand"
            break
        fi
    done
    if [ -z "$uv" ]; then
        echo "正在下載 uv……"
        curl -LsSf --connect-timeout 15 https://astral.sh/uv/install.sh | sh || return 1
        uv="$HOME/.local/bin/uv"
        [ -x "$uv" ] || return 1
    fi
    echo
    echo "正在準備 Python 和所需套件，第一次需要幾分鐘，請稍候……"
    # 只用 uv 自己下載的 Python，不受電腦上其他 Python 影響
    "$uv" sync --python-preference only-managed && mark_installed
}

# ---------- 方法二：從國內鏡像下載 ----------
# uv 也發布在 PyPI 上，從 PyPI 鏡像下載 uv 的 wheel（其實是 zip 檔），解開就能用
uv_from_mirror() {
    local arch index href url
    case "$(uname -m)" in
        arm64) arch=arm64 ;;
        *)     arch=x86_64 ;;
    esac
    mkdir -p .uv
    for index in $PYPI_MIRRORS; do
        # 找出最新版本的 wheel
        href=$(curl -fsSL --connect-timeout 15 --max-time 120 "$index/uv/" |
            grep -oE "href=\"[^\"]*uv-[0-9]+\.[0-9]+\.[0-9]+-py3-none-macosx_[0-9_]+_$arch\.whl[^\"]*\"" |
            sed -E 's/^href="//; s/"$//; s/#.*//' |
            awk -F/ '{split($NF, a, "-"); print a[2], $0}' |
            sort -V | tail -1 | cut -d' ' -f2)
        [ -n "$href" ] || continue
        case "$href" in
            http*) url="$href" ;;
            *)     url="${index%/simple}/${href#../../}" ;;
        esac
        if curl -fL --connect-timeout 15 -o .uv/uv.whl "$url" &&
           unzip -o -j -q .uv/uv.whl 'uv-*.data/scripts/uv' -d .uv; then
            rm -f .uv/uv.whl
            chmod +x .uv/uv
            return 0
        fi
    done
    rm -f .uv/uv.whl
    return 1
}

install_mirror() {
    echo
    echo "改用國內鏡像下載。"
    # 鏡像只保留較新的 Python，舊版 uv 找不到，所以這裡一律用從鏡像下載的最新版 uv
    if ! { [ -x .uv/uv ] && .uv/uv --version >/dev/null 2>&1; }; then
        echo "正在從國內鏡像下載 uv……"
        uv_from_mirror || return 1
    fi
    echo
    echo "正在準備 Python 和所需套件，第一次需要幾分鐘，請稍候……"
    local index
    for index in $PYPI_MIRRORS; do
        if UV_DEFAULT_INDEX="$index" UV_PYTHON_INSTALL_MIRROR="$PYTHON_MIRROR" \
           .uv/uv sync --python-preference only-managed && mark_installed; then
            return 0
        fi
    done
    # 最後一招：Python 下載不到時，改用電腦上已經有、符合版本要求的 Python
    echo
    echo "換一種方式再試一次：改用電腦上已有的 Python……"
    UV_DEFAULT_INDEX="${PYPI_MIRRORS%% *}" UV_PYTHON_INSTALL_MIRROR="$PYTHON_MIRROR" \
        .uv/uv sync --python-preference managed && mark_installed
}

# 連得上 Google 就用官方網站；連不上（例如在中國大陸）就直接用國內鏡像。
# 官方網站下載失敗時，也會自動改用國內鏡像。
# 想強制用國內鏡像：在終端機執行  USE_MIRROR=1 ./安裝_Mac.command
if [ "$USE_MIRROR" != "1" ] &&
   curl -s -o /dev/null --connect-timeout 5 --max-time 8 https://www.google.com; then
    install_official && done_ok
fi
install_mirror && done_ok

echo
echo "安裝失敗，請檢查網路連線後，再雙擊本檔案。"
echo "如果還是不行，請刪掉資料夾裡的 .venv，再試一次。"
finish 1
