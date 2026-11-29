#!/usr/bin/env bash
set -euo pipefail

# nowhere 是管理入口，服务程序独立存放，避免升级时覆盖入口。
manage_nowhere() {
    local action="${1:-menu}"
    if (( $# )); then shift; fi
    case "$action" in
        show|qr) action=links ;;
        update-manager) action=update-script ;;
    esac
    local upstream=/usr/local/lib/nowhere-manager/nowhere-vps.sh
    local binary=/usr/local/lib/nowhere-manager/nowhere
    # 旧版服务文件仍会把连接 URL 直接传给 /usr/local/bin/nowhere。
    if [[ "$action" == *://* ]]; then exec "$binary" "$action" "$@"; fi
    local original='BIN_PATH="/usr/local/bin/nowhere"'
    if ! grep -Fxq "$original" "$upstream"; then
        echo '上游服务程序路径已变更，请检查部署脚本。' >&2
        return 1
    fi
    # 保留原始上游文件供自更新使用，每次启动时调整服务路径。
    exec bash <(sed -e "s|^${original}$|BIN_PATH=\"$binary\"|" \
        -e "s|^SCRIPT_PATH=.*|SCRIPT_PATH=\"$upstream\"|" "$upstream") "$action" --lang zh "$@"
}

case "${1:-}" in
    -h|--help|help)
        echo '用法：bash nowhere.sh [install|menu|其他上游命令] [安装选项]'
        echo '安装后使用 nowhere，可执行 show、qr、config、restart、status、logs、update。'
        exit 0 ;;
esac

if [[ "$(uname -s)" != Linux || $EUID != 0 ]]; then
    echo '请在 Linux VPS 上使用 root 运行。' >&2
    exit 1
fi

directory=/usr/local/lib/nowhere-manager
manager=/usr/local/bin/nowhere
install -d -m 755 "$directory" /usr/local/bin
staging=$(mktemp -d "$directory/.install.XXXXXXXX")
launcher=$(mktemp /usr/local/bin/.nowhere.XXXXXXXX)
trap 'rm -rf -- "$staging"; rm -f -- "$launcher"' EXIT
if [[ ! -s "$directory/nowhere-vps.sh" ]]; then
    url=https://raw.githubusercontent.com/NodePassProject/nowhere-sh/refs/heads/main/nowhere-vps.sh
    if command -v curl >/dev/null; then
        curl -fsSL --retry 3 "$url" -o "$staging/upstream"
    else
        wget -O "$staging/upstream" "$url"
    fi
    bash -n "$staging/upstream"
    [[ -s "$staging/upstream" ]]
    chmod 755 "$staging/upstream"
    mv -f "$staging/upstream" "$directory/nowhere-vps.sh"
fi
{
    echo '#!/usr/bin/env bash'
    echo 'set -euo pipefail'
    declare -f manage_nowhere
    echo 'manage_nowhere "$@"'
} > "$launcher"
chmod 755 "$launcher"
if [[ -f "$manager" ]] && ! cmp -s "$manager" "$launcher"; then
    # 迁移上游已安装的 Linux ELF 服务程序。
    if [[ "$(od -An -tx1 -N4 "$manager" | tr -d ' \n')" == 7f454c46 ]]; then
        install -m 755 "$manager" "$staging/binary"
        mv -f "$staging/binary" "$directory/nowhere"
    fi
fi
mv -f "$launcher" "$manager"
ln -sfn "$manager" /usr/local/bin/nowhere-ctl

if (( $# == 0 )); then
    if [[ -f /etc/nowhere/nowhere.env ]]; then set -- menu; else set -- install; fi
fi
echo "后续管理命令：nowhere"
"$manager" "$@"
