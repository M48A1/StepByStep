#!/usr/bin/env bash

vless_main() {
VERSION="2.5.1"
BUILD_DATE="2026-12-30"

set -Eeuo pipefail

GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[0;33m'
BLUE='\033[0;34m'
CYAN='\033[0;36m'
NC='\033[0m'

XRAY_BIN="/usr/local/bin/xray"
XRAY_CONFIG="/usr/local/etc/xray/config.json"
XRAY_INFO="/usr/local/etc/xray/vless-reality-info.txt"
XRAY_QR="/usr/local/etc/xray/vless-reality-qr.png"
XRAY_LOG_DIR="/var/log/xray"
MANAGER_BIN="/usr/local/bin/vless"
XRAY_INSTALL_URL="https://github.com/XTLS/Xray-install/raw/main/install-release.sh"

FLOW="xtls-rprx-vision"
FINGERPRINT="chrome"
SPIDER_X="/"
DEFAULT_DNS_1="1.1.1.1"
DEFAULT_DNS_2="1.0.0.1"

trap 'echo -e "${RED}错误：第 ${LINENO} 行失败：${BASH_COMMAND}${NC}" >&2' ERR

info() { echo -e "${CYAN}$*${NC}"; }
ok() { echo -e "${GREEN}$*${NC}"; }
warn() { echo -e "${YELLOW}$*${NC}"; }
die() { echo -e "${RED}$*${NC}" >&2; exit 1; }

banner() {
    clear || true
    echo -e "${BLUE}==================================================${NC}"
    echo -e "${GREEN} VLESS REALITY 一键安装脚本${NC}"
    echo -e "${CYAN} Version: ${VERSION} | Build: ${BUILD_DATE}${NC}"
    echo -e "${BLUE}==================================================${NC}"
}

require_root() {
    [ "${EUID}" -eq 0 ] || die "请使用 root 权限运行。"
}

check_os() {
    command -v apt-get >/dev/null 2>&1 || die "仅支持 Debian/Ubuntu。"
    command -v systemctl >/dev/null 2>&1 || die "当前系统缺少 systemctl。"
}

install_dependencies() {
    info "安装依赖..."
    apt-get update -qq
    apt-get install -y curl jq openssl iproute2 ca-certificates qrencode dnsutils
}

vless_manager() {
    grep -Fq 'vless-reality-info.txt' "$1" && grep -Fq 'manager_menu' "$1"
}

# 管理服务端版本。只在进入此功能时联网，不在日常菜单后台轮询。
valid_release() {
  [[ $1 =~ ^[0-9]+\.[0-9]+\.[0-9]+(-[a-zA-Z0-9]+([.-][a-zA-Z0-9]+)*)?$ ]]
}

# 三个 GitHub 安装脚本各自内嵌此流程，便于单文件运行。
# 仅在发布记录明确列出目标包且没有可用摘要时允许免确认安装。
download_release_asset() {
  local release=$1 tag=$2 url=$3 dest=$4 file=${3##*/}
  local metadata expected sidecar digest actual rc
  metadata=$(jq -esr --arg tag "$tag" --arg file "$file" '
    select(length == 1) | .[0] | select(.tag_name == $tag and .draft != true)
    | .assets | select(type == "array" and all(.[]; (.name | type) == "string"))
    | [.[] | select(.name == $file)] as $pkg | select(($pkg | length) == 1)
    | $pkg[0].digest as $d
    | (if $d == null then "-"
       elif ($d | test("^sha256:[0-9a-fA-F]{64}\\z")) then $d[7:] | ascii_downcase
       else error("invalid SHA-256") end) as $hash
    | [$hash, (.[] | .name | select(. == ($file+".sha256") or . == ($file+".dgst") or . == "SHA256SUMS"))]
    | join(" ")' "$release") || die '官方发布记录、目标架构安装包或 SHA-256 摘要异常。'
  expected=${metadata%% *}
  # 只下载发布记录列出的校验文件。已列出但下载失败时不能降级为免校验。
  local -a checks
  read -r -a checks <<< "$metadata"
  for sidecar in "${checks[@]:1}"; do
    curl -qfsSL --proto '=https' --proto-redir '=https' --connect-timeout 10 --max-time 30 \
      --max-filesize 1048576 "${url%/*}/$sidecar" -o "$dest.checksum" || die '官方校验文件下载失败，已停止安装。'
    if digest=$(parse_release_sha256 "$file" "$sidecar" "$dest.checksum"); then
      [[ $expected == - || $expected == "$digest" ]] || die '官方 SHA-256 摘要冲突，已停止安装。'
      expected=$digest
    else
      rc=$?
      [[ $rc == 1 && $sidecar == SHA256SUMS ]] || die '官方校验文件无效或摘要冲突，已停止安装。'
    fi
  done

  curl -qfSL --proto '=https' --proto-redir '=https' --tlsv1.2 --retry 3 --connect-timeout 15 \
    --max-time 300 "$url" -o "$dest" || die '安装包下载失败。'
  [[ -s $dest ]] || die '下载的安装包为空。'
  actual=$(sha256sum < "$dest") || die '无法计算下载包 SHA-256。'
  actual=${actual%% *}
  [[ $actual =~ ^[0-9a-f]{64}$ ]] || die '本地 SHA-256 结果无效。'
  if [[ $expected != - ]]; then
    [[ $actual == "$expected" ]] || die '安装包 SHA-256 不匹配，已停止安装。'
    echo 'SHA-256 校验通过。'
    return 0
  fi
  printf '下载地址：%s\n本地 SHA-256：%s\n' "$url" "$actual" >&2
  echo '警告：未找到官方或内置 SHA-256 校验值，无法核实安装包完整性，将自动继续安装。' >&2
}

parse_release_sha256() {
  LC_ALL=C awk -v file="$1" -v source="$2" '
    BEGIN { manifest=(source=="SHA256SUMS") }
    { sub(/\r$/, "") }
    /^[[:space:]]*(#|$)/ {next}
    source ~ /\.dgst$/ && /^(MD5|SHA1|SHA2?-?(224|384|512))=/ {next}
    {
      name=file
      if (!manifest && NF==1) digest=$1
      else if (!manifest && NF==2 && $1 ~ /^SHA2?-?256=$/) digest=$2
      else if (NF==2) { digest=$1; name=$2; sub(/^\*/, "", name) }
      else if (NF==4 && $1=="SHA256" && $2 ~ /^\(.+\)$/ && $3=="=") {
        name=substr($2,2,length($2)-2); digest=$4
      } else { bad=1; next }
      sub(/^\.\//, "", name)
      if (length(digest)!=64 || digest ~ /[^a-fA-F0-9]/ || !length(name)) { bad=1; next }
      entries++
      if (name!=file) { if (!manifest) bad=1; next }
      digest=tolower(digest)
      if (found && result!=digest) bad=1
      result=digest; found=1
    }
    END {
      if (bad || !entries) exit 2
      if (!found) exit 1
      print result
    }
  ' "$3"
}

release_api() {
  curl -qfsSL --proto '=https' --proto-redir '=https' --connect-timeout 5 --max-time 20 \
    "https://api.github.com/repos/XTLS/Xray-core/releases$1"
}

latest_release() {
  local tag
  tag=$(release_api /latest | jq -er 'select(.draft != true and .prerelease != true) | .tag_name') || return 1
  valid_release "${tag#v}" || return 1
  printf '%s\n' "${tag#v}"
}

load_releases() {
  local tag
  if ! command -v jq >/dev/null; then echo '查询版本需要 jq，请先安装 jq。' >&2; return 0; fi
  stable=$(latest_release) || stable=''
  if tag=$(release_api '?per_page=30' | jq -er '
      [.[] | select(.draft == false and .prerelease == true and .published_at != null)]
      | max_by(.published_at) | .tag_name // empty') && valid_release "${tag#v}"; then
    beta=${tag#v}
  fi
}

core_version() {
  local raw
  [[ -x $XRAY_BIN && ! -L $XRAY_BIN ]] && grep -aFq 'github.com/xtls/xray-core' "$XRAY_BIN" || return 0
  raw=$("$XRAY_BIN" version 2>/dev/null) || return 0
  if [[ $raw =~ ([0-9]+\.[0-9]+\.[0-9]+(-[a-zA-Z0-9]+([.-][a-zA-Z0-9]+)*)?) ]]; then
    printf '%s\n' "${BASH_REMATCH[1]}"
  fi
}

# 同一版本号下，正式版高于带预发布后缀的版本。
newer_release() {
  local a=${1%%-*} b=${2%%-*}
  if [[ $a == "$b" ]]; then
    [[ $1 != *-* && $2 == *-* ]]
  else
    [[ $(printf '%s\n' "$a" "$b" | LC_ALL=C sort -V | tail -n 1) == "$a" ]]
  fi
}

manage_versions() {
  local mode=$1 current stable beta target answer selection status refresh=1
  while true; do
    if (( refresh )); then
      current=$(core_version) || current=''
      stable='' beta=''
      load_releases
      if [[ -z $stable ]]; then status='无法获取稳定版，请检查网络或稍后重试'
      elif [[ -z $current ]]; then status='未安装或当前版本无法识别'
      elif [[ $current == "$stable" ]]; then status='已是最新稳定版'
      elif newer_release "$stable" "$current"; then status='有新的稳定版'
      else status='当前版本较新，自动升级不会降级'; fi
      refresh=0
    fi
    printf '\n======== Xray 版本管理 ========\n'
    printf '当前版本    %s\n最新稳定版  %s\n最近测试版  %s\n更新状态    %s\n' \
      "${current:-未安装或未知}" "${stable:-查询失败}" "${beta:-未找到或查询失败}" "$status"

    case $mode in
      check) [[ -n $stable ]] || return 1; return 0 ;;
      upgrade) selection=5 ;;
      versions)
        printf '%s\n' '[ 1]  安装最新稳定版
[ 2]  安装最近测试版
[ 3]  指定版本安装
[ 4]  重新检查更新
[ 5]  保留配置升级到更新的稳定版
[ 0]  返回'
        read -rp '请选择 > ' selection || return 0 ;;
    esac
    case $selection in
      0|'') return 0 ;;
      1) target=$stable ;;
      2) target=$beta ;;
      3) read -rp '请输入官方版本号（可带 v）> ' target || return 0
         target=${target#v} ;;
      4) refresh=1; continue ;;
      5)
        if [[ -z $current || -z $stable ]]; then
          echo '版本信息不足，未执行升级。'
          if [[ $mode == upgrade ]]; then return 1; fi
          continue
        fi
        if ! newer_release "$stable" "$current"; then echo '无需升级。'; return 0; fi
        target=$stable ;;
      *) echo '无效选项。'; continue ;;
    esac
    if ! valid_release "$target"; then echo '没有可用版本或版本号格式无效。'; continue; fi

    if [[ -n $current ]] && newer_release "$current" "$target"; then echo '注意：即将降级，旧版本可能不兼容当前配置。'; fi
    if [[ $selection == 2 || $target == "$beta" || $target == *-* ]]; then echo '注意：目标为测试版本，可能不稳定。'; fi
    printf '目标版本 %s。将保留已有节点配置，安装期间可能中断连接。\n' "$target"
    read -rp '确认安装？[y/N] > ' answer || return 0
    case $answer in y|Y|yes|YES) ;; *) echo '已取消。'; return 0 ;; esac
    apply_release "$target"
    return 0
  done
}

apply_release() { main "$1"; }

# 四个安装入口使用同一交互流程，内嵌以便单文件运行。
history_flow() {
  local request=${1:-install} choice answer path i stamp
  local blocked=0 menu_busy=0 seen=0 service_name='' unit_path='' manager_path=''
  local -a paths=() labels=() stamps=() dirs=()
  plan=fresh
  exists() { [[ -e $1 || -L $1 ]]; }
  regular() {
    [[ -f $1 && ! -L $1 && $(readlink -m -- "$1") == "$1" ]]
  }
  keep_path() {
    printf '  [保留] %q  %s\n' "$1" "$2"
    seen=1
    if [[ ${3:-} == conflict ]]; then blocked=1; fi
    if [[ $1 == "$manager_path" ]]; then menu_busy=1; fi
  }
  remember() {
    local id
    id=$(stat -c '%d:%i:%f' -- "$2") || die '文件已发生变化，请重试。'
    paths+=("$2"); labels+=("$1"); stamps+=("$id")
    printf '  [%s] %q\n' "$1" "$2"
    seen=1
  }
  # 第三个参数是仅检查文件内容的函数，不执行待识别的旧程序。
  inspect() {
    local kind=$1 file=$2 check=${3:-:}
    exists "$file" || return 0
    if regular "$file" && "$check" "$file"; then
      remember "$kind" "$file"
    else
      keep_path "$file" '来源不明或路径异常' "${4:-conflict}"
    fi
  }
  check_dir() {
    local d=$1
    if exists "$d" && [[ ! -d $d || -L $d || $(readlink -m -- "$d") != "$d" ]]; then
      keep_path "$d" '目录异常' conflict
    elif [[ -d $d ]]; then
      dirs+=("$d")
    fi
  }
  inspect_cache() {
    local file
    for file in "$@"; do
      exists "$file" || continue
      if regular "$file" && [[ -O $file ]] && cache_matches "$file"; then
        remember 安装包或缓存 "$file"
      else
        keep_path "$file" '未确认归属'
      fi
    done
  }
  scan() {
    local p root
    manager_path=$MANAGER_BIN
    service_name=xray.service
    unit_path=/etc/systemd/system/xray.service
    local confdir=${XRAY_CONFIG%/*} u
    vless_config() {
      jq -e '([.inbounds[] | select(.protocol=="vless")]|length)==1 and
        any(.inbounds[]; .protocol=="vless" and .streamSettings.security=="reality"
          and (.tag=="vless-reality" or ((.settings.clients[0].email // "")|endswith("@vless-reality"))))
        and all(.inbounds[]; (.protocol=="vless" and .streamSettings.security=="reality")
          or .tag=="reality-sni-gate" or .tag=="reality-target-gate")' "$1" >/dev/null 2>&1
    }
    xray_unit() {
      grep -Fxq "ExecStart=$XRAY_BIN run -config $XRAY_CONFIG" "$1" ||
        grep -Fxq "ExecStart=$XRAY_BIN run -config $confdir/%i.json" "$1"
    }
    xray_binary() { grep -aFq 'github.com/xtls/xray-core' "$1"; }
    vless_info() { grep -q '^vless://' "$1"; }
    qr_file() { [[ $(od -An -tx1 -N8 "$1" | tr -d ' ') == 89504e470d0a1a0a ]]; }
    cache_matches() {
      if command -v unzip >/dev/null; then
        unzip -Z1 "$1" 2>/dev/null | grep -Ex '(\./)?xray' >/dev/null
      else
        python3 -c 'import sys,zipfile;sys.exit("xray" not in zipfile.ZipFile(sys.argv[1]).namelist())' "$1" 2>/dev/null
      fi
    }
    check_dir "$confdir"
    check_dir "$XRAY_LOG_DIR"
    inspect 菜单 "$MANAGER_BIN" vless_manager
    for p in "$MANAGER_BIN".tmp.????????; do inspect 菜单 "$p" vless_manager optional; done
    for p in "$XRAY_CONFIG".{guard,backup}.??????; do inspect 临时配置 "$p" vless_config optional; done
    for p in "$XRAY_QR".????????; do inspect 临时文件 "$p" qr_file optional; done
    inspect 菜单 /usr/local/bin/vless-reality vless_manager optional
    inspect 配置 "$XRAY_CONFIG" vless_config
    inspect 节点 "$XRAY_INFO" vless_info
    inspect 二维码 "$XRAY_QR" qr_file
    inspect 程序 "$XRAY_BIN" xray_binary
    for u in "$unit_path" /etc/systemd/system/xray@.service; do
      inspect 服务 "$u" xray_unit
      check_dir "$u.d"
      for p in "$u.d"/*.conf; do
        exists "$p" || continue
        if [[ ${p##*/} == 10-donot_touch_single_conf.conf ]]; then inspect 服务 "$p" xray_unit
        else keep_path "$p" '自定义服务设置' conflict; fi
      done
    done
    for p in "$confdir"/*.json /etc/systemd/system/*target.wants/xray@*.service; do
      if exists "$p" && [[ $p != "$XRAY_CONFIG" ]]; then keep_path "$p" '其他 Xray 配置或实例' conflict; fi
    done
    for p in "$XRAY_LOG_DIR/access.log" "$XRAY_LOG_DIR/error.log"; do
      if [[ -f $XRAY_CONFIG || -f $unit_path ]]; then inspect 日志 "$p"
      elif exists "$p"; then keep_path "$p" '未确认日志归属'; fi
    done
    for p in /usr/local/share/xray/{geoip,geosite}.dat; do
      if exists "$p"; then keep_path "$p" '可能共享的地理数据库'; fi
    done
    if systemctl list-units --no-legend --plain --state=active 'xray@*.service' 2>/dev/null | grep -E 'xray@.+[.]service' >/dev/null; then
      keep_path 'xray@*.service' '有其他 Xray 实例正在运行' conflict
    fi
    for root in /tmp /var/tmp /root /var/cache/xray; do
      inspect_cache "$root"/{Xray,xray}-linux-*.zip "$root"/Xray.zip
    done
  }
  scan
  if [[ -n $service_name ]]; then
    local loaded
    loaded=$(systemctl show -p FragmentPath --value "$service_name" 2>/dev/null || :)
    if [[ -n $loaded && ( $loaded != "$unit_path" || ! -f $unit_path ) ]]; then
      keep_path "$loaded" '其他位置管理的服务' conflict
    fi
  fi
  if [[ $request == version ]]; then
    (( !blocked )) || die '检测到未知路径或配置冲突，已停止版本切换。'
    if [[ -e $XRAY_BIN || -e $XRAY_CONFIG || -e "$unit_path" || -e $XRAY_INFO ]]; then plan=preserve; fi
    return 0
  fi
  if (( !seen )); then
    if [[ $request == uninstall ]]; then echo '未检测到可卸载的内容。'; plan=done; fi
    return 0
  fi
  if [[ $request == uninstall ]]; then
    choice=5
  else
    printf '%s\n' '======== 检测到历史安装 ========
[ 1]  保留配置，更新管理菜单
[ 2]  仅删除旧菜单并退出
[ 3]  保留配置，重新安装服务
[ 4]  全部删除并重新安装
[ 5]  全部删除并退出
[ 0]  退出'
    read -rp '请选择 [0] > ' choice || choice=0
  fi
  plan=done
  case ${choice:-0} in
    0) echo '未修改任何文件。'; return 0 ;;
    1) (( !menu_busy )) || die '命令路径被占用，未覆盖。'; plan=refresh; return 0 ;;
    2)
      local count=0
      for i in "${!labels[@]}"; do
        if [[ ${labels[i]} == 菜单 ]]; then ((++count)); fi
      done
      if (( !count )); then echo '没有可确认归属的旧菜单。'; return 0; fi
      read -rp '只删除上面标为「菜单」的文件，保留服务和配置。输入 MENU 确认 > ' answer || answer=''
      [[ $answer == MENU ]] || { echo '已取消。'; return 0; } ;;
    3|4|5)
      (( !blocked )) || die '存在未确认的服务、配置或路径冲突。未操作，请核对上面的保留项。'
      if [[ $choice == 3 ]]; then plan=preserve; return 0; fi
      echo '将停止服务，删除已识别的配置、密钥、程序、菜单和缓存。标为「保留」的文件不会删除。'
      if [[ $choice == 4 ]]; then echo '删除后全新安装。安装失败也无法恢复已删除的配置。'; fi
      read -rp '此操作不可撤销，输入 DELETE 确认 > ' answer || answer=''
      [[ $answer == DELETE ]] || { echo '已取消。'; return 0; } ;;
    *) die '无效选项，未修改。' ;;
  esac
  # 只处理确认前展示的清单，禁止递归删除配置目录。
  for i in "${!paths[@]}"; do
    path=${paths[i]}
    stamp=$(stat -c '%d:%i:%f' -- "$path") || die '文件已变化，请重新检查。'
    [[ $stamp == "${stamps[i]}" && $(readlink -m -- "${path%/*}") == "${path%/*}" ]] ||
      die "路径已变化，已停止：$path"
  done
  if [[ $choice != 2 && -n $unit_path && -f $unit_path ]]; then
    systemctl disable --now "$service_name"
  fi
  for i in "${!paths[@]}"; do
    if [[ $choice != 2 || ${labels[i]} == 菜单 ]]; then rm -f -- "${paths[i]}"; fi
  done
  if [[ $choice == 2 ]]; then echo '旧菜单已删除，服务和配置已保留。'; return 0; fi
  for path in "${dirs[@]}"; do
    if [[ -d $path ]]; then rmdir -- "$path" 2>/dev/null || printf '保留非空目录 %q\n' "$path"; fi
  done
  systemctl daemon-reload
  echo '已清理确认的项目。'
  if [[ $choice == 4 ]]; then plan=fresh; fi
}

xray_archive() {
    local machine
    case "$(uname -m)" in
        x86_64|amd64) machine=64 ;;
        i386|i686) machine=32 ;;
        arm64|aarch64|armv8) machine=arm64-v8a ;;
        armv5tel|armv5tejl) machine=arm32-v5 ;;
        armv6l|armv7|armv7l|armv8l)
            machine=arm32-v5
            if grep -Eq '^Features.*\bvfp\b' /proc/cpuinfo; then
                if [[ $(uname -m) == armv6l ]]; then machine=arm32-v6; else machine=arm32-v7a; fi
            fi ;;
        loongarch64) machine=loong64 ;;
        mips) machine=mips32 ;;
        mipsle) machine=mips32le ;;
        mips64)
            machine=mips64
            if LC_ALL=C lscpu | grep -q 'Little Endian'; then machine=mips64le; fi ;;
        mips64le|ppc64|ppc64le|riscv64|s390x) machine=$(uname -m) ;;
        *) die '不支持当前 Xray 架构。' ;;
    esac
    printf 'Xray-linux-%s.zip\n' "$machine"
}

install_xray() (
    local version=${1:-} work archive url
    if [[ -z $version ]]; then version=$(latest_release) || die '无法获取 Xray 最新稳定版。'; fi
    valid_release "$version" || die 'Xray 版本异常。'
    archive=$(xray_archive) || exit 1
    info "安装/更新 Xray v$version（$archive）..."
    work=$(mktemp -d)
    trap 'rm -rf -- "$work"' EXIT
    release_api "/tags/v$version" > "$work/release.json" || die '无法查询 Xray 官方发布记录。'
    url="https://github.com/XTLS/Xray-core/releases/download/v$version/$archive"
    download_release_asset "$work/release.json" "v$version" "$url" "$work/$archive"

    # 官方安装器直接使用刚检查过的 ZIP，避免再次下载或切换到其他版本。
    curl -qfsSL --proto '=https' --proto-redir '=https' --connect-timeout 20 --max-time 180 \
        "$XRAY_INSTALL_URL" -o "$work/install.sh" || die "下载 Xray 安装脚本失败。"
    [[ -s $work/install.sh ]] || die 'Xray 安装脚本为空。'
    if ! bash "$work/install.sh" install --local "$work/$archive" >"$work/log" 2>&1; then
        warn "Xray 安装失败，最近日志："
        tail -n 60 "$work/log" || true
        die "Xray 安装失败。"
    fi

    [ -x "$XRAY_BIN" ] || die "未找到 Xray 可执行文件：$XRAY_BIN"
    local xray_version
    xray_version=$("$XRAY_BIN" version 2>/dev/null || "$XRAY_BIN" -version 2>/dev/null || true)
    xray_version=${xray_version%%$'\n'*}
    ok "${xray_version:-Xray 已安装。}"
)

ask_settings() {
    read -r -p "节点名称 [默认: My_VLESS]: " NODE_NAME
    NODE_NAME=${NODE_NAME:-My_VLESS}

    read -r -p "监听端口 [默认: 443]: " PORT
    PORT=${PORT:-443}
    [[ "$PORT" =~ ^[0-9]+$ ]] || die "端口必须是数字。"
    [ "$PORT" -ge 1 ] && [ "$PORT" -le 65535 ] || die "端口必须在 1-65535 之间。"

    echo "选择 REALITY 伪装目标 SNI："
    echo "  1. shopee.sg"
    echo "  2. www.tnm.jp"
    echo "  3. www.sjsu.edu"
    echo "  4. uni-frankfurt.de"
    echo "  5. 自定义"
    while true; do
        read -r -p "请选择 1-5: " choice
        case "$choice" in
            1) SNI="shopee.sg" ;;
            2) SNI="www.tnm.jp" ;;
            3) SNI="www.sjsu.edu" ;;
            4) SNI="uni-frankfurt.de" ;;
            5)
                read -r -p "请输入 SNI 域名: " SNI
                validate_sni "$SNI" || { warn "SNI 格式不正确，请重新选择。"; continue; }
                ;;
            *) warn "请输入 1-5。"; continue ;;
        esac
        if confirm_sni_cdn "$SNI"; then
            break
        fi
    done

    ok "节点名称: $NODE_NAME"
    ok "监听端口: $PORT"
    ok "SNI: $SNI"
}

generate_values() {
    info "生成 UUID、REALITY 密钥、Short ID..."
    UUID=$("$XRAY_BIN" uuid)
    SHORT_ID=$(openssl rand -hex 8)

    local key_output
    key_output=$("$XRAY_BIN" x25519)
    PRIVATE_KEY=$(echo "$key_output" | awk -F': ' '/Private key|PrivateKey|Private/ {print $2}' | tail -n 1 | tr -d '[:space:]')
    PUBLIC_KEY=$(echo "$key_output" | awk -F': ' '/Public key|PublicKey|Password/ {print $2}' | tail -n 1 | tr -d '[:space:]')

    [[ "$UUID" =~ ^[0-9a-fA-F-]{36}$ ]] || die "UUID 生成失败：$UUID"
    [[ "$SHORT_ID" =~ ^[0-9a-f]{16}$ ]] || die "Short ID 生成失败：$SHORT_ID"
    [[ "$PRIVATE_KEY" =~ ^[A-Za-z0-9_-]{43,44}$ ]] || die "Private Key 解析失败。Xray 输出：$key_output"
    [[ "$PUBLIC_KEY" =~ ^[A-Za-z0-9_-]{43,44}$ ]] || die "Public Key 解析失败。Xray 输出：$key_output"
}

xray_user() {
    local user
    user=$(systemctl show -p User --value xray 2>/dev/null | tr -d '[:space:]')
    echo "${user:-root}"
}

test_xray_config() {
    local config_path=$1 log_path
    log_path=$(mktemp)

    if ! "$XRAY_BIN" -test -config "$config_path" >"$log_path" 2>&1; then
        warn "Xray 配置校验失败，原始输出："
        cat "$log_path" >&2 || true
        rm -f "$log_path"
        return 1
    fi

    rm -f "$log_path"
}

write_config() {
    info "写入 Xray 配置..."
    mkdir -p "$(dirname "$XRAY_CONFIG")" "$XRAY_LOG_DIR"
    touch "$XRAY_LOG_DIR/access.log" "$XRAY_LOG_DIR/error.log"

    jq -n \
        --arg uuid "$UUID" \
        --arg flow "$FLOW" \
        --arg email "${NODE_NAME}@vless-reality" \
        --arg sni "$SNI" \
        --arg privateKey "$PRIVATE_KEY" \
        --arg shortId "$SHORT_ID" \
        --arg dns1 "$DEFAULT_DNS_1" \
        --arg dns2 "$DEFAULT_DNS_2" \
        --argjson port "$PORT" \
        '{
            log: {
                access: "/var/log/xray/access.log",
                error: "/var/log/xray/error.log",
                loglevel: "info"
            },
            dns: {
                servers: [$dns1, $dns2],
                queryStrategy: "UseIPv4"
            },
            inbounds: [
                {
                    tag: "vless-reality",
                    listen: "0.0.0.0",
                    port: $port,
                    protocol: "vless",
                    settings: {
                        clients: [
                            {
                                id: $uuid,
                                flow: $flow,
                                email: $email
                            }
                        ],
                        decryption: "none"
                    },
                    streamSettings: {
                        network: "tcp",
                        security: "reality",
                        realitySettings: {
                            show: false,
                            dest: ($sni + ":443"),
                            xver: 0,
                            serverNames: [$sni],
                            privateKey: $privateKey,
                            shortIds: [$shortId]
                        }
                    },
                    sniffing: {
                        enabled: true,
                        destOverride: ["http", "tls", "quic"],
                        routeOnly: true
                    }
                }
            ],
            outbounds: [
                {
                    tag: "direct",
                    protocol: "freedom",
                    settings: {
                        domainStrategy: "UseIPv4"
                    }
                },
                {
                    tag: "block",
                    protocol: "blackhole"
                }
            ]
        }' >"$XRAY_CONFIG"

    local gate_config gate_port
    gate_port=$(choose_guard_port)
    gate_config=$(mktemp "${XRAY_CONFIG}.guard.XXXXXX")
    guard_config "$XRAY_CONFIG" "$gate_config" "$gate_port" || die "生成黑洞防护失败。"
    mv "$gate_config" "$XRAY_CONFIG"

    local user
    user=$(xray_user)
    chmod 644 "$XRAY_CONFIG"
    chmod 755 "$XRAY_LOG_DIR"
    chmod 644 "$XRAY_LOG_DIR/access.log" "$XRAY_LOG_DIR/error.log"
    if [ "$user" != "root" ] && id "$user" >/dev/null 2>&1; then
        chown -R "$user":"$user" "$XRAY_LOG_DIR" 2>/dev/null || chown -R "$user":nogroup "$XRAY_LOG_DIR" 2>/dev/null || true
    fi

    test_xray_config "$XRAY_CONFIG" || die "配置校验失败。"
    ok "配置校验通过。"
}

enable_bbr() {
    info "配置 BBR..."
    grep -q '^net.core.default_qdisc=fq' /etc/sysctl.conf || echo 'net.core.default_qdisc=fq' >>/etc/sysctl.conf
    grep -q '^net.ipv4.tcp_congestion_control=bbr' /etc/sysctl.conf || echo 'net.ipv4.tcp_congestion_control=bbr' >>/etc/sysctl.conf
    sysctl -p >/dev/null 2>&1 || warn "sysctl 暂时未生效，重启后通常会生效。"
}

restart_xray() {
    info "启动 Xray..."
    systemctl daemon-reload
    systemctl enable --now xray
    systemctl restart xray
    sleep 2

    systemctl is-active --quiet xray || {
        systemctl status xray --no-pager || true
        die "Xray 启动失败。"
    }

    ss -tln 2>/dev/null | awk '{print $4}' | grep -Eq "(:|\\])${PORT}$" || {
        ss -tlnp || true
        die "Xray 未监听 ${PORT}/tcp。"
    }
    ok "Xray 正在监听 ${PORT}/tcp。"
}

get_public_ip() {
    SERVER_IP=$(curl -4fsS --max-time 8 https://api.ipify.org 2>/dev/null || \
        curl -4fsS --max-time 8 https://ipv4.icanhazip.com 2>/dev/null || \
        hostname -I 2>/dev/null | awk '{print $1}' || true)
    if [ -z "${SERVER_IP:-}" ]; then
        read -r -p "无法自动获取公网 IP，请输入服务器 IP: " SERVER_IP
    fi
    [ -n "$SERVER_IP" ] || die "服务器 IP 不能为空。"
}

uri_host() {
    local host=$1
    if [[ $host == *:* && $host != \[*\] ]]; then
        printf '[%s]' "$host"
    else
        printf '%s' "$host"
    fi
}

print_result() {
    local encoded_name link
    encoded_name=$(printf '%s' "$NODE_NAME" | jq -sRr @uri)
    link="vless://${UUID}@$(uri_host "$SERVER_IP"):${PORT}?type=tcp&security=reality&encryption=none&flow=${FLOW}&pbk=${PUBLIC_KEY}&fp=${FINGERPRINT}&sni=${SNI}&sid=${SHORT_ID}&spx=%2F#${encoded_name}"

    (umask 077; touch "$XRAY_INFO"; chmod 600 "$XRAY_INFO")
    cat >"$XRAY_INFO" <<EOF
节点名称: ${NODE_NAME}
服务器: ${SERVER_IP}
端口: ${PORT}
协议: VLESS
传输: TCP
安全: REALITY
Flow: ${FLOW}
UUID: ${UUID}
SNI: ${SNI}
Public Key: ${PUBLIC_KEY}
Short ID: ${SHORT_ID}
Fingerprint: ${FINGERPRINT}
SpiderX: ${SPIDER_X}

VLESS 链接:
${link}

Clash/Mihomo YAML（复制到已有 proxies: 下，不要重复添加 proxies:）:
$(print_clash_proxy "$NODE_NAME" "$SERVER_IP" "$PORT" "$UUID" "$FLOW" "$SNI" "$PUBLIC_KEY" "$SHORT_ID")
EOF

    clear || true
    ok "VLESS REALITY 节点搭建完成。"
    echo
    echo -e "${BLUE}============== 客户端参数 ==============${NC}"
    echo -e "服务器        : ${CYAN}${SERVER_IP}${NC}"
    echo -e "端口          : ${CYAN}${PORT}${NC}"
    echo -e "协议          : ${CYAN}VLESS${NC}"
    echo -e "传输          : ${CYAN}TCP${NC}"
    echo -e "安全          : ${CYAN}REALITY${NC}"
    echo -e "Flow          : ${CYAN}${FLOW}${NC}"
    echo -e "UUID          : ${CYAN}${UUID}${NC}"
    echo -e "SNI           : ${CYAN}${SNI}${NC}"
    echo -e "Public Key    : ${CYAN}${PUBLIC_KEY}${NC}"
    echo -e "Short ID      : ${CYAN}${SHORT_ID}${NC}"
    echo -e "Fingerprint   : ${CYAN}${FINGERPRINT}${NC}"
    echo -e "SpiderX       : ${CYAN}${SPIDER_X}${NC}"
    echo
    echo "============== Clash/Mihomo YAML =============="
    echo "复制以下内容到配置文件已有的 proxies: 下："
    print_clash_proxy "$NODE_NAME" "$SERVER_IP" "$PORT" "$UUID" "$FLOW" "$SNI" "$PUBLIC_KEY" "$SHORT_ID"
    echo
    echo -e "${BLUE}============== 导入链接 ==============${NC}"
    echo -e "${CYAN}${link}${NC}"
    echo
    render_qr "$link"
    echo -e "${BLUE}============== 排查命令 ==============${NC}"
    echo "systemctl status xray --no-pager"
    echo "journalctl -u xray -n 80 --no-pager"
    echo "tail -f /var/log/xray/access.log /var/log/xray/error.log"
    echo "ss -tlnp | grep ':${PORT}'"
    echo
    warn "节点信息已保存到：$XRAY_INFO"
    install_manager_command
}

# 从内存生成完整管理命令，管道安装与本地安装共用同一份实现。
install_manager_command() (
    local staged
    if [[ -e $MANAGER_BIN || -L $MANAGER_BIN ]]; then
        [[ -f $MANAGER_BIN && ! -L $MANAGER_BIN ]] && vless_manager "$MANAGER_BIN" || die '管理命令路径被其他文件占用。'
    fi
    staged=$(mktemp "$MANAGER_BIN.tmp.XXXXXXXX")
    trap 'rm -f "$staged"' EXIT
    {
        printf '#!/usr/bin/env bash\n'
        declare -f vless_main
        printf '\nvless_main "$@"\n'
    } >"$staged"
    bash -n "$staged"
    chmod 755 "$staged"
    mv -fT "$staged" "$MANAGER_BIN"
    ok "管理命令已安装：vless"
)

# These checks describe the current server's IPv4 DNS view, matching UseIPv4.
# CNAME references: AWS CloudFront CNAMEs, Akamai edge hostnames, Fastly routing docs.
cdn_provider_for_name() {
    local name
    name=$(printf '%s' "${1%.}" | tr '[:upper:]' '[:lower:]')
    case "$name" in
        *.cloudfront.net) printf 'Amazon CloudFront\n' ;;
        *.edgekey.net|*.edgesuite.net|*.akamaiedge.net|*.akamaized.net) printf 'Akamai\n' ;;
        *.fastly.net) printf 'Fastly\n' ;;
    esac
}

# Print matching IP/CIDR pairs. Reject a malformed list instead of treating it
# as an empty (successful) lookup; awk uses exact integers for 32-bit IPv4.
cdn_match_ipv4_ranges() {
    local addresses=${1//$'\n'/ }
    awk -v addresses="$addresses" '
        function ipnum(ip, octets, n, i, result) {
            n = split(ip, octets, ".")
            if (n != 4) return -1
            result = 0
            for (i = 1; i <= 4; i++) {
                if (octets[i] !~ /^[0-9]+$/ || octets[i] + 0 > 255) return -1
                result = result * 256 + octets[i]
            }
            return result
        }
        NF {
            if (NF != 1 || split($1, parts, "/") != 2 ||
                ipnum(parts[1]) < 0 || parts[2] !~ /^[0-9]+$/ || parts[2] + 0 > 32) {
                invalid = 1; next
            }
            cidrs[++count] = $1
            sizes[count] = 2 ^ (32 - parts[2])
            networks[count] = int(ipnum(parts[1]) / sizes[count])
        }
        END {
            if (invalid || !count) exit 2
            total = split(addresses, ips, /[[:space:]]+/)
            for (i = 1; i <= total; i++) {
                value = ipnum(ips[i])
                if (value < 0) continue
                for (j = 1; j <= count; j++) {
                    if (int(value / sizes[j]) == networks[j]) {
                        print ips[i] " ∈ " cidrs[j]
                        break
                    }
                }
            }
        }
    '
}

check_sni_cdn() {
    local domain answer aliases addresses alias provider matches ranges headers first_ip
    local detected=0 suspected=0 incomplete=0
    CDN_STATUS=unknown
    domain=$(printf '%s' "${1%.}" | tr '[:upper:]' '[:lower:]')
    printf '\n正在检测 SNI 是否使用 CDN：%s（当前服务器 IPv4 视角）\n' "$domain"
    if ! validate_sni "$domain"; then
        warn "[检测失败] SNI 域名格式不正确。"
        return 0
    fi
    if ! command -v dig >/dev/null 2>&1 || ! command -v curl >/dev/null 2>&1; then
        warn "[检测失败] 缺少 dig 或 curl；Debian/Ubuntu 可安装 dnsutils curl。"
        return 0
    fi
    if ! answer=$(dig +time=2 +tries=1 +noall +answer +comments "$domain" A 2>/dev/null || exit $?) ||
       [[ "$answer" != *"status: NOERROR,"* ]]; then
        warn "[检测失败] DNS 查询失败或域名不存在，无法判断是否使用 CDN。"
        return 0
    fi
    aliases=$(printf '%s\n' "$answer" | awk '$4 == "CNAME" {print $5}')
    addresses=$(printf '%s\n' "$answer" | awk '$4 == "A" {print $5}' | sort -u)
    # Include the input name in case the user directly selects a CDN hostname.
    while IFS= read -r alias; do
        [ -n "$alias" ] || continue
        provider=$(cdn_provider_for_name "$alias")
        if [ -n "$provider" ]; then
            detected=1
            printf '  CDN 域名特征：%s → %s\n' "$alias" "$provider"
        fi
    done <<<"$(printf '%s\n%s' "$domain" "$aliases")"
    if [ -z "$addresses" ]; then
        incomplete=1
        warn "  未解析到 IPv4 地址；当前脚本的 UseIPv4 配置可能无法连接此目标。"
    else
        printf '  IPv4 地址：%s\n' "$(printf '%s' "$addresses" | tr '\n' ' ')"
        # RFC 2544 benchmarking addresses are also commonly used by Fake-IP DNS.
        if printf "%s\n" "$addresses" | grep -Eq "^198\.(18|19)\."; then
            incomplete=1
            warn "  解析到测试网段（可能为 Fake-IP），无法据此判断真实 IP 的 CDN 归属。"
        fi
        # Official proxy ranges only. DNS hosting/ASN alone is not evidence of CDN.
        # Cache successful downloads in this process; never execute downloaded data.
        ranges=${CDN_CF_RANGES:-}
        if [ -z "$ranges" ]; then
            if ! ranges=$(curl -q --noproxy '*' --proto '=https' -fsS \
                --connect-timeout 3 --max-time 6 --max-filesize 65536 \
                https://www.cloudflare.com/ips-v4 2>/dev/null || exit $?); then
                ranges=''
            fi
        fi
        if matches=$(printf '%s\n' "$ranges" | cdn_match_ipv4_ranges "$addresses" || exit $?); then
            CDN_CF_RANGES=$ranges
            if [ -n "$matches" ]; then
                detected=1
                printf '  Cloudflare 官方代理网段命中：\n%s\n' "$matches"
            fi
        else
            incomplete=1
            warn "  Cloudflare 官方 IP 网段获取或校验失败，IP 检测未完成。"
        fi
        if [ "$detected" -eq 0 ]; then
            first_ip=${addresses%%$'\n'*}
            # Do not follow redirects: headers must belong to this SNI, not a
            # different site's redirect destination. Bypass proxy environment vars.
            if headers=$(curl -q --noproxy '*' --proto '=https' -4 -sS -I \
                --connect-timeout 3 --max-time 6 --max-filesize 65536 \
                --resolve "${domain}:443:${first_ip}" "https://${domain}/" 2>/dev/null || exit $?); then
                headers=$(printf '%s\n' "$headers" | tr -d '\r' | tr '[:upper:]' '[:lower:]')
                if printf '%s\n' "$headers" | grep -Eq '^(cf-ray:|cf-cache-status:|server:[[:space:]]*cloudflare([[:space:]]|$))'; then
                    suspected=1
                    printf '  HTTPS 响应头：发现 Cloudflare 特征（辅助证据）。\n'
                fi
                if printf '%s\n' "$headers" | grep -Eq '^x-amz-cf-(id|pop):'; then
                    suspected=1
                    printf '  HTTPS 响应头：发现 CloudFront 特征（辅助证据）。\n'
                fi
            else
                incomplete=1
                warn "  HTTPS 响应头检测失败（连接、证书或超时），不能据此认定没有 CDN。"
            fi
        fi
    fi
    if [ "$detected" -eq 1 ]; then
        CDN_STATUS=detected
        warn "[检测到 CDN] 建议考虑其他目标；允许的 SNI 仍可能产生转发流量。"
    elif [ "$suspected" -eq 1 ]; then
        CDN_STATUS=suspected
        warn "[疑似 CDN] 响应头仅为辅助证据，可能被修改或伪造。"
    elif [ "$incomplete" -eq 1 ]; then
        warn "[检测未完成] 无法确认是否使用 CDN。"
    else
        CDN_STATUS=not_detected
        ok "[未发现 CDN 特征] 检测范围有限，不代表确定没有 CDN。"
    fi
    return 0
}

confirm_sni_cdn() {
    local answer
    check_sni_cdn "$1"
    if [ -t 0 ] && { [ "$CDN_STATUS" = detected ] || [ "$CDN_STATUS" = suspected ]; }; then
        read -r -p "继续使用此 SNI？[Y/n]: " answer || return 1
        case "$answer" in n|N|no|NO) return 1 ;; esac
    fi
    return 0
}

validate_sni() {
    local value=${1%.} label
    local -a labels
    [ -n "$value" ] && [ "${#value}" -le 253 ] || return 1
    [[ "$value" =~ ^[A-Za-z0-9.-]+$ ]] || return 1
    [[ "$value" != .* && "$value" != *. && "$value" != *..* ]] || return 1
    IFS=. read -r -a labels <<<"$value"
    for label in "${labels[@]}"; do
        [ "${#label}" -le 63 ] || return 1
        [[ "$label" != -* && "$label" != *- ]] || return 1
    done
}

validate_port() {
    local value=$1
    [[ "$value" =~ ^[0-9]+$ ]] && [ "$value" -ge 1 ] && [ "$value" -le 65535 ]
}

public_key_from_private() {
    local private_key=$1
    local key_output
    key_output=$("$XRAY_BIN" x25519 -i "$private_key")
    printf '%s\n' "$key_output" | awk -F': ' '
        /Public key|PublicKey|Password/ { value = $2 }
        END { gsub(/[[:space:]]/, "", value); print value }
    '
}

saved_server_ip() {
    if [ -f "$XRAY_INFO" ]; then
        awk -F': ' '/^服务器:/ { print $2; exit }' "$XRAY_INFO"
    fi
}

repair_reality_config() {
    require_root
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"

    local old_target tmp_config
    old_target=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.target][0] // empty' "$XRAY_CONFIG")
    if [ -z "$old_target" ]; then
        test_xray_config "$XRAY_CONFIG" || die "当前配置校验失败。"
        regenerate_client_info_from_config
        ok "未发现需要转换的 target 字段，已重新生成客户端信息和二维码。"
        return
    fi

    tmp_config=$(mktemp --suffix=.json)
    jq --arg oldTarget "$old_target" '
        (.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.dest) = $oldTarget
        | del(.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.target)
    ' "$XRAY_CONFIG" >"$tmp_config"

    if ! sync_guard_config "$tmp_config" || ! test_xray_config "$tmp_config"; then
        rm -f "$tmp_config"
        die "修复后的配置校验失败，未覆盖原配置。"
    fi
    chown --reference="$XRAY_CONFIG" "$tmp_config"
    chmod --reference="$XRAY_CONFIG" "$tmp_config"
    mv "$tmp_config" "$XRAY_CONFIG"
    systemctl restart xray
    regenerate_client_info_from_config
    ok "Reality 配置已修复：target -> dest"
    ok "Xray 已重启，客户端信息和二维码已重新生成。"
}

# JSON string quoting is also valid YAML and protects names containing :/#/quotes.
print_clash_proxy() {
    local name=$1 server=$2 port=$3 uuid=$4 flow=$5 sni=$6 public_key=$7 short_id=$8
    jq -nr --arg name "$name" --arg server "$server" --arg port "$port" \
        --arg uuid "$uuid" --arg flow "$flow" --arg sni "$sni" \
        --arg public_key "$public_key" --arg short_id "$short_id" \
        --arg fingerprint "$FINGERPRINT" '
        "  - name: " + ($name | tojson),
        "    type: vless",
        "    server: " + ($server | tojson),
        "    port: " + ($port | tonumber | tostring),
        "    uuid: " + ($uuid | tojson),
        "    network: tcp",
        "    udp: true",
        "    tls: true",
        "    flow: " + ($flow | tojson),
        "    servername: " + ($sni | tojson),
        "    client-fingerprint: " + ($fingerprint | tojson),
        "    reality-opts:",
        "      public-key: " + ($public_key | tojson),
        "      short-id: " + ($short_id | tojson)'
}

regenerate_client_info_from_config() {
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"

    local uuid port flow email node_name sni short_id private_key public_key server_ip encoded_name link
    uuid=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .settings.clients[0].id][0] // empty' "$XRAY_CONFIG")
    port=$(jq -r '([.inbounds[] | select(.tag == "reality-sni-gate") | .port][0] // [.inbounds[] | select(.protocol == "vless") | .port][0]) // empty' "$XRAY_CONFIG")
    flow=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .settings.clients[0].flow][0] // empty' "$XRAY_CONFIG")
    email=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .settings.clients[0].email][0] // empty' "$XRAY_CONFIG")
    sni=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.serverNames[0]][0] // empty' "$XRAY_CONFIG")
    short_id=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.shortIds[0]][0] // empty' "$XRAY_CONFIG")
    private_key=$(jq -r '[.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.privateKey][0] // empty' "$XRAY_CONFIG")

    [ -n "$uuid" ] || die "无法从配置读取 UUID。"
    [ -n "$port" ] || die "无法从配置读取端口。"
    [ -n "$flow" ] || flow="$FLOW"
    [ -n "$sni" ] || die "无法从配置读取 SNI。"
    [ -n "$short_id" ] || die "无法从配置读取 Short ID。"
    [ -n "$private_key" ] || die "无法从配置读取 Private Key。"

    public_key=$(public_key_from_private "$private_key")
    [ -n "$public_key" ] || die "无法从 Private Key 推导 Public Key。"

    node_name=${email%@vless-reality}
    [ -n "$node_name" ] || node_name="My_VLESS"

    server_ip=$(saved_server_ip)
    if [ -z "${server_ip:-}" ]; then
        server_ip=$(curl -4fsS --max-time 8 https://api.ipify.org 2>/dev/null || \
            curl -4fsS --max-time 8 https://ipv4.icanhazip.com 2>/dev/null || \
            hostname -I 2>/dev/null | awk '{print $1}' || true)
    fi
    [ -n "${server_ip:-}" ] || read -r -p "请输入服务器公网 IP: " server_ip
    [ -n "$server_ip" ] || die "服务器 IP 不能为空。"

    encoded_name=$(printf '%s' "$node_name" | jq -sRr @uri)
    link="vless://${uuid}@$(uri_host "$server_ip"):${port}?type=tcp&security=reality&encryption=none&flow=${flow}&pbk=${public_key}&fp=${FINGERPRINT}&sni=${sni}&sid=${short_id}&spx=%2F#${encoded_name}"

    (umask 077; touch "$XRAY_INFO"; chmod 600 "$XRAY_INFO")
    cat >"$XRAY_INFO" <<EOF
节点名称: ${node_name}
服务器: ${server_ip}
端口: ${port}
协议: VLESS
传输: TCP
安全: REALITY
Flow: ${flow}
UUID: ${uuid}
SNI: ${sni}
Public Key: ${public_key}
Short ID: ${short_id}
Fingerprint: ${FINGERPRINT}
SpiderX: ${SPIDER_X}

VLESS 链接:
${link}

Clash/Mihomo YAML（复制到已有 proxies: 下，不要重复添加 proxies:）:
$(print_clash_proxy "$node_name" "$server_ip" "$port" "$uuid" "$flow" "$sni" "$public_key" "$short_id")
EOF

    save_qr "$link" || warn "无法保存二维码图片。"
}

save_qr() (
    umask 077
    local staged
    staged=$(mktemp "$XRAY_QR.XXXXXXXX") || return 1
    trap 'rm -f "$staged"' EXIT
    if command -v qrencode >/dev/null && printf '%s' "$1" | qrencode -t PNG -o "$staged" && mv -fT "$staged" "$XRAY_QR"; then
        echo "二维码图片已保存到：$XRAY_QR"
    else
        rm -f "$XRAY_QR"
        warn "二维码图片未生成，请复制导入链接。"
    fi
)

render_qr() {
    if command -v qrencode >/dev/null; then
        echo "节点二维码（含凭据，请勿公开）"
        printf '%s' "$1" | qrencode -t ANSIUTF8 -m 4 || warn "二维码生成失败，请复制链接。"
        save_qr "$1" || warn "无法保存二维码图片。"
    else
        warn "请安装 qrencode 后重试。"
        printf '%s\n' "$1"
    fi
}

show_info() {
    if [ ! -f "$XRAY_INFO" ] || ! grep -q '^Clash/Mihomo YAML' "$XRAY_INFO"; then
        regenerate_client_info_from_config
    fi
    cat "$XRAY_INFO"
    if [ -f "$XRAY_CONFIG" ]; then
        echo "当前 Xray DNS:"
        jq -r '.dns.servers // [] | .[]' "$XRAY_CONFIG" 2>/dev/null || true
    fi
    show_qr
}

show_qr() {
    if [ ! -f "$XRAY_INFO" ]; then
        regenerate_client_info_from_config
    fi
    local link
    link=$(awk '/^VLESS 链接:$/ { getline; print; exit }' "$XRAY_INFO")
    [[ $link == vless://* ]] || die "无法读取 VLESS 链接。"
    render_qr "$link"
}

change_sni() {
    require_root
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"

    local new_sni tmp_config
    new_sni=${1:-}
    if [ -z "$new_sni" ]; then
        read -r -p "请输入新的 SNI 域名: " new_sni
    fi
    validate_sni "$new_sni" || die "SNI 格式不正确。"
    confirm_sni_cdn "$new_sni" || { warn "已取消修改 SNI，原配置未修改。"; return 0; }

    tmp_config=$(mktemp --suffix=.json)
    jq --arg sni "$new_sni" '
        (.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.dest) = ($sni + ":443")
        | del(.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.target)
        | (.inbounds[] | select(.protocol == "vless") | .streamSettings.realitySettings.serverNames) = [$sni]
    ' "$XRAY_CONFIG" >"$tmp_config"

    if ! sync_guard_config "$tmp_config" || ! test_xray_config "$tmp_config"; then
        rm -f "$tmp_config"
        die "新 SNI 配置校验失败，未覆盖原配置。"
    fi
    chown --reference="$XRAY_CONFIG" "$tmp_config"
    chmod --reference="$XRAY_CONFIG" "$tmp_config"
    mv "$tmp_config" "$XRAY_CONFIG"
    systemctl restart xray
    regenerate_client_info_from_config
    ok "SNI 已更新为：$new_sni"
    ok "Xray 已重启，客户端信息和二维码已重新生成。"
}

change_port() {
    require_root
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"

    local new_port old_port tmp_config
    new_port=${1:-}
    if [ -z "$new_port" ]; then
        read -r -p "请输入新的监听端口: " new_port
    fi
    validate_port "$new_port" || die "端口必须是 1-65535 之间的数字。"

    old_port=$(jq -r '([.inbounds[] | select(.tag == "reality-sni-gate") | .port][0] // [.inbounds[] | select(.protocol == "vless") | .port][0]) // empty' "$XRAY_CONFIG")
    if [ "$new_port" = "$old_port" ]; then
        warn "新端口与当前端口相同，无需修改。"
        return
    fi

    tmp_config=$(mktemp --suffix=.json)
    jq --argjson port "$new_port" '
        if any(.inbounds[]; .tag == "reality-sni-gate") then
            (.inbounds[] | select(.tag == "reality-sni-gate") | .port) = $port
        else (.inbounds[] | select(.protocol == "vless") | .port) = $port end
    ' "$XRAY_CONFIG" >"$tmp_config"

    if ! sync_guard_config "$tmp_config" || ! test_xray_config "$tmp_config"; then
        rm -f "$tmp_config"
        die "新端口配置校验失败，未覆盖原配置。"
    fi
    chown --reference="$XRAY_CONFIG" "$tmp_config"
    chmod --reference="$XRAY_CONFIG" "$tmp_config"
    mv "$tmp_config" "$XRAY_CONFIG"
    systemctl restart xray
    regenerate_client_info_from_config
    ok "端口已更新为：$new_port"
    ok "Xray 已重启，客户端信息和二维码已重新生成。"
}

validate_dns_value() {
    local value=$1
    [[ "$value" =~ ^[A-Za-z0-9:._-]+$ ]]
}

change_dns() {
    require_root
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"

    local dns1 dns2 tmp_config
    dns1=${1:-}
    dns2=${2:-}

    if [ -z "$dns1" ]; then
        read -r -p "请输入主 DNS [默认: ${DEFAULT_DNS_1}]: " dns1
        dns1=${dns1:-$DEFAULT_DNS_1}
    fi
    if [ -z "$dns2" ]; then
        read -r -p "请输入备用 DNS [默认: ${DEFAULT_DNS_2}]: " dns2
        dns2=${dns2:-$DEFAULT_DNS_2}
    fi

    validate_dns_value "$dns1" || die "主 DNS 格式不正确。"
    validate_dns_value "$dns2" || die "备用 DNS 格式不正确。"

    tmp_config=$(mktemp --suffix=.json)
    jq --arg dns1 "$dns1" --arg dns2 "$dns2" '
        .dns = {
            servers: [$dns1, $dns2],
            queryStrategy: "UseIPv4"
        }
    ' "$XRAY_CONFIG" >"$tmp_config"

    if ! sync_guard_config "$tmp_config" || ! test_xray_config "$tmp_config"; then
        rm -f "$tmp_config"
        die "新 DNS 配置校验失败，未覆盖原配置。"
    fi
    chown --reference="$XRAY_CONFIG" "$tmp_config"
    chmod --reference="$XRAY_CONFIG" "$tmp_config"
    mv "$tmp_config" "$XRAY_CONFIG"
    systemctl restart xray
    ok "DNS 已更新为：$dns1, $dns2"
    ok "Xray 已重启。"
}

# Filter the REALITY target connection; VLESS itself keeps the public listener.
guard_config() {
    local input=$1 output=$2 internal_port=${3:-45987}
    jq --argjson internal "$internal_port" '
        [.inbounds[] | select(.protocol == "vless")] as $v
        | if ($v | length) != 1 or $v[0].streamSettings.security != "reality"
          then error("仅支持单个 VLESS REALITY 入站") else . end
        | $v[0] as $v
        | ([.inbounds[] | select(.tag == "reality-sni-gate")][0] // null) as $old
        | ([.inbounds[] | select(.tag == "reality-target-gate")][0] // null) as $gate
        | ($v.streamSettings.realitySettings.serverNames | map(select(length > 0) | "full:" + .)) as $names
        | if ($names | length) == 0 then error("缺少非空 SNI") else . end
        | ($old.port // $v.port) as $public
        | ($gate.port // (if $old != null then $v.port else $internal end)) as $private
        | if $public == $private or any(.inbounds[];
            .protocol != "vless" and .tag != "reality-sni-gate" and .tag != "reality-target-gate" and .port == $private)
          then error("内部端口与其他入站端口冲突") else . end
        | ($v.streamSettings.realitySettings.target // $v.streamSettings.realitySettings.dest) as $target
        | (if $gate != null and $target == ("127.0.0.1:" + ($gate.port | tostring))
           then $gate.settings
           else ($target | capture("^(?<address>.+):(?<port>[0-9]+)$")
                 | .port |= tonumber | .address |= ltrimstr("[") | .address |= rtrimstr("]")) end) as $remote
        | if $remote == null then error("不支持的 REALITY 目标格式") else . end
        | .inbounds = ([{
            tag: "reality-target-gate", listen: "127.0.0.1",
            port: $private, protocol: "dokodemo-door",
            settings: {address: $remote.address, port: $remote.port, network: "tcp"},
            sniffing: {enabled: true, destOverride: ["tls"], routeOnly: true}
          }] + [.inbounds[] | select(.tag != "reality-sni-gate" and .tag != "reality-target-gate")
            | if .protocol == "vless" then
                .listen = ($old.listen // $v.listen // "0.0.0.0") | .port = $public
                | .streamSettings.realitySettings.dest = ("127.0.0.1:" + ($private | tostring))
                | del(.streamSettings.realitySettings.target)
              else . end])
        | .outbounds = ([.outbounds[] | select(.tag != "reality-gate-direct" and .tag != "reality-gate-block")]
            + [{tag: "reality-gate-direct", protocol: "freedom", settings: {domainStrategy: "UseIPv4"}},
               {tag: "reality-gate-block", protocol: "blackhole"}])
        | .routing.rules = ([
            {type: "field", inboundTag: ["reality-target-gate"], domain: $names, outboundTag: "reality-gate-direct"},
            {type: "field", inboundTag: ["reality-target-gate"], outboundTag: "reality-gate-block"}
          ] + [(.routing.rules // [])[] | select(
            ((.inboundTag // []) | index("reality-sni-gate")) == null and
            ((.inboundTag // []) | index("reality-target-gate")) == null)])
    ' "$input" >"$output" || return 1
    [ -s "$output" ]
}

choose_guard_port() {
    local candidate listeners
    listeners=$(ss -H -ltn) || return 1
    for candidate in {45987..46087}; do
        if ! jq -e --argjson p "$candidate" 'any(.inbounds[]; .port == $p)' "$XRAY_CONFIG" >/dev/null &&
           ! printf '%s\n' "$listeners" | awk '{print $4}' | grep -Eq ":${candidate}$"; then
            printf '%s\n' "$candidate"
            return
        fi
    done
    die "未找到可用的内部端口。"
}

sync_guard_config() {
    local path=$1 tmp
    if jq -e 'any(.inbounds[]; .tag == "reality-sni-gate" or .tag == "reality-target-gate")' "$path" >/dev/null; then
        tmp=$(mktemp "${path}.guard.XXXXXX")
        if ! guard_config "$path" "$tmp"; then
            rm -f "$tmp"
            return 1
        fi
        cat "$tmp" >"$path"
        rm -f "$tmp"
    fi
}

enable_blackhole() {
    require_root
    [ -f "$XRAY_CONFIG" ] || die "未找到配置文件：$XRAY_CONFIG"
    local tmp backup internal_port
    internal_port=$(choose_guard_port)
    tmp=$(mktemp "${XRAY_CONFIG}.guard.XXXXXX")
    if ! guard_config "$XRAY_CONFIG" "$tmp" "$internal_port" || ! test_xray_config "$tmp"; then
        rm -f "$tmp"
        die "黑洞配置校验失败，原配置未修改。"
    fi
    backup=$(mktemp "${XRAY_CONFIG}.backup.XXXXXX")
    cp -p "$XRAY_CONFIG" "$backup"
    # Preserve the existing service-readable ownership and mode.
    chown --reference="$XRAY_CONFIG" "$tmp"
    chmod --reference="$XRAY_CONFIG" "$tmp"
    mv "$tmp" "$XRAY_CONFIG"
    if ! systemctl restart xray || ! systemctl is-active --quiet xray; then
        mv "$backup" "$XRAY_CONFIG"
        systemctl restart xray || true
        die "启动失败，已恢复原配置。"
    fi
    rm -f "$backup"
    ok "SNI 黑洞防护已启用，客户端链接不变。"
    warn "目标转发仅放行配置中的 SNI；访问允许的目标仍会消耗带宽。"
}


restart_service() {
    require_root
    systemctl restart xray
    ok "Xray 已重启。"
}

status_service() {
    systemctl status xray --no-pager
}

manager_menu() {
    local choice command_name
    while true; do
        printf '\n%s\n' '======== VLESS 管理菜单 ========
[ 1]  查看节点和二维码
[ 2]  显示二维码
[ 3]  查看服务状态
[ 4]  启动服务
[ 5]  停止服务
[ 6]  重启服务
[ 7]  查看日志
[ 8]  版本管理
[ 9]  修改端口
[10]  修改 DNS
[11]  修复 REALITY 配置
[12]  启用 SNI 黑洞防护
[13]  修改 SNI
[14]  卸载
[ 0]  退出'
        read -rp '请选择 > ' choice || break
        case $choice in
            1) command_name=show ;; 2) command_name=qr ;; 3) command_name=status ;;
            4) command_name=start ;; 5) command_name=stop ;; 6) command_name=restart ;;
            7) command_name=logs ;; 8) command_name=versions ;; 9) command_name=port ;;
            10) command_name=dns ;; 11) command_name=repair ;; 12) command_name=blackhole ;;
            13) command_name=sni ;; 14) command_name=uninstall ;;
            0) break ;; *) warn "无效选项"; continue ;;
        esac
        set +e
        (set -e; dispatch "$command_name")
        set -e
        if [[ $command_name == uninstall && ! -e $MANAGER_BIN ]]; then break; fi
    done
}

usage() {
    cat <<EOF
用法:
  bash X2rayVlessInstall.sh              首次安装/重装
  vless                打开管理菜单
  vless versions        服务端版本管理（check 查询，upgrade 升级稳定版）
  vless show           查看节点信息
  vless start|stop|logs  启动、停止或查看日志
  vless qr             输出二维码
  vless sni <domain>   修改 SNI
  vless port <端口>     修改 VLESS 监听端口
  vless dns <主DNS> <备用DNS>
                         修改 Xray DNS，例如：vless dns 1.1.1.1 8.8.8.8
  vless restart        重启 Xray
  vless status         查看状态
  vless repair         转换 Reality target 字段为兼容字段 dest
  vless blackhole      启用 SNI 黑洞防护（保留客户端链接）
  vless update-manager 更新 vless 管理命令，不重装节点
  vless install        检查旧安装或重新安装
  vless uninstall      检查并卸载

说明:
  安装完成后直接输入 vless 打开菜单。
  修改 SNI、端口或 DNS 会先校验配置，通过后自动重启 Xray。
EOF
}

main() {
    banner
    require_root
    check_os
    local plan
    if [[ -n ${1:-} ]]; then
        history_flow version
    else
        history_flow
    fi
    case $plan in
        done) return 0 ;;
        refresh) dispatch update-manager; return ;;
        preserve)
            [[ -s $XRAY_CONFIG ]] || die '没有可保留的 Xray 配置。'
            install_dependencies
            install_xray "${1:-}"
            test_xray_config "$XRAY_CONFIG" || die '现有配置校验失败，已保留原文件。'
            systemctl daemon-reload
            systemctl restart xray
            install_manager_command
            ok '已重装 Xray，保留原有节点配置。'
            return ;;
    esac
    install_dependencies
    install_xray "${1:-}"
    ask_settings
    generate_values
    write_config
    enable_bbr
    restart_xray
    get_public_ip
    print_result
}

dispatch() {
    local command_name
    command_name=${1:-}

    case "$command_name" in
        "" )
            if [ "$(basename "$0")" = "vless" ]; then
                manager_menu
            else
                main
            fi
            ;;
        versions|check|upgrade) require_root; manage_versions "$command_name" ;;
        install) main ;;
        uninstall) require_root; history_flow uninstall ;;
        menu) manager_menu ;;
        start|stop) require_root; systemctl "$command_name" xray ;;
        logs) journalctl -u xray -n 80 --no-pager ;;
        show|info) show_info ;;
        qr) show_qr ;;
        sni|change-sni) shift; change_sni "${1:-}" ;;
        port|change-port) shift; change_port "${1:-}" ;;
        dns|change-dns) shift; change_dns "${1:-}" "${2:-}" ;;
        restart) restart_service ;;
        status) status_service ;;
        repair) repair_reality_config ;;
        blackhole) enable_blackhole ;;
        update-manager|update)
            require_root
            if ! command -v qrencode >/dev/null; then
                apt-get update && apt-get install -y qrencode || warn '请手动安装 qrencode。'
            fi
            install_manager_command ;;
        help|-h|--help) usage ;;
        *) usage; exit 1 ;;
    esac
}

dispatch "$@"
}
vless_main "$@"
