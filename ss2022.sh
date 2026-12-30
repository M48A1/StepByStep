#!/usr/bin/env bash
# Version: 1.5.1 | Date: 2026-12-30
set -Eeuo pipefail

# One-click Shadowsocks 2022 installer for Linux.
# Project: https://github.com/shadowsocks/shadowsocks-rust

readonly APP="ss2022"
readonly SCRIPT_VERSION="1.5.1"
readonly CONF_DIR="/etc/shadowsocks-rust"
readonly CONF_FILE="${CONF_DIR}/config.json"
readonly SERVICE_FILE="/etc/systemd/system/${APP}.service"
readonly BIN="/usr/local/bin/ssserver"
readonly MANAGER="/usr/local/bin/ss2022"
readonly DEFAULT_PORT="8388"
readonly DEFAULT_METHOD="2022-blake3-aes-256-gcm"

log() { printf '[%s] %s\n' "$APP" "$*"; }
die() { printf '[%s] ERROR: %s\n' "$APP" "$*" >&2; exit 1; }

# ssserver 的 black_list 按客户端来源地址过滤 TCP/UDP。
# 地址库：https://github.com/gaoyifan/china-operator-ip
# 不修改系统防火墙；经境外中转的连接只能识别到中转 IP。
prepare_cn_acl() {
  local input="$1" prepared="$2" base
  base='https://raw.githubusercontent.com/gaoyifan/china-operator-ip/ip-lists'
  log '下载中国大陆 IPv4 / IPv6 网段，失败时保留原有规则'
  curl -fsSL --proto '=https' --tlsv1.2 --connect-timeout 15 --max-time 120 --retry 3 "${base}/china.txt" -o "${prepared}/cn4"
  curl -fsSL --proto '=https' --tlsv1.2 --connect-timeout 15 --max-time 120 --retry 3 "${base}/china6.txt" -o "${prepared}/cn6"
  python3 - "$input" "$prepared" "${CONF_DIR}/cn-block.acl" <<'SS2022_CN_PY'
import ipaddress
import json
import os
import pathlib
import sys

conf = pathlib.Path(sys.argv[1])
work = pathlib.Path(sys.argv[2])
acl = pathlib.Path(sys.argv[3])
config = json.loads(conf.read_text())
# 避免悄悄覆盖用户自己设置的其他 ACL。
for item in [config] + config.get('servers', []):
    if item.get('acl') and item['acl'] != str(acl):
        sys.exit('检测到自定义 ACL，请先手动合并规则：' + item['acl'])
networks = []
for version in (4, 6):
    entries = set()
    for line in (work / ('cn' + str(version))).read_text().splitlines():
        line = line.split('#', 1)[0].strip()
        if not line:
            continue
        net = ipaddress.ip_network(line, strict=True)
        if net.version != version or net.prefixlen == 0:
            sys.exit('网段类型错误或包含默认路由，拒绝更新')
        entries.add(net)
    if len(entries) < 100:
        sys.exit('网段列表过少，拒绝更新，保留旧规则')
    networks.extend(sorted(entries, key=lambda n: (int(n.network_address), n.prefixlen)))
    print('IPv%d：%d 个网段' % (version, len(entries)))
servers = config.get('servers', [])
v4_ports = {x.get('server_port') for x in servers if x.get('server') == '0.0.0.0'}
v6_ports = {x.get('server_port') for x in servers if x.get('server') == '::'}
if v4_ports & v6_ports:
    config['ipv6_only'] = True
config['acl'] = str(acl)
for server in config.get('servers', []):
    server['acl'] = str(acl)
(work / 'acl').write_text('[accept_all]\n[black_list]\n' + '\n'.join(map(str, networks)) + '\n')
(work / 'config').write_text(json.dumps(config, indent=2) + '\n')
os.chmod(work / 'acl', 0o600)
os.chmod(work / 'config', 0o600)
SS2022_CN_PY
}

update_cn_acl() (
  set -Eeuo pipefail
  [[ -s "$CONF_FILE" ]] || die '请先安装 SS2022'
  command -v python3 >/dev/null || die '请先安装 python3'
  work='' changed=0 committed=0 was_active=0 was_enabled=0
  change_paths=()
  work="$(mktemp -d)"
  trap 'finish_changes "$?"' EXIT
  trap 'exit 130' INT
  trap 'exit 143' TERM
  mkdir "${work}/prepared"
  validate_config "$CONF_FILE"
  prepare_cn_acl "$CONF_FILE" "${work}/prepared"
  backup_changes "$CONF_FILE" "${CONF_DIR}/cn-block.acl"
  changed=1
  atomic_install "${work}/prepared/acl" "${CONF_DIR}/cn-block.acl" 0600
  atomic_install "${work}/prepared/config" "$CONF_FILE" 0600
  restart_and_check
  committed=1
  log '中国大陆来源 IP 屏蔽已生效（IPv4 / IPv6，TCP / UDP）'
)

unblock_cn() (
  set -Eeuo pipefail
  [[ -s "$CONF_FILE" ]] || die '请先安装 SS2022'
  command -v python3 >/dev/null || die '请先安装 python3'
  work='' changed=0 committed=0 was_active=0 was_enabled=0
  change_paths=()
  work="$(mktemp -d)"
  trap 'finish_changes "$?"' EXIT
  trap 'exit 130' INT
  trap 'exit 143' TERM
  validate_config "$CONF_FILE"
  python3 - "$CONF_FILE" "${work}/config" "${CONF_DIR}/cn-block.acl" <<'SS2022_UNBLOCK_PY'
import json
import os
import pathlib
import sys

config = json.loads(pathlib.Path(sys.argv[1]).read_text())
for item in [config] + config.get('servers', []):
    if item.get('acl') == sys.argv[3]:
        del item['acl']
    elif item.get('acl'):
        print('保留自定义 ACL：' + item['acl'])
output = pathlib.Path(sys.argv[2])
output.write_text(json.dumps(config, indent=2) + '\n')
os.chmod(output, 0o600)
SS2022_UNBLOCK_PY
  backup_changes "$CONF_FILE" "${CONF_DIR}/cn-block.acl"
  changed=1
  atomic_install "${work}/config" "$CONF_FILE" 0600
  rm -f "${CONF_DIR}/cn-block.acl"
  restart_and_check
  committed=1
  log '已解除本脚本的中国大陆来源 IP 屏蔽；节点地址、端口和密码保持不变'
)

get_node_name() {
  local name_file="${CONF_FILE%/*}/node-name"
  if [[ -s "$name_file" ]]; then
    cat "$name_file"
  else
    printf '%s' 'SS2022'
  fi
}

encode_node_name() {
  # 按 UTF-8 字节编码，兼容中文、空格、#、& 等名称字符。
  local LC_ALL=C value="$1" char i byte
  for ((i=0; i<${#value}; i++)); do
    char="${value:i:1}"
    case "$char" in
      [a-zA-Z0-9.~_-]) printf '%s' "$char" ;;
      *) printf -v byte '%d' "'$char"; printf '%%%02X' "$((byte & 255))" ;;
    esac
  done
}

install_manager_command() (
  if [[ -e $MANAGER || -L $MANAGER ]]; then
    [[ -f $MANAGER && ! -L $MANAGER ]] && ss_manager "$MANAGER" || die '管理命令路径被其他文件占用。'
  fi
  staged='' key=''
  staged="$(mktemp "${MANAGER}.XXXXXX")"
  trap 'rm -f "$staged"' EXIT
  {
    printf '#!/usr/bin/env bash\nset -Eeuo pipefail\n'
    for key in APP SCRIPT_VERSION CONF_DIR CONF_FILE SERVICE_FILE BIN MANAGER DEFAULT_PORT DEFAULT_METHOD; do
      printf 'readonly %s=%q\n' "$key" "${!key}"
    done
    # 从内存里的函数生成完整管理命令，支持 bash <(curl ...) 和 curl | bash。
    declare -f valid_release parse_release_sha256 download_release_asset release_api latest_release load_releases core_version newer_release manage_versions apply_release log die prepare_cn_acl update_cn_acl unblock_cn get_node_name encode_node_name install_manager_command prompt choose_node_name write_config menu usage inspect_config history_flow ss_manager show_config show_node uninstall_server detect_arch install_tools install_server dispatch validate_config atomic_install backup_changes finish_changes restart_and_check main
    printf '\nif [[ "${BASH_SOURCE[0]:-$0}" == "$0" ]]; then main "$@"; fi\n'
  } > "$staged"
  bash -n "$staged"
  chmod 0755 "$staged"
  mv -fT "$staged" "$MANAGER"
  log "管理命令已更新：ss2022 v${SCRIPT_VERSION}"
)

prompt() {
  # 管道安装时 stdin 是脚本源码，交互必须从终端读取。
  if [[ -t 0 ]]; then
    IFS= read -r -p "$1" "$2" || die '输入已结束，操作取消'
  elif [[ -r /dev/tty ]] && { true </dev/tty; } 2>/dev/null; then
    IFS= read -r -p "$1" "$2" </dev/tty || die '输入已结束，操作取消'
  else
    die '此操作需要交互终端。请先将脚本保存为 ss2022.sh，再运行 sudo bash ss2022.sh'
  fi
}

choose_node_name() {
  local default_name
  default_name="$(get_node_name)"
  prompt "请输入节点名称 [默认 ${default_name}]：" node_name
  node_name="${node_name:-$default_name}"
}

write_config() {
  local output_file="${1:-$CONF_FILE}" password
  password="${SS_PASSWORD:-$(openssl rand -base64 32 | tr -d '\n')}"
  printf '%s' "$password" | grep -Eq '^[A-Za-z0-9+/=]+$' || die '密码包含非法字符'
  cat > "$output_file" <<EOF
{
  "server": "0.0.0.0",
  "server_port": ${port},
  "method": "${method}",
  "password": "${password}",
  "mode": "tcp_and_udp",
  "fast_open": true
}
EOF
  chmod 600 "$output_file"
}

menu() {
  local action command_name
  while true; do
    printf '\n%s\n' '======== SS2022 管理菜单 ========
[ 1]  查看节点和二维码
[ 2]  显示二维码
[ 3]  查看服务状态
[ 4]  启动服务
[ 5]  停止服务
[ 6]  重启服务
[ 7]  查看日志
[ 8]  版本管理
[ 9]  检查或删除配置
[10]  启用或更新大陆来源 IP 屏蔽（重启服务）
[11]  解除大陆来源 IP 屏蔽（重启服务）
[12]  安装或重新安装
[13]  卸载
[ 0]  退出'
    prompt '请选择 > ' action
    case "$action" in
      1) command_name=show ;; 2) command_name=qr ;; 3) command_name=status ;;
      4) command_name=start ;; 5) command_name=stop ;; 6) command_name=restart ;;
      7) command_name=logs ;; 8) command_name=versions ;; 9) command_name=config ;;
      10) command_name=block-cn ;; 11) command_name=unblock-cn ;; 12) command_name=install ;; 13) command_name=uninstall ;;
      0) break ;; *) echo '无效选项'; continue ;;
    esac
    set +e
    (set -e; dispatch "$command_name")
    set -e
    if [[ ! -e $MANAGER ]]; then break; fi
  done
}

usage() {
  cat <<EOF
用法：
  ss2022                 打开管理菜单
  ss2022 versions        服务端版本管理（check 查询，upgrade 升级稳定版）
  ss2022 start|stop      启动或停止服务
  ss2022 qr              显示链接和二维码
  ss2022 show            显示节点配置和二维码
  ss2022 status          查看服务状态
  ss2022 restart         重启服务
  ss2022 logs            查看最近日志
  ss2022 config          检查或删除配置
  ss2022 install         安装或重新安装
  ss2022 uninstall       完整卸载
  ss2022 block-cn        启用中国大陆来源 IP 屏蔽并重启服务
  ss2022 update-cn       更新 IPv4 / IPv6 网段并重启服务
  ss2022 unblock-cn      解除本脚本的大陆来源 IP 屏蔽并重启服务
  bash ss2022.sh update-manager  仅更新管理命令，不重装或重启服务
  ss2022 version         显示脚本版本

选择保留配置重装可沿用密码和访问规则。只更新菜单请使用 update-manager。
安装默认不屏蔽中国大陆来源 IP。
旧版安装可执行 bash ss2022.sh unblock-cn 解除屏蔽，无需重装或更换密码。
仅在需要屏蔽时执行 ss2022 block-cn；启用后网段需手动执行 ss2022 update-cn 更新。
EOF
}

inspect_config() {
  if [[ ! -f "$CONF_FILE" ]]; then
    log "配置文件不存在：$CONF_FILE"
    return 0
  fi
  printf '\n===== 当前配置文件（密码已隐藏） =====\n'
  sed 's/"password"[[:space:]]*:[[:space:]]*"[^"]*"/"password": "********"/g' "$CONF_FILE"
  printf '\n配置文件路径：%s\n' "$CONF_FILE"
  prompt '是否删除当前配置文件？输入 DELETE 确认：' confirm
  if [[ "$confirm" == "DELETE" ]]; then
    systemctl disable --now "${APP}.service" 2>/dev/null || true
    rm -f "$CONF_FILE"
    log "配置文件已删除，服务已停止"
  else
    log "已取消删除"
  fi
}

ss_manager() {
  grep -Fq 'shadowsocks-rust' "$1" && grep -Fq 'install_manager_command' "$1" && grep -q 'ss2022' "$1"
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
    "https://api.github.com/repos/shadowsocks/shadowsocks-rust/releases$1"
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
  [[ -x $BIN && ! -L $BIN ]] && grep -aiq 'shadowsocks' "$BIN" || return 0
  raw=$("$BIN" --version 2>/dev/null) || return 0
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
    printf '\n======== SS2022 版本管理 ========\n'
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

apply_release() { install_server "$1"; }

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
    manager_path=$MANAGER
    service_name=$APP.service
    unit_path=$SERVICE_FILE
    ss_unit() { grep -Fxq "ExecStart=$BIN -c $CONF_FILE" "$1"; }
    ss_config() { validate_config "$1" >/dev/null 2>&1; }
    ss_binary() { grep -aiq 'shadowsocks' "$1"; }
    ss_acl() { grep -Fxq '[black_list]' "$1"; }
    cache_matches() { tar -tJf "$1" 2>/dev/null | grep -E '(^|/)ssserver$' >/dev/null; }
    check_dir "$CONF_DIR"
    inspect 菜单 "$MANAGER" ss_manager
    for p in "$MANAGER".??????; do inspect 菜单 "$p" ss_manager optional; done
    for p in "$CONF_FILE".??????; do inspect 临时配置 "$p" ss_config optional; done
    for p in "$SERVICE_FILE".??????; do inspect 临时服务 "$p" ss_unit optional; done
    for p in "$BIN".??????; do inspect 临时程序 "$p" ss_binary optional; done
    inspect 服务 "$SERVICE_FILE" ss_unit
    inspect 程序 "$BIN" ss_binary
    inspect 配置 "$CONF_FILE" ss_config
    inspect 访问规则 "$CONF_DIR/cn-block.acl" ss_acl
    inspect 节点 "$CONF_DIR/node-name"
    if exists "$SERVICE_FILE.d"; then keep_path "$SERVICE_FILE.d" '自定义服务设置' conflict; fi
    for root in /tmp /var/tmp /root /var/cache/ss2022; do
      if [[ $root == /tmp || $root == /var/tmp ]]; then inspect_cache "$root"/tmp.??????????/shadowsocks-v*.tar.xz; fi
      inspect_cache "$root"/shadowsocks-v*.tar.xz "$root"/ss2022*.tar.xz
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
    if [[ -e $BIN || -e $CONF_FILE || -e $SERVICE_FILE || -e $CONF_DIR/node-name || -e $CONF_DIR/cn-block.acl ]]; then plan=preserve; fi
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

show_config() {
  [[ -f "$CONF_FILE" ]] || die "配置文件不存在：$CONF_FILE"
  sed 's/"password"[[:space:]]*:[[:space:]]*"[^"\\]*\(\\.[^"\\]*\)*"/"password": "********"/g' "$CONF_FILE"
}

show_node() {
  [[ -s "$CONF_FILE" ]] || die '尚未安装或配置文件不存在'
  command -v python3 >/dev/null || die '读取节点配置需要 python3'
  local fields bind_value port_value method_value password_value host_value uri_host userinfo uri node_name qx_name
  # JSON 解析兼容单行、缩进、单栈和双栈配置，不用 sed 猜字段。
  fields="$(python3 - "$CONF_FILE" <<'SS2022_NODE_PY'
import json
import sys
config = json.load(open(sys.argv[1]))
server = config['servers'][0] if config.get('servers') else config
for key in ('server', 'server_port', 'method', 'password'):
    value = str(server[key])
    if not value or '\n' in value or '\r' in value:
        sys.exit('配置字段为空或包含换行：' + key)
    print(value)
SS2022_NODE_PY
)" || die '无法解析节点配置'
  {
    IFS= read -r bind_value
    IFS= read -r port_value
    IFS= read -r method_value
    IFS= read -r password_value
  } <<< "$fields"
  host_value="${SS_HOST:-}"
  if [[ -z "$host_value" ]]; then
    case "$bind_value" in
      0.0.0.0) host_value="$(curl -4fsS --max-time 5 https://api.ipify.org 2>/dev/null || true)" ;;
      ::) host_value="$(curl -6fsS --max-time 5 https://api6.ipify.org 2>/dev/null || true)" ;;
      *) host_value="$bind_value" ;;
    esac
  fi
  if [[ -z "$host_value" && -t 0 ]]; then
    prompt '无法自动获取地址，请输入公网 IP 或域名：' host_value
  fi
  [[ -n "$host_value" ]] || die '无法获取公网地址，请指定：sudo env SS_HOST=服务器IP或域名 bash ss2022.sh show'
  uri_host="$host_value"
  if [[ "$uri_host" == *:* && "$uri_host" != \[*\] ]]; then
    uri_host="[${uri_host}]"
  fi
  # 与 jinqians/ss-2022.sh 的 b64_url / View 使用相同的分享编码：
  # Base64URL(method:原始密码)，去掉换行和 padding。
  # 这是客户端兼容格式，不是 SIP002 为 AEAD-2022 指定的百分号编码格式。
  userinfo="$(printf '%s' "${method_value}:${password_value}" | base64 | tr '+/' '-_' | tr -d '=\r\n')"
  node_name="$(get_node_name)"
  uri="ss://${userinfo}@${uri_host}:${port_value}#$(encode_node_name "$node_name")"
  if [[ ${1:-} == qr ]]; then
    printf '%s\n' "$uri"
  else
    printf '\n===== SS2022 节点配置 =====\n'
    printf '节点名称：%s\n' "$node_name"
    printf '服务器：%s\n端口：%s\n加密：%s\n密码：%s\n\n节点导入链接（复制下一整行到“输入 SS URI”）：\n%s\n' "$host_value" "$port_value" "$method_value" "$password_value" "$uri"
    # Quantumult X 原生配置使用原始 Base64 密钥，不使用 URI 的百分号编码。
    # 逗号是字段分隔符；节点名称中的逗号和换行不能原样写入配置行。
    qx_name="${node_name//,/，}"
    qx_name="${qx_name//$'\r'/ }"
    qx_name="${qx_name//$'\n'/ }"
    printf '\nQuantumult X 配置（复制下一整行到配置文件的 [server_local] 下）：\n'
    printf 'shadowsocks=%s:%s, method=%s, password=%s, fast-open=true, udp-relay=true, tag=%s\n' "$uri_host" "$port_value" "$method_value" "$password_value" "${qx_name:-SS2022}"
  fi
  if command -v qrencode >/dev/null 2>&1; then
    printf '\n节点导入二维码（与上方链接相同）：\n'
    printf '%s' "$uri" | qrencode -t ANSIUTF8 -m 4 || log '二维码生成失败，请复制链接'
  else
    log '未安装 qrencode，暂时无法输出二维码'
  fi
}

uninstall_server() {
  local plan
  history_flow uninstall
}

detect_arch() {
  case "$(uname -m)" in
    # 使用静态链接的 musl 构建，避免旧版 Debian/Ubuntu 的 glibc
    # 无法运行上游 GNU 构建。
    x86_64|amd64) echo "x86_64-unknown-linux-musl" ;;
    aarch64|arm64) echo "aarch64-unknown-linux-musl" ;;
    *) die "不支持的架构：$(uname -m)，目前支持 x86_64 和 arm64" ;;
  esac
}

install_tools() {
  local id=""
  [[ -r /etc/os-release ]] && . /etc/os-release && id="${ID:-}"
  case "$id" in
    debian|ubuntu|linuxmint)
      apt-get update
      DEBIAN_FRONTEND=noninteractive apt-get install -y curl ca-certificates openssl python3 jq qrencode tar xz-utils
      ;;
    rocky|almalinux|centos|rhel|fedora)
      (command -v dnf >/dev/null && dnf install -y curl ca-certificates openssl python3 jq tar xz) || yum install -y curl ca-certificates openssl python3 jq tar xz
      if command -v dnf >/dev/null; then
        dnf install -y qrencode || log 'qrencode 安装失败，将只输出节点链接'
      else
        yum install -y qrencode || log 'qrencode 安装失败，将只输出节点链接'
      fi
      ;;
    *)
      command -v curl >/dev/null || die "请先安装 curl、ca-certificates 和 openssl"
      command -v openssl >/dev/null || die "请先安装 openssl"
      command -v python3 >/dev/null || die "请先安装 python3"
      ;;
  esac
  command -v jq >/dev/null || die '请先安装 jq'
  command -v tar >/dev/null || die '缺少 tar，请安装后重试'
  command -v xz >/dev/null || die '缺少 xz：Debian/Ubuntu 请安装 xz-utils，RHEL/Fedora 请安装 xz'
}

install_server() (
  set -Eeuo pipefail
  local version="${1:-${SS_VERSION:-}}" port="${SS_PORT:-$DEFAULT_PORT}" method="${SS_METHOD:-$DEFAULT_METHOD}"
  work='' changed=0 committed=0 was_active=0 was_enabled=0
  local node_name target archive url found
  change_paths=()
  log "SS2022 安装脚本版本：v${SCRIPT_VERSION}"
  version=${version#v}
  if [[ -n $version ]]; then valid_release "$version" || die 'SS_VERSION 格式应为 1.25.0'; fi
  local plan
  if [[ -n ${1:-} ]]; then history_flow version; else history_flow; fi
  case $plan in
    done) return 0 ;;
    refresh) dispatch update-manager; return ;;
    preserve) [[ -s $CONF_FILE ]] || die '没有可保留的 SS2022 配置。'; validate_config "$CONF_FILE" ;;
  esac
  install_tools
  if [[ -z $version ]]; then version=$(latest_release) || die '无法获取官方最新稳定版，已停止。'; fi
  log "即将安装 shadowsocks-rust：v${version}"
  if [[ $plan == fresh ]]; then
    [[ "$port" =~ ^[0-9]{1,5}$ ]] || die 'SS_PORT 必须是 1-65535 的端口'
    port="$((10#$port))"
    [[ "$port" -ge 1 && "$port" -le 65535 ]] || die 'SS_PORT 必须是 1-65535 的端口'
    [[ "$method" == "$DEFAULT_METHOD" ]] || die "目前只允许使用 $DEFAULT_METHOD"
    log '监听 IPv4：0.0.0.0'
    choose_node_name
  fi
  target="$(detect_arch)"
  work="$(mktemp -d)"
  trap 'finish_changes "$?"' EXIT
  trap 'exit 130' INT
  trap 'exit 143' TERM
  archive="shadowsocks-v${version}.${target}.tar.xz"
  release_api "/tags/v$version" > "$work/release.json" || die '无法查询该版本。'
  url="https://github.com/shadowsocks/shadowsocks-rust/releases/download/v${version}/${archive}"
  log "下载 shadowsocks-rust v${version}（${target}）"
  download_release_asset "$work/release.json" "v$version" "$url" "$work/$archive"
  mkdir "${work}/unpack"
  tar -xJf "${work}/${archive}" -C "${work}/unpack"
  found="$(find "${work}/unpack" -type f -name ssserver -perm -u+x -print -quit)"
  [[ -n "$found" ]] || die '压缩包中找不到 ssserver'
  "$found" --version >/dev/null || die '下载的 ssserver 无法在当前系统运行'
  if [[ $plan == fresh ]]; then
    write_config "${work}/input.json"
    validate_config "${work}/input.json"
    printf '%s\n' "$node_name" > "${work}/node-name"
  fi
  cat > "${work}/service" <<EOF
[Unit]
Description=Shadowsocks Rust SS2022 Server
After=network-online.target
Wants=network-online.target

[Service]
ExecStart=${BIN} -c ${CONF_FILE}
Restart=on-failure
RestartSec=3
User=root
NoNewPrivileges=true
PrivateTmp=true
ProtectSystem=strict
ProtectHome=true
ReadWritePaths=${CONF_DIR}
LimitNOFILE=1048576

[Install]
WantedBy=multi-user.target
EOF
  local -a replace=("$BIN" "$SERVICE_FILE" "$MANAGER")
  if [[ $plan == fresh ]]; then replace+=("$CONF_FILE" "$CONF_DIR/node-name"); fi
  backup_changes "${replace[@]}"
  changed=1
  systemctl stop "${APP}.service" 2>/dev/null || true
  mkdir -p "$CONF_DIR"
  chmod 0700 "$CONF_DIR"
  if [[ $plan == fresh ]]; then
    atomic_install "${work}/input.json" "$CONF_FILE" 0600
    atomic_install "${work}/node-name" "${CONF_DIR}/node-name" 0600
  fi
  atomic_install "$found" "$BIN" 0755
  atomic_install "${work}/service" "$SERVICE_FILE" 0644
  systemctl daemon-reload
  restart_and_check
  systemctl enable "${APP}.service"
  install_manager_command
  committed=1
  log "安装完成：脚本 v${SCRIPT_VERSION} / shadowsocks-rust v${version}"
  if [[ $plan == preserve ]]; then log '保留原配置、密码和访问规则。'
  else log '默认未启用大陆来源 IP 屏蔽。'; fi
  log '防火墙和云安全组需要放行实际 SS 端口的 TCP / UDP'
  log '以后直接输入 ss2022 打开管理菜单'
  # 节点导出失败不应撤销已经正常运行的服务。
  (show_node) || log '服务已启动，但节点导出失败；可设置 SS_HOST 后执行 ss2022 show'
)

dispatch() {
  local command_name="${1:-}"
  case "$command_name" in
    "")
      if [[ "$(basename "$0")" == "ss2022" ]]; then
        menu
      else
        install_server
      fi
      ;;
    menu) menu ;;
    show|qr|info) show_node "$command_name" ;;
    start|stop) systemctl "$command_name" "${APP}.service" ;;
    status) systemctl status "${APP}.service" --no-pager ;;
    restart) systemctl restart "${APP}.service" && log '服务已重启' ;;
    logs) journalctl -u "${APP}.service" -n 80 --no-pager ;;
    config) inspect_config ;;
    versions|check|upgrade) manage_versions "$command_name" ;;
    install) install_server ;;
    update-manager)
      if ! command -v qrencode >/dev/null || ! command -v jq >/dev/null; then install_tools; fi
      install_manager_command ;;
    unblock-cn)
      unblock_cn
      install_manager_command
      ;;
    block-cn|update-cn)
      install_tools
      update_cn_acl
      install_manager_command
      ;;
    uninstall) uninstall_server ;;
    version|-v|--version) printf '%s %s\n' "$APP" "$SCRIPT_VERSION" ;;
    help|-h|--help) usage ;;
    *) usage; return 1 ;;
  esac
}


validate_config() {
  python3 - "$1" <<'SS2022_VALIDATE_PY'
import base64
import json
import sys
try:
    config = json.load(open(sys.argv[1]))
    servers = config.get('servers') or [config]
    for server in servers:
        if server['method'] != '2022-blake3-aes-256-gcm':
            raise ValueError('仅支持 2022-blake3-aes-256-gcm')
        if len(base64.b64decode(server['password'], validate=True)) != 32:
            raise ValueError('SS2022 密钥必须是 32 字节的 Base64 编码')
        port = server['server_port']
        if type(port) is not int or not 1 <= port <= 65535:
            raise ValueError('端口必须是 1-65535 的整数')
        if not isinstance(server['server'], str) or not server['server'].strip():
            raise ValueError('监听地址为空')
except (ValueError, TypeError, KeyError, AttributeError):
    sys.exit('配置无效：请检查 JSON、监听地址、端口、加密方式和 32 字节 Base64 密钥')
SS2022_VALIDATE_PY
}

atomic_install() (
  source="$1" destination="$2" mode="$3" staged=''
  staged="$(mktemp "${destination}.XXXXXX")"
  trap 'rm -f "$staged"' EXIT
  install -m "$mode" "$source" "$staged"
  mv -f "$staged" "$destination"
)

backup_changes() {
  local i
  change_paths=("$@")
  mkdir "${work}/backup"
  for ((i=0; i<${#change_paths[@]}; i++)); do
    if [[ -e "${change_paths[i]}" ]]; then
      cp -a "${change_paths[i]}" "${work}/backup/${i}"
    fi
  done
  # 全新安装时，服务文件尚未写入，无需查询旧状态。
  if [[ -f "$SERVICE_FILE" ]]; then
    if systemctl is-active --quiet "${APP}.service" 2>/dev/null; then was_active=1; fi
    if systemctl is-enabled --quiet "${APP}.service" 2>/dev/null; then was_enabled=1; fi
  fi
}

finish_changes() {
  local result="$1" i restore_failed=0
  trap - ERR
  set +e
  if [[ "$changed" == 1 && "$committed" == 0 ]]; then
    log '操作失败，正在撤销本次未完成的更改'
    systemctl stop "${APP}.service" 2>/dev/null
    if [[ "$was_enabled" == 0 ]]; then systemctl disable "${APP}.service" 2>/dev/null; fi
    for ((i=0; i<${#change_paths[@]}; i++)); do
      rm -f -- "${change_paths[i]}" || restore_failed=1
      if [[ -e "${work}/backup/${i}" ]]; then
        cp -a "${work}/backup/${i}" "${change_paths[i]}" || restore_failed=1
      fi
    done
    systemctl daemon-reload || restore_failed=1
    if [[ "$was_active" == 1 ]]; then
      systemctl restart "${APP}.service" || restore_failed=1
    fi
    if [[ "$restore_failed" == 1 ]]; then
      log "恢复未完成，备份保留在：${work}/backup"
      return 1
    fi
    log '已撤销本次更改'
  fi
  rm -rf "$work"
  return "$result"
}

restart_and_check() {
  systemctl restart "${APP}.service"
  # 等待启动后再检查，避免将启动即崩溃误报为安装成功。
  sleep 2
  systemctl is-active --quiet "${APP}.service" || {
    systemctl status "${APP}.service" --no-pager || true
    die '服务启动失败，请执行 ss2022 logs 查看日志'
  }
}

main() {
  case "${1:-}" in
    help|-h|--help) usage; return ;;
    version|-v|--version) printf '%s %s\n' "$APP" "$SCRIPT_VERSION"; return ;;
  esac
  [[ "$EUID" -eq 0 ]] || die '请使用 root 权限运行，例如 sudo bash ss2022.sh'
  command -v systemctl >/dev/null || die '此脚本需要 Linux / systemd'
  umask 077
  trap 'printf "[ss2022] ERROR: 操作失败，出错行：%s\n" "$LINENO" >&2' ERR
  dispatch "$@"
}

if [[ "${BASH_SOURCE[0]:-$0}" == "$0" ]]; then main "$@"; fi
