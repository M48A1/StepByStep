#!/usr/bin/env bash
# Snell 服务端安装与管理 | https://github.com/M48A1/StepByStep
# Bash 会先读完整个函数，支持 bash <(curl ...) 和从本地文件安装。
snell_main() {
  set -euo pipefail
  umask 077
  export PATH=/usr/sbin:/usr/bin:/sbin:/bin:/usr/local/bin
  readonly service=snell-server.service
  readonly unit=/etc/systemd/system/$service
  readonly bin=/usr/local/bin/snell-server
  readonly manager=/usr/local/bin/snell
  readonly dir=/etc/snell
  readonly conf=$dir/snell-server.conf
  readonly marker='# Managed by M48A1/StepByStep snell.sh'
  readonly meta=$dir/installer-version
  readonly legacy_client=$dir/client-options.conf
  readonly name_file=$dir/node-name
  files=("$bin" "$unit" "$conf" "$manager" "$name_file")
  legacy=0
  work='' changing=0 was_active=0 was_enabled=0 fresh=0

  die() { printf 'Snell：%s\n' "$*" >&2; exit 1; }

  usage() {
    cat <<'HELP'
安装：以 root 运行 bash snell.sh。发现旧文件时可选择保留，或删除后全新安装。
节点名称：安装时输入，回车默认 SIN。也可通过 SNELL_NAME 指定。
snell                 打开管理菜单
snell menu            打开管理菜单
snell start|stop|restart|status|logs
snell show            查看节点、Surge 配置和二维码（包含密钥）
snell qr              显示节点链接和二维码
bash snell.sh update-manager  仅更新管理命令
snell update          重装或切换脚本支持的版本，保留配置
snell uninstall       确认后删除本脚本安装的服务、配置和命令
HELP
  }

  # 旧版把版本号单独保存在 installer-version，服务文件没有新版标记。
  # 同时核对管理命令、服务和配置，不能只凭一个同名文件接管安装。
  legacy_install() {
    local path header
    [[ -d $dir && ! -L $dir && -x $bin ]] || return 1
    for path in "$manager" "$unit" "$bin" "$conf" "$meta" "$legacy_client"; do
      [[ -f $path && -s $path && ! -L $path ]] || return 1
    done
    header=$(sed -n '2p;2q' "$manager")
    [[ $header == '# snell-manager-managed' || $header == "$marker" ]] &&
      grep -Fxq "LoadCredential=snell.conf:$conf" "$unit" &&
      grep -Fxq "ExecStart=$bin -c %d/snell.conf" "$unit" &&
      grep -Fxq '[snell-server]' "$conf" &&
      [[ -n $(value host "$legacy_client") ]] &&
      [[ $(<"$meta") =~ ^[56]\.[0-9]+\.[0-9]+$ ]]
  }

  managed() {
    (( legacy )) || { [[ -f $unit && ! -L $unit ]] && grep -Fxq "$marker" "$unit"; }
  }

  known_manager() {
    # 兼容新版、旧版管理器及仓库最初的 591 字节启动脚本。
    [[ -f $manager && ! -L $manager ]] || return 1
    case $(sed -n '2p;2q' "$manager") in
      "$marker") return 0 ;;
      '# snell-manager-managed') [[ $legacy == 1 || ${1:-} == cleanup ]]; return ;;
    esac
    [[ $(sha256sum "$manager" | cut -d' ' -f1) == 9d9046109a86a833a481e659c1858e3dd838795e6577950439f3836a091a19dc ]]
  }

  # 没有服务文件能确认用途时，只允许删除已核对过的官方可执行文件。
  known_server_binary() {
    case $(sha256sum "$bin" | cut -d' ' -f1) in
      5b2e221f2c6e29b1db8e47053e1221be29d5627da807cb932b089f514a3609f0|\
      c9e1cc1f1a86e7d2958f2bc41ff9dc668edf479455a651ea05c6db2c18cd2e4e|\
      d981b8ab95a38d57ca5544bf8b5d67da57955209b5edb2d8842a0ed5e21a1701|\
      27d8bead8dd7a33f2207b58c7bb6b4c274f67f537b621dcbee7112ffd22e23e6|\
      316c924cb2f7bea75278303265cf004c66379244e101c64ab672a1c987bf8041|\
      0c0ead54d5a94efddf04a159576e38b90b1723a2b8195a9b87ca270dc7491e55) return 0 ;;
      *) return 1 ;;
    esac
  }

  # 仅检查安装位置，不递归搜索或清空包含 snell 字样的目录。
  prompt_cleanup() {
    local path answer state
    local tfo=/etc/sysctl.d/99-snell-tfo.conf
    local -a found=()
    [[ ! -L $dir && ( ! -e $dir || -d $dir ) ]] || die "配置目录异常，已保留 $dir"
    for path in "$manager" "$unit" "$bin" "$conf" "$meta" "$legacy_client" "$name_file" \
                "$dir/config.conf" "$dir/ver.txt" "$tfo"; do
      [[ -e $path || -L $path ]] || continue
      [[ -f $path && ! -L $path ]] || die "路径不是普通文件，已保留 $path"
      case $path in
        "$manager") known_manager cleanup || die "无法确认 $manager 属于 Snell，已取消清理。" ;;
        "$unit")
          grep -Fxq "$marker" "$unit" ||
            grep -Fxq "ExecStart=$bin -c %d/snell.conf" "$unit" ||
            grep -Fxq "ExecStart=$bin -c $dir/config.conf" "$unit" ||
            die "无法确认服务来源，已保留 $unit" ;;
        "$bin")
          [[ -f $unit ]] || known_server_binary || die "未识别到 Snell 服务端程序，已保留 $bin" ;;
        "$meta"|"$dir/ver.txt")
          grep -Eq '^v?[0-9]+\.[0-9]+\.[0-9]+[a-zA-Z0-9.-]*$' "$path" || die "未识别到版本信息，已保留 $path" ;;
        "$legacy_client")
          [[ -n $(value host "$path") ]] || die "未识别到客户端配置，已保留 $path" ;;
        "$conf"|"$dir/config.conf")
          grep -Fxq '[snell-server]' "$path" || die "未识别到 Snell 配置，已保留 $path" ;;
        "$tfo")
          grep -Fxq '# Created by snell.sh' "$path" || die "无法确认系统设置来源，已保留 $path" ;;
      esac
      found+=("$path")
    done
    if [[ -d $dir ]]; then
      for path in "$dir"/* "$dir"/.[!.]* "$dir"/..?*; do
        [[ -e $path || -L $path ]] || continue
        case $path in
          "$conf"|"$meta"|"$legacy_client"|"$name_file"|"$dir/config.conf"|"$dir/ver.txt") ;;
          *) die "发现其他配置文件 $path，已取消清理，请先检查。" ;;
        esac
      done
      found+=("$dir")
    fi
    (( ${#found[@]} )) || return 0
    printf '\n检测到以下 Snell 文件或目录：\n' >&2
    printf '  %s\n' "${found[@]}" >&2
    echo '删除会停止现有服务并清除上列文件（含配置和密钥），无法撤销。' >&2
    read -rp '是否删除并全新安装 Snell？[y/N] ' answer || { action=quit; return; }
    case $answer in
      y|Y|yes|YES) ;;
      *)
        echo '已保留现有文件。'
        if managed; then action=menu; else action=quit; fi
        return ;;
    esac

    [[ ! -e ${unit}.d && ! -L ${unit}.d ]] || die "检测到自定义服务配置 ${unit}.d，已取消清理。"
    if [[ -f $unit ]]; then
      systemctl disable --now "$service"
    else
      state=$(systemctl show -p LoadState --value "$service")
      [[ $state == not-found ]] || die '发现由其他位置管理的 Snell 服务，已取消清理。'
    fi
    for path in "${found[@]}"; do
      if [[ $path == "$dir" ]]; then rmdir -- "$dir"; else rm -f -- "$path"; fi
    done
    systemctl daemon-reload
    legacy=0
    action=install
    echo '旧文件已删除，开始全新安装。'
  }

  check_paths() {
    local path
    for path in "$dir" "${files[@]}"; do
      [[ ! -L $path ]] || die "拒绝操作符号链接 $path"
    done
    if [[ -e $manager ]]; then
      known_manager ||
        die "$manager 已存在，未识别到完整的本仓库安装。请检查现有服务和配置，未覆盖任何文件。"
    fi
    if managed; then
      [[ -f $conf && -f $bin ]] || die '现有安装不完整，请先检查配置和程序。'
    else
      for path in "$bin" "$unit" "$dir" /etc/systemd/system/"$service".d; do
        [[ ! -e $path && ! -L $path ]] || die "发现已有安装或文件 ${path}，不会覆盖。"
      done
      [[ $(systemctl show -p LoadState --value "$service") == not-found ]] ||
        die '已存在其他 Snell 服务，不会覆盖。'
      fresh=1
    fi
  }

  dependencies() {
    local tool
    for tool in curl unzip openssl ss sha256sum qrencode; do
      command -v "$tool" >/dev/null && continue
      if command -v apt-get >/dev/null; then
        apt-get update
        apt-get install -y ca-certificates curl unzip openssl iproute2 coreutils qrencode
      elif command -v dnf >/dev/null; then
        dnf install -y ca-certificates curl unzip openssl iproute coreutils qrencode
      else
        die "请先安装 $tool 和 CA 证书。"
      fi
      break
    done
  }

  # SHA-256 由维护者从 dl.nssurge.com 的原始 zip 计算。新版本须逐架构重新核对。
  download() {
    local version=$1 arch hash
    case $(uname -m) in
      x86_64) arch=amd64 ;;
      aarch64|arm64) arch=aarch64 ;;
      i386|i686) arch=i386 ;;
      *) die "暂不支持架构 $(uname -m)" ;;
    esac
    case "$version-$arch" in
      5.0.1-amd64)   hash=9bea1c2b9e35b73b31634856c04d18c393072b9e5dcde6a32781d8b8f908c539 ;;
      5.0.1-aarch64) hash=2f178bf5ac468ce1a130454efa40a0603fbbe4e47ecc4880a989f4abc7f824cf ;;
      5.0.1-i386)    hash=6a3e30928315427d6f747f26408d0f74eb88f460344d0e1fcb3f7c32c708a09d ;;
      6.0.0-amd64)   hash=8a9c4463ca87cfa5eaa37c6af0d37ab93ea275aa12391985bb2a375ca3abd7f2 ;;
      6.0.0-aarch64) hash=a0b2915cbc77dc3baf8fa069e741c20808d8a10c3a8a93e709a0a580645c3bd7 ;;
      6.0.0-i386)    hash=67060ef79ac4ef0bb64c520302396620b3a06f8f6d5ceb450be283e4fa749335 ;;
      *) die '该版本没有可用的校验值。' ;;
    esac
    echo "正在下载 Snell $version ($arch)…"
    curl -q -fsS --proto '=https' --tlsv1.2 --connect-timeout 15 --max-time 120 --retry 2 \
      "https://dl.nssurge.com/snell/snell-server-v${version}-linux-${arch}.zip" -o "$work/server.zip"
    printf '%s  %s\n' "$hash" "$work/server.zip" | sha256sum -c - ||
      die '安装包 SHA-256 不匹配，已停止安装。'
    unzip -p "$work/server.zip" snell-server > "$work/server"
    [[ -s $work/server ]] || die '安装包中找不到服务端。'
  }

  write_unit() {
    cat > "$work/unit" <<UNIT
$marker
# Snell $1
[Unit]
Description=Snell Server
After=network-online.target
Wants=network-online.target

[Service]
DynamicUser=yes
LoadCredential=snell.conf:$conf
ExecStart=$bin -c \${CREDENTIALS_DIRECTORY}/snell.conf
Restart=on-failure
RestartSec=3
LimitNOFILE=65535
NoNewPrivileges=yes
ProtectSystem=strict
ProtectHome=yes
PrivateTmp=yes
CapabilityBoundingSet=

[Install]
WantedBy=multi-user.target
UNIT
  }

  replace_file() {
    local tmp
    tmp=$(mktemp "$2.tmp.XXXXXX")
    if ! install -m "$3" "$1" "$tmp" || ! mv -f -- "$tmp" "$2"; then
      rm -f -- "$tmp"
      return 1
    fi
  }

  # 仅回滚这次操作涉及的文件，保留其他配置和安装前的服务状态。
  finish() {
    local rc=$? path failed=0
    trap - EXIT INT TERM
    if (( changing )); then
      echo '安装失败，正在恢复原有文件和服务状态。' >&2
      systemctl stop "$service" 2>/dev/null || true
      if (( ! was_enabled )); then systemctl disable "$service" 2>/dev/null || true; fi
      for path in "${files[@]}"; do
        if [[ -f $work/backup/${path##*/} ]]; then
          cp -p -- "$work/backup/${path##*/}" "$path" || failed=1
        else
          rm -f -- "$path" || failed=1
        fi
      done
      if (( fresh )); then rmdir "$dir" 2>/dev/null || true; fi
      systemctl daemon-reload || failed=1
      if (( was_enabled )); then systemctl enable "$service" || failed=1; fi
      if (( was_active )); then systemctl start "$service" || failed=1; fi
      if (( failed )); then die "恢复未完成，请检查备份 $work/backup"; fi
    fi
    rm -rf -- "$work"
    exit "$rc"
  }

  value() {
    awk -v key="$1" 'sub("^[[:space:]]*" key "[[:space:]]*=[[:space:]]*", "") {
      sub(/[[:space:]]+$/, ""); print; exit
    }' "${2:-$conf}"
  }

  installed_version() {
    if (( legacy )); then cat "$meta"; return; fi
    awk '/^# Snell / {print $3; exit}' "$unit"
  }

  start_service() {
    systemctl "$1" "$service"
    sleep 2
    systemctl is-active --quiet "$service" ||
      die "服务未能持续运行，请查看 journalctl -u $service -n 50"
    echo 'Snell 服务正在运行。'
  }

  valid_name() {
    [[ -n $1 && $1 != [[:space:]]* && $1 != *[[:space:]] &&
       $1 != *[[:cntrl:]]* && $1 != *[,=#\;]* && $1 != \[* ]]
  }

  # 第三个参数是默认选项序号，选项值只从给定列表中取。
  choose_option() {
    local dest=$1 title=$2 default=$3 answer i
    shift 3
    while true; do
      printf '%s  ' "$title" >&2
      for ((i=1; i<=$#; i++)); do printf '%s) %s  ' "$i" "${!i}" >&2; done
      read -rp "[$default]：" answer || die '输入已结束。'
      answer=${answer:-$default}
      if [[ $answer =~ ^[1-9]$ ]] && (( answer <= $# )); then
        printf -v "$dest" '%s' "${!answer}"
        return
      fi
      echo "请选择 1 到 $#。" >&2
    done
  }

  ask_server_options() {
    local input
    while true; do
      IFS= read -rsp '请输入 PSK（16–255 位字母、数字、_ 或 -，回车随机生成，不回显）：' psk || die '输入已结束。'
      echo >&2
      [[ -z $psk || $psk =~ ^[a-zA-Z0-9_-]{16,255}$ ]] && break
      echo '密钥格式无效，请重新输入。' >&2
    done
    if [[ $version == 5.* ]]; then
      choose_option obfs 'v5 混淆方式' 3 tls http off
      if [[ $obfs != off ]]; then
        while true; do
          read -rp '请输入混淆域名（不含协议和端口）：' obfs_host || die '输入已结束。'
          [[ $obfs_host =~ ^[a-zA-Z0-9]([a-zA-Z0-9-]*[a-zA-Z0-9])?(\.[a-zA-Z0-9]([a-zA-Z0-9-]*[a-zA-Z0-9])?)+$ ]] && break
          echo '域名无效，请重新输入。' >&2
        done
      fi
      choose_option ipv6 'v5 启用 IPv6 解析' 2 true false
    fi
    choose_option tfo '启用 TCP Fast Open（需内核支持）' 1 true false
    while true; do
      read -rp 'DNS 服务器（多个 IP 用英文逗号隔开，回车使用系统 DNS）：' input || die '输入已结束。'
      [[ -n $input ]] || break
      if ! command -v python3 >/dev/null; then
        echo '校验自定义 DNS 需要 python3，请先安装或回车使用系统 DNS。' >&2
      elif dns=$(python3 -c '
import ipaddress, sys
try:
    print(",".join(str(ipaddress.ip_address(s.strip())) for s in sys.argv[1].split(",")))
except ValueError:
    sys.exit(1)
' "$input"); then
        break
      else
        echo 'DNS 地址无效，请输入 IPv4 或 IPv6 地址。' >&2
      fi
    done
    if [[ $version == 6.* ]]; then
      choose_option preference 'v6 DNS 地址偏好' 1 default prefer-ipv4 prefer-ipv6 ipv4-only ipv6-only
      choose_option mode 'v6 传输模式（均加密）' 1 default unshaped
    fi
  }

  write_config() {
    printf '[snell-server]\nlisten = 0.0.0.0:%s\npsk = %s\ntfo = %s\n' "$port" "$psk" "$tfo"
    if [[ -n $dns ]]; then printf 'dns = %s\n' "$dns"; fi
    if [[ $version == 5.* ]]; then
      printf 'ipv6 = %s\nobfs = %s\n' "$ipv6" "$obfs"
      if [[ $obfs != off ]]; then printf 'obfs-host = %s\n' "$obfs_host"; fi
    else
      printf 'dns-ip-preference = %s\nmode = %s\n' "$preference" "$mode"
    fi
  }

  write_manager() {
    {
      printf '#!/usr/bin/env bash\n%s\n' "$marker"
      declare -f snell_main
      printf '\nsnell_main "$@"\n'
    } > "$1"
    bash -n "$1"
  }

  update_manager() (
    local staged
    if [[ -e $manager || -L $manager ]]; then known_manager || die '管理命令路径已被占用。'; fi
    dependencies
    staged=$(mktemp "$manager.XXXXXXXX")
    trap 'rm -f "$staged"' EXIT
    write_manager "$staged"
    chmod 755 "$staged"
    mv -fT "$staged" "$manager"
    echo '管理命令已更新：snell'
  )

  install_server() {
    local version=${SNELL_VERSION:-} port=${SNELL_PORT:-} path sockets default_version=5.0.1
    local name=${SNELL_NAME:-}
    local psk='' dns='' tfo=true ipv6=false obfs=off obfs_host='' preference=default mode=default
    check_paths
    if (( ! fresh )) && [[ $1 == install ]]; then
      echo 'Snell 已安装，运行 snell 管理服务或 snell update 切换版本。'
      return
    fi
    if (( ! fresh )); then default_version=$(installed_version); fi
    local systemd_version
    systemd_version=$(systemctl --version | awk 'NR==1 {print $2}')
    [[ $systemd_version =~ ^[0-9]+$ ]] && (( systemd_version >= 247 )) ||
      die '需要 systemd 247 或更新版本。'
    getconf GNU_LIBC_VERSION >/dev/null 2>&1 || die '需要使用 glibc 的 Linux 系统。'
    if (( fresh )); then
      if [[ -z $name && -t 0 ]]; then
        while true; do
          read -rp '请输入节点名称 [SIN]：' name || die '未读取到节点名称。'
          valid_name "${name:-SIN}" && break
          echo '名称不能以 [ 开头，不能含首尾空白、控制字符或 , = # ;。请重新输入。' >&2
        done
      fi
      name=${name:-SIN}
    fi
    [[ -z $name ]] || valid_name "$name" || die 'SNELL_NAME 格式无效。'
    if [[ -z $version ]]; then
      read -rp "选择版本 1) 5.0.1  2) 6.0.0（测试版） [$default_version]：" version || die '未读取到版本。'
      version=${version:-$default_version}
    fi
    case $version in
      1|5.0.1) version=5.0.1 ;;
      2|6.0.0) version=6.0.0 ;;
      *) die '请选择 1 或 2。' ;;
    esac
    if (( ! fresh )); then
      port=$(value listen)
      port=${port##*:}
    fi
    dependencies
    while true; do
      if [[ -z $port && $fresh == 1 ]]; then
        read -rp 'IPv4 监听端口（1024–65535，需自行放行）[2345]：' port || die '未读取到端口。'
        port=${port:-2345}
      fi
      if [[ $port =~ ^[0-9]{1,5}$ ]] && (( 10#$port >= 1024 && 10#$port <= 65535 )); then
        port=$((10#$port))
        if (( ! fresh )); then break; fi
        sockets=$(ss -H -lntu "sport = :$port")
        [[ -z $sockets ]] && break
        echo "端口 $port 已被占用。" >&2
      else
        echo '端口必须是 1024–65535 的整数。' >&2
      fi
      [[ -t 0 && $fresh == 1 ]] || die '请检查端口。'
      port=''
    done
    if (( fresh )) && [[ -t 0 ]]; then ask_server_options; fi

    work=$(mktemp -d)
    trap finish EXIT
    trap 'exit 130' INT
    trap 'exit 143' TERM
    download "$version"
    if (( legacy )); then
      # 原服务中有按网络模式生成的地址族限制，更新时保留原文件。
      printf '%s\n' "$version" > "$work/version"
    else
      write_unit "$version"
    fi
    write_manager "$work/manager"
    mkdir "$work/backup"
    for path in "${files[@]}"; do
      if [[ -f $path ]]; then cp -p -- "$path" "$work/backup/"; fi
    done
    if systemctl is-active --quiet "$service"; then was_active=1; fi
    if systemctl is-enabled --quiet "$service"; then was_enabled=1; fi
    changing=1
    if (( fresh )); then
      if [[ -z $psk ]]; then
        psk=$(openssl rand -hex 16)
        [[ $psk =~ ^[0-9a-f]{32}$ ]] || die '随机密钥生成失败。'
      fi
      mkdir -m 700 "$dir"
      printf '%s\n' "$name" > "$name_file"
      write_config > "$conf"
    fi
    mkdir -p -m 755 /usr/local/bin
    replace_file "$work/server" "$bin" 755
    if (( legacy )); then
      replace_file "$work/version" "$meta" 600
    else
      replace_file "$work/unit" "$unit" 644
    fi
    systemctl daemon-reload
    if (( fresh )); then systemctl enable "$service"; fi
    start_service restart
    sockets=$(ss -H -lnt "sport = :$port")
    [[ -n $sockets ]] || die "未检测到 TCP 端口 ${port}。"
    replace_file "$work/manager" "$manager" 755
    changing=0
    echo "Snell $version 已就绪，监听端口 ${port}。运行 snell info 查看节点，snell 打开菜单。"
    # 自动化安装的标准输出可能写入日志，仅在终端自动显示密钥。
    if [[ -t 1 ]]; then show_node; fi
  }

  node_host() {
    local host=${SNELL_HOST:-}
    if (( legacy )) && [[ -z $host ]]; then
      host=$(value host "$legacy_client")
      if [[ $host == YOUR_SERVER_IP ]]; then host=''; fi
    fi
    if [[ -n $host ]]; then
      if [[ $host =~ ^[a-zA-Z0-9._-]+$ ]]; then
        printf '%s\n' "$host"
      elif [[ $host == *:* && $host =~ ^\[?[0-9a-fA-F:]+\]?$ ]]; then
        host=${host#[}
        printf '[%s]\n' "${host%]}"
      else
        return 1
      fi
      return 0
    fi
    # 优先使用 SSH 连接的服务端地址。多公网地址或 NAT 环境不猜测映射。
    local client client_port server server_port
    read -r client client_port server server_port <<< "${SSH_CONNECTION:-}"
    {
      printf '%s\n' "$server"
      ip -o -4 addr show scope global 2>/dev/null | awk -F '[ /]+' '{print $4}' || true
    } | awk -F. '
      NF != 4 || /[^0-9.]/ {next}
      {for (i=1; i<=4; i++) if ($i == "" || $i > 255) next}
      $1 == 0 || $1 == 10 || $1 == 127 || $1 >= 224 {next}
      $1 == 100 && $2 >= 64 && $2 <= 127 {next}
      $1 == 169 && $2 == 254 {next}
      $1 == 172 && $2 >= 16 && $2 <= 31 {next}
      $1 == 192 && $2 == 168 {next}
      NR == 1 {ssh=$0}
      !seen[$0]++ {addr=$0; count++}
      END {if (ssh) print ssh; else if (count == 1) print addr; else print "YOUR_SERVER_IP"}
    '
  }

  # 按字节编码 URI 中的密钥和节点名称。
  uri_encode() {
    local LC_ALL=C text=$1 i char byte
    for ((i=0; i<${#text}; i++)); do
      char=${text:i:1}
      case $char in
        [a-zA-Z0-9._~-]) printf '%s' "$char" ;;
        *) printf -v byte '%d' "'$char"; printf '%%%02X' "$((byte & 255))" ;;
      esac
    done
  }

  show_node() {
    local listen version host key option setting obfs obfs_host extra=''
    local name=${SNELL_NAME:-} reuse=true tfo=true family=ipv4 mode query port
    listen=$(value listen)
    version=$(installed_version)
    key=$(value psk)
    [[ -n $key && -n $listen && -n $version ]] || die '节点配置不完整，请检查服务配置。'
    local uri
    host=$(node_host) || host=YOUR_SERVER_IP
    if [[ $host == YOUR_SERVER_IP && -t 0 ]]; then
      read -rp '未能确定公网地址，请输入 IP 或域名（回车跳过二维码）：' host || host=''
      if [[ -n $host ]]; then host=$(SNELL_HOST="$host" node_host) || host=YOUR_SERVER_IP
      else host=YOUR_SERVER_IP; fi
    fi
    port=${listen##*:}
    if [[ -z $name && -f $name_file && ! -L $name_file ]]; then name=$(<"$name_file"); fi
    name=${name:-SIN}
    valid_name "$name" || die '节点名称格式无效。'
    if [[ $host == *:* ]]; then family=ipv6; fi
    if (( legacy )); then
      for option in tfo reuse; do
        setting=$(value "$option" "$legacy_client")
        case $setting in
          true|false) printf -v "$option" '%s' "$setting"; extra+=", $option=$setting" ;;
        esac
      done
      case $(value network "$legacy_client") in
        ipv4) family=ipv4; extra+=', ip-version=v4-only' ;;
        ipv6) family=ipv6; extra+=', ip-version=v6-only' ;;
      esac
    else
      setting=$(value tfo)
      case $setting in true|false) tfo=$setting; extra+=", tfo=$tfo" ;; esac
    fi
    query="version=${version%%.*}"
    if [[ $version == 6.* ]]; then
      mode=$(value mode)
      case $mode in
        unshaped) extra+=', mode=unshaped' ;;
        ''|default) mode=default ;;
        *) die '无法生成节点，请检查 Snell v6 的 mode 设置。' ;;
      esac
      query+="&mode=$mode"
    else
      obfs=$(value obfs)
      if [[ $obfs == tls || $obfs == http ]]; then
        obfs_host=$(value obfs-host)
        query+="&obfs=$obfs&obfs-host=$(uri_encode "$obfs_host")"
        extra+=", obfs=$obfs, obfs-host=$obfs_host"
      fi
    fi
    query+="&reuse=$reuse&tfo=$tfo&ecn=true&udp-relay=true"
    uri="snell://$(uri_encode "$key")@$host:$port?$query#$(uri_encode "$name")"
    echo '节点导入链接（含密钥，请勿公开）'
    printf '%s\n' "$uri"
    if [[ ${1:-} != qr ]]; then
      echo 'Surge [Proxy] 配置（以下两种写法任选一种）'
      printf '%s = snell, %s, %s, psk=%s, version=%s%s\n' "$name" "$host" "$port" "$key" "${version%%.*}" "$extra"
      printf '%s = %s, ip-version=%s, block-quic=true\n' "$name" "$uri" "$family"
    fi
    if [[ $host == YOUR_SERVER_IP ]]; then
      echo '未生成二维码，请指定地址后重试：SNELL_HOST=你的域名 snell qr'
    elif command -v qrencode >/dev/null; then
      printf '%s' "$uri" | qrencode -t ANSIUTF8 -m 4 || echo '二维码生成失败，请复制链接。'
    else
      echo '请安装 qrencode 后重试。'
    fi
  }

  uninstall() {
    local answer
    check_paths
    read -rp '将停止 Snell 并删除程序、配置和密钥。输入 DELETE 确认：' answer || die '已取消。'
    [[ $answer == DELETE ]] || { echo '已取消。'; return; }
    systemctl disable --now "$service"
    rm -f -- "${files[@]}"
    rmdir "$dir" 2>/dev/null || echo "已保留 $dir 中的其他文件。"
    systemctl daemon-reload
    echo 'Snell 已卸载。'
  }

  local action=${1:-} choice
  [[ $# -le 1 ]] || die '请运行 snell help 查看用法。'
  case $action in
    help|-h|--help) usage; return ;;
    ''|install|menu|start|stop|restart|status|logs|info|show|qr|update-manager|update|uninstall) ;;
    *) usage >&2; exit 2 ;;
  esac
  if [[ -z $action && ${0##*/} == snell ]]; then action=menu; fi
  [[ $(uname -s) == Linux ]] || die '请在 Linux 服务器上运行。'
  if (( EUID != 0 )); then
    if [[ $0 == "$manager" ]] && command -v sudo >/dev/null; then exec sudo "$manager" "$@"; fi
    die '请使用 root 权限，例如 sudo bash snell.sh。'
  fi
  [[ -d /run/systemd/system ]] && command -v systemctl >/dev/null || die '需要正在运行的 systemd。'
  command -v flock >/dev/null || die '请安装 util-linux。'
  exec 9>/run/snell-installer.lock
  flock -n 9 || die '另一个 Snell 操作正在进行。'
  if legacy_install; then
    legacy=1
  fi
  # 只在交互运行安装入口时提问，日常管理命令和流水线不会触发清理。
  if [[ -t 0 && ( -z $action || $action == install ) ]]; then
    prompt_cleanup
    if [[ $action == quit ]]; then return 0; fi
  fi
  if (( legacy )); then files+=("$meta" "$legacy_client"); fi
  if [[ -z $action ]]; then
    if managed; then action=menu; else action=install; fi
  fi
  if [[ $action != install ]]; then managed || die '未找到由本脚本安装的 Snell 服务。'; fi
  run_action() {
    case $1 in
      install|update) install_server "$1" ;;
      update-manager) update_manager ;;
      start|restart) start_service "$1" ;;
      stop) systemctl stop "$service" ;;
      status) systemctl status --no-pager "$service" ;;
      logs)
        flock -u 9
        journalctl -u "$service" -n 100 "${2:--f}" ;;
      info|show|qr) show_node "$1" ;;
      uninstall) uninstall ;;
    esac
  }
  if [[ $action != menu ]]; then run_action "$action"; return; fi
  # 等待输入时释放安装锁，每次操作单独加锁。
  flock -u 9
  while true; do
    printf '\n%s\n' '======== Snell 管理菜单 ========
[ 1]  查看节点和二维码
[ 2]  显示二维码
[ 3]  查看服务状态
[ 4]  启动服务
[ 5]  停止服务
[ 6]  重启服务
[ 7]  查看日志
[ 8]  更新或切换版本
[ 9]  卸载
[ 0]  退出'
    read -rp '请选择 > ' choice || break
    case $choice in
      1) action=show ;; 2) action=qr ;; 3) action=status ;;
      4) action=start ;; 5) action=stop ;; 6) action=restart ;;
      7) action=logs ;; 8) action=update ;; 9) action=uninstall ;;
      0) break ;; *) echo '无效选项'; continue ;;
    esac
    set +e
    (
      set -e
      exec 9>/run/snell-installer.lock
      flock -n 9 || die '另一个 Snell 操作正在进行。'
      managed || die '未找到 Snell 服务。'
      run_action "$action" --no-pager
    )
    set -e
    [[ -f $unit ]] || break
  done
}

snell_main "$@"
