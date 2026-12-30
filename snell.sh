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
安装：以 root 运行 bash snell.sh。检测历史安装后可更新菜单、保留配置重装或确认清理。
节点名称：安装时输入，回车默认 SIN。也可通过 SNELL_NAME 指定。
snell                 打开管理菜单
snell menu            打开管理菜单
snell versions        服务端版本管理（check 查询，upgrade 升级稳定版）
snell start|stop|restart|status|logs
snell show            查看节点、Surge 配置和二维码（包含密钥）
snell qr              显示节点链接和二维码
bash snell.sh update-manager  仅更新管理命令
snell update          保留配置重装，可选正式版、测试版或输入版本号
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
      valid_release "$(<"$meta")"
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

# 管理服务端版本。只在进入此功能时联网，不在日常菜单后台轮询。
valid_release() {
  [[ $1 =~ ^([5-9]|[1-9][0-9]+)\.[0-9]+\.[0-9]+(-[a-zA-Z0-9]+([.-][a-zA-Z0-9]+)*)?$ ]]
}

# 正式版和测试版来自官方发布记录，安装时按目标架构单独核验。
load_releases() {
  local releases channel number
  releases=$(curl -qfsSL --proto '=https' --proto-redir '=https' --connect-timeout 5 --max-time 20 \
    'https://kb.nssurge.com/surge-knowledge-base/zh/release-notes/snell.md' |
    awk '
      function emit() {
        if (version != "") print (preview ? "beta" : "stable"), version
      }
      /^### v[0-9]+\.[0-9]+\.[0-9]+([-[:space:]]|$)/ {
        emit(); version=substr($2,2); sub(/\r$/, "", version); preview=(version ~ /-/)
      }
      /[Bb]eta|[Aa]lpha|测试阶段|测试版|预发布|候选版/ {preview=1}
      END {emit()}
    ') || return 0
  while read -r channel number; do
    valid_release "$number" || continue
    if [[ $channel == stable && -z $stable ]]; then stable=$number; fi
    if [[ $channel == beta && -z $beta ]]; then beta=$number; fi
  done <<< "$releases"
}

core_version() {
  local raw
  [[ -x $bin ]] || return 0
  raw=$(installed_version 2>/dev/null) || return 0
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
    printf '\n======== Snell 版本管理 ========\n'
    printf '当前版本    %s\n最新稳定版  %s\n最近测试版  %s\n更新状态    %s\n' \
      "${current:-未安装或未知}" "${stable:-查询失败}" "${beta:-未找到或查询失败}" "$status"
    echo '下载后优先核对官网 SHA-256，缺少摘要时使用内置值或提示确认。'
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
    if ! valid_release "$target"; then echo '没有可用版本或版本号无效，请选择 Snell 5 及以上版本。'; continue; fi
    if [[ -n $current ]] && newer_release "$current" "$target"; then echo '注意：即将降级，旧版本可能不兼容当前配置。'; fi
    if [[ $selection == 2 || $target == "$beta" || $target == *-* || ( -z $stable && $target == 6.0.0 ) ]]; then echo '注意：目标为测试版本，可能不稳定。'; fi
    printf '目标版本 %s。将保留已有节点配置，安装期间可能中断连接。\n' "$target"
    read -rp '确认安装？[y/N] > ' answer || return 0
    case $answer in y|Y|yes|YES) ;; *) echo '已取消。'; return 0 ;; esac
    apply_release "$target"
    return 0
  done
}

apply_release() {
  local plan
  history_flow version
  if [[ $plan == preserve ]]; then
    managed && [[ -s $conf ]] || die '缺少受管的 Snell 配置，已停止。'
    SNELL_VERSION=$1 install_server update
  else
    SNELL_VERSION=$1 install_server install
  fi
}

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
    manager_path=$manager
    service_name=$service
    unit_path=$unit
    snell_menu() { known_manager cleanup; }
    snell_staged() { grep -Fxq "$marker" "$1"; }
    snell_unit() {
      grep -Fxq "$marker" "$1" || grep -Fxq "ExecStart=$bin -c %d/snell.conf" "$1" ||
        grep -Fxq "ExecStart=$bin -c $dir/config.conf" "$1"
    }
    snell_binary() { known_server_binary || { regular "$unit" && snell_unit "$unit" && grep -aiq snell "$1"; }; }
    snell_config() { grep -Fxq '[snell-server]' "$1"; }
    snell_version() { grep -Eq '^v?([5-9]|[1-9][0-9]+)\.[0-9]+\.[0-9]+[-.a-zA-Z0-9]*$' "$1"; }
    snell_client() { [[ -n $(value host "$1") ]]; }
    snell_sysctl() { grep -Fxq '# Created by snell.sh' "$1"; }
    cache_matches() {
      case ${1##*/} in
        snell_version_cache) snell_version "$1" ;;
        snell_last_check) grep -Eq '^[0-9]{9,12}$' "$1" ;;
        *) unzip -Z1 "$1" 2>/dev/null | grep -Ex '(\./)?snell-server' >/dev/null ;;
      esac
    }
    check_dir "$dir"
    inspect 菜单 "$manager" snell_menu
    for p in "$manager".???????? "$manager".tmp.??????; do inspect 菜单 "$p" snell_staged optional; done
    for p in "$unit".tmp.??????; do inspect 临时服务 "$p" snell_unit optional; done
    inspect 服务 "$unit" snell_unit
    inspect 程序 "$bin" snell_binary
    inspect 配置 "$conf" snell_config
    inspect 配置 "$dir/config.conf" snell_config
    inspect 配置 "$legacy_client" snell_client
    inspect 节点 "$name_file"
    inspect 版本 "$meta" snell_version
    inspect 版本 "$dir/ver.txt" snell_version
    for p in /etc/sysctl.d/99-snell{,-tfo}.conf; do inspect 系统设置 "$p" snell_sysctl optional; done
    if exists "$unit.d"; then keep_path "$unit.d" '自定义服务设置' conflict; fi
    for root in /tmp /var/tmp /root /var/cache/snell; do
      inspect_cache "$root"/snell-server*.zip "$root"/snell*.zip.tmp "$root"/snell.zip
    done
    inspect_cache /tmp/tmp.??????????/server.zip /var/tmp/tmp.??????????/server.zip
    inspect_cache /tmp/snell_version_cache /tmp/snell_last_check
    p=/run/lock/snell-installer.lock
    if exists "$p"; then
      if regular "$p" && [[ -O $p && ! -s $p ]] && exec 8<"$p" && flock -n 8; then
        remember 旧锁文件 "$p"
      else
        keep_path "$p" '锁文件仍在使用或来源未知'
      fi
    fi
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
    if [[ -e $bin || -e $unit || -e $conf ]]; then plan=preserve; fi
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
      [[ -f $conf && ( -f $bin || ${plan:-} == preserve ) ]] || die '现有安装不完整，请先检查配置和程序。'
    else
      if [[ -e $dir ]]; then
        [[ -d $dir && -O $dir && ! -L $dir && $(stat -c %a "$dir") =~ ^[75][50][50]$ ]] ||
          die "配置目录权限异常，已保留 $dir"
      fi
      for path in "$bin" "$unit" "$conf" "$name_file" /etc/systemd/system/"$service".d; do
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

  # 只接受当前压缩包的 SHA-256。兼容纯摘要、sha256sum 和 BSD 格式。
  # 1 表示有效清单中没有目标文件，2 表示格式错误或条目冲突。
  parse_sha256() {
    LC_ALL=C awk -v file="$1" -v manifest="$2" '
      { sub(/\r$/, "") }
      /^[[:space:]]*(#|$)/ {next}
      {
        if (NF == 1 && !manifest) {
          name=file; digest=$1
        } else if (NF == 2) {
          name=$2; sub(/^\*/, "", name); digest=$1
        } else if (NF == 4 && $1 == "SHA256" && $2 ~ /^\(.+\)$/ && $3 == "=") {
          name=substr($2,2,length($2)-2); digest=$4
        } else { bad=1; next }
        sub(/^\.\//, "", name)
        if (length(digest)!=64 || digest ~ /[^a-fA-F0-9]/ || !length(name)) { bad=1; next }
        entries++
        if (name != file) { if (!manifest) bad=1; next }
        digest=tolower(digest)
        if (found && result != digest) bad=1
        result=digest; found=1
      }
      END {
        if (bad || !entries) exit 2
        if (!found) exit 1
        print result
      }
    ' "$3"
  }

  # 仅探测官方下载站，不把连接失败或异常响应当作“没有校验值”。
  official_sha256() {
    local url=$1 endpoint code digest rc manifest failed=0
    for endpoint in "$url.sha256" "${url%.zip}.sha256" "${url%/*}/SHA256SUMS"; do
      manifest=0
      if [[ $endpoint == */SHA256SUMS ]]; then manifest=1; fi
      if ! code=$(curl -q -sS --proto '=https' --tlsv1.2 --connect-timeout 4 --max-time 8 \
          --max-filesize 262144 -w '%{http_code}' -o "$work/checksums" "$endpoint"); then
        failed=1; continue
      fi
      case $code in
        404|410) continue ;;
        200) ;;
        *) failed=1; continue ;;
      esac
      if digest=$(parse_sha256 "${url##*/}" "$manifest" "$work/checksums"); then
        printf '%s\n' "$digest"
        return 0
      else
        rc=$?
        if [[ $rc != 1 ]]; then return 2; fi
      fi
    done
    if (( failed )); then return 3; fi
    return 1
  }

  verify_archive() {
    local url=$1 pinned=$2 expected actual answer rc
    if expected=$(official_sha256 "$url"); then
      [[ -z $pinned || $expected == "$pinned" ]] || die '官网摘要与内置值冲突，已停止安装。'
      echo '使用官方下载站的 SHA-256。'
    else
      rc=$?
      case $rc in
        1) ;;
        3) [[ -n $pinned ]] || die '无法可靠查询官方校验文件，请稍后重试。' ;;
        *) die '官方校验文件无效或摘要冲突，已停止安装。' ;;
      esac
      expected=$pinned
      if [[ -n $expected ]]; then echo '未取得官网摘要，使用内置 SHA-256 校验。'; fi
    fi
    actual=$(sha256sum < "$work/server.zip") || die '无法计算下载包 SHA-256。'
    actual=${actual%% *}
    [[ $actual =~ ^[0-9a-f]{64}$ ]] || die '本地 SHA-256 结果无效。'
    if [[ -n $expected ]]; then
      [[ $actual == "$expected" ]] || die '安装包 SHA-256 不匹配，已停止安装。'
      echo 'SHA-256 校验通过。'
      return 0
    fi
    printf '下载地址：%s\n本地 SHA-256：%s\n' "$url" "$actual" >&2
    echo '警告：未找到官方或内置校验值，无法核实安装包完整性。继续将运行未经校验的服务端。' >&2
    [[ -t 0 && -t 2 ]] || die '非交互环境禁止跳过校验。'
    read -rp '仅本次继续请输入 UNVERIFIED，回车取消 > ' answer || answer=''
    [[ $answer == UNVERIFIED ]] || die '已取消，未安装下载包。'
  }

  # 保留已核对的历史包摘要。未知版本不会沿用其他版本或架构的摘要。
  download() {
    local version=$1 arch hash= url code
    valid_release "$version" || die '无效的 Snell 版本号。'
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
    esac
    url="https://dl.nssurge.com/snell/snell-server-v${version}-linux-${arch}.zip"
    echo "正在下载 Snell $version ($arch)…"
    code=$(curl -q -fsS --proto '=https' --tlsv1.2 --connect-timeout 15 --max-time 120 --retry 2 \
      -w '%{http_code}' -o "$work/server.zip" "$url") || die '安装包下载失败，请检查版本、架构和网络。'
    [[ $code == 200 && -s $work/server.zip ]] || die '下载响应异常，已停止安装。'
    verify_archive "$url" "$hash"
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
    elif [[ $version == 6.* ]]; then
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
    local stable='' beta=''
    dependencies
    if [[ -z $version || $version == 1 || $version == 2 ]]; then
      load_releases
      if [[ -z $stable ]]; then
        stable=5.0.1
        echo '无法确认官网稳定版，正式版选项回退至内置校验的 5.0.1。'
      fi
      if (( fresh )); then default_version=$stable; else default_version=$(installed_version); fi
    fi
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
      printf '[ 1]  正式版 %s\n[ 2]  测试版 %s\n' "$stable" "${beta:-未查询到}"
      read -rp "请选择或输入版本号 [$default_version] > " version || die '未读取到版本。'
      version=${version:-$default_version}
    fi
    case $version in
      1) version=$stable ;;
      2) version=$beta; [[ -n $version ]] || die '未查询到测试版，请输入明确的版本号。' ;;
      *) version=${version#v} ;;
    esac
    valid_release "$version" || die '请输入 Snell 5 及以上版本号，例如 6.0.1。'
    if [[ $version != 5.* && $version != 6.* ]]; then
      echo '新大版本可能存在兼容性差异，请核对官方配置说明和客户端版本。'
    fi
    if (( ! fresh )); then
      port=$(value listen)
      port=${port##*:}
    fi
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
      mkdir -p -m 700 "$dir"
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
    elif [[ $version == 5.* ]]; then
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
    local plan
    history_flow uninstall
  }

  local action=${1:-} choice
  [[ $# -le 1 ]] || die '请运行 snell help 查看用法。'
  case $action in
    help|-h|--help) usage; return ;;
    ''|install|menu|start|stop|restart|status|logs|info|show|qr|versions|check|upgrade|update-manager|update|uninstall) ;;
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
  local plan
  if [[ -z $action || $action == install ]]; then
    history_flow
    case $plan in
      done) return 0 ;;
      refresh) update_manager; return ;;
      preserve) managed && [[ -s $conf ]] || die '没有可保留的受管 Snell 配置。'; action=update ;;
      fresh) legacy=0; action=install ;;
    esac
  fi
  if (( legacy )); then files+=("$meta" "$legacy_client"); fi
  case $action in
    install|uninstall|update-manager|menu|versions|check|upgrade) ;;
    *) managed || die '未找到由本脚本安装的 Snell 服务。' ;;
  esac
  run_action() {
    case $1 in
      versions|check|upgrade) manage_versions "$1" ;;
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
[ 8]  版本管理
[ 9]  卸载
[ 0]  退出'
    read -rp '请选择 > ' choice || break
    case $choice in
      1) action=show ;; 2) action=qr ;; 3) action=status ;;
      4) action=start ;; 5) action=stop ;; 6) action=restart ;;
      7) action=logs ;; 8) action=versions ;; 9) action=uninstall ;;
      0) break ;; *) echo '无效选项'; continue ;;
    esac
    set +e
    (
      set -e
      exec 9>/run/snell-installer.lock
      flock -n 9 || die '另一个 Snell 操作正在进行。'
      if [[ $action != uninstall && $action != versions ]]; then managed || die '未找到 Snell 服务。'; fi
      run_action "$action" --no-pager
    )
    set -e
    [[ -f $manager ]] || break
  done
}

snell_main "$@"
