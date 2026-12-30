#!/bin/bash
# Mita menu bash v1
[ -n "$BASH_VERSION" ] || exec /bin/bash "$0" "$@"
# 从内存生成常驻命令，兼容 bash <(curl ...)。
mieru_main(){
set -euo pipefail
export PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin LC_ALL=C.UTF-8
umask 077
dir=/root/mieru
bin=/usr/local/bin/mieru-menu
ask(){ local a; read -rp "$1 [${2:-}] > " a || exit 1; ans=${a:-${2:-}}; }
yes(){ ask "$1 (y/n)" "${2:-n}"; [[ $ans == [yY] ]]; }
die(){ echo "$*" >&2; exit 1; }
has(){ command -v "$1" >/dev/null; }
meta(){
 if [[ -f $dir/menu.json ]]; then cat "$dir/menu.json"
 elif [[ -f $dir/node.txt ]]; then
 jq -Rs 'split("\n")|map(select(contains("："))|capture("^(?<key>[^：]+)：(?<value>.*)$"))|from_entries|
 {node:.["节点名称"],host:.["服务器"],keys:(if .["用户名"] and .["密码"] then {(.["用户名"]):.["密码"]} else {} end)}' "$dir/node.txt"
 else echo '{"keys":{}}'; fi
}
save(){ printf '%s\n' "$m" >"$tmp/meta"; mv -f "$tmp/meta" "$dir/menu.json"; }
public_ip(){
 local url ip
 for url in https://api64.ipify.org https://icanhazip.com; do
   ip=$(curl -q -"$1" --noproxy '*' -fsS --connect-timeout 3 --max-time 6 --max-filesize 128 "$url" 2>/dev/null) || continue
   if python3 -c 'import ipaddress,sys
try: a=ipaddress.ip_address(sys.argv[2])
except ValueError: sys.exit(1)
sys.exit(not (a.version==int(sys.argv[1]) and a.is_global and not a.is_multicast and "%" not in sys.argv[2]))' "$1" "$ip"; then
     echo "$ip"; return 0
   fi
 done
 return 1
}
address(){
 local current family ip default=1
 current=$(jq -r '.host // empty' <<<"$m")
 if [[ -n $current ]];then default=3;fi
 printf '%s\n' '---- 节点地址 ----
[1]  自动检测 IPv4
[2]  自动检测 IPv6
[3]  手填或保留'
 ask '请选择' "$default"
 case $ans in
 1|2)
   family=4; if [[ $ans == 2 ]];then family=6;fi
   if ip=$(public_ip "$family");then
     echo "检测到公网 IPv$family：$ip"
     current=$ip
   else
     echo "IPv$family 检测失败，请手填或保留原地址"
   fi;;
 3) ;;
 *) die 无效选项;;
 esac
 ask 公网IP或域名 "$current"
 [[ -n $ans ]] || die 地址不能为空
 m=$(jq --arg h "$ans" '.host=$h' <<<"$m")
}
label(){
 ask 节点名称 "$(jq -r '.node // "HK-01"' <<<"$m")"
 m=$(jq --arg n "$ans" '.node=$n' <<<"$m")
 address
}
dns_policy(){
 local policy
 printf '%s\n' '---- DNS 解析 ----
[0]  保留
[1]  按返回顺序
[2]  优先 IPv4
[3]  优先 IPv6
[4]  仅 IPv4
[5]  仅 IPv6'
 ask '请选择' 0
 case $ans in
 0) return 0;; 1) policy=USE_FIRST_IP;; 2) policy=PREFER_IPv4;; 3) policy=PREFER_IPv6;;
 4) policy=ONLY_IPv4;; 5) policy=ONLY_IPv6;; *) die 无效策略;;
 esac
 cfg=$(jq --arg p "$policy" '.dns.dualStack=$p' <<<"$cfg")
}
resolver(){
 local d=/etc/systemd/system/mita.service.d file old=no
 file=$d/80-mieru-menu.conf
 local res=/etc/mieru-menu-resolv.conf
 printf '%s\n' '---- Mita DNS 服务器 ----
[0]  不变
[1]  跟随系统
[2]  Cloudflare
[3]  Google
[4]  自定义'
 ask '请选择' 0
 case $ans in
 0) return 0;;
 1) [[ -f $file ]] || return 0;;
 2) ans=1.1.1.1,1.0.0.1;;
 3) ans=8.8.8.8,8.8.4.4;;
 4) ask 'DNS 地址（IPv4 或 IPv6，最多三个，英文逗号分隔）'; [[ $ans != 1 ]] || die DNS地址无效;;
 *) die 无效选项;;
 esac
 if [[ -f $file ]];then
   grep -qxF '# managed by mieru-menu' "$file" || die 已存在其他服务配置
   cp "$file" "$tmp/drop"; cp "$res" "$tmp/res";old=yes
 elif [[ -e $res ]];then die DNS文件路径已占用;fi
 if [[ $ans != 1 ]];then
   python3 - "$ans" >"$tmp/names" <<'PY'
import ipaddress, sys
items=sys.argv[1].split(",")
if len(items)>3 or "%" in sys.argv[1]: sys.exit("DNS 地址无效")
for item in items:
    try: print("nameserver",ipaddress.ip_address(item.strip()))
    except ValueError: sys.exit("DNS 地址无效")
PY
   cat "$tmp/names"
   printf '%s\n' '# managed by mieru-menu' '[Service]' "BindReadOnlyPaths=$res:/etc/resolv.conf" 'Environment=GODEBUG=netdns=go' >"$tmp/drop.new"
 else echo 恢复系统DNS;fi
 running || die 请先启动代理
 yes '将重启 mita 服务并断开现有连接，确认？' n || return 0
 if [[ -f $tmp/drop.new ]];then
   mkdir -p -m755 "$d"
   install -m644 "$tmp/names" "$res"
   install -m644 "$tmp/drop.new" "$file"
 else rm -f "$file" "$res";fi
 if systemctl daemon-reload && systemctl restart mita && (daemon) && (running || mita start) && running;then
   echo DNS服务器已更新
 else
   if [[ $old == yes ]];then install -m644 "$tmp/res" "$res";install -m644 "$tmp/drop" "$file"
   else rm -f "$file" "$res";fi
   systemctl daemon-reload;systemctl restart mita;daemon;if ! running;then mita start;fi;die DNS启动检查失败，已恢复原文件
 fi
}
credential(){
 read -rsp '密码（回车随机生成）> ' pw; echo
 if [[ -z $pw ]]; then pw=$(openssl rand -hex 16); fi
 m=$(jq --arg n "$name" '.keys[$n]=input' <<<"$m $(printf %s "$pw"|jq -Rs .)")
}
ports(){
 printf '%s\n' '---- 协议 ----
[1]  TCP
[2]  UDP
[3]  TCP+UDP'
 ask '请选择' 1
 case $ans in 1) protocols=(TCP);;2) protocols=(UDP);;3) protocols=(TCP UDP);;*) die 无效协议;;esac
 printf '%s\n' '---- 端口模式 ----
[1]  单个
[2]  多个
[3]  连续范围'
 ask '请选择' 1
 case $ans in
 1) ask 监听端口 16888; [[ $ans =~ ^[0-9]+$ ]] || die 格式错误;;
 2) ask 端口列表 16888,26888; [[ $ans =~ ^[0-9]+(,[0-9]+)+$ ]] || die 请使用英文逗号;;
 3) ask 起始端口 20000; local first=$ans; ask 结束端口 20009; ans=$first-$ans;;
 *) die 无效模式;; esac
 local spec=$ans t a z p flag lines
 nums=$(jq -cn --arg s "$spec" '$s|split(",")|map(
 if test("^[1-9][0-9]{3,4}(-[1-9][0-9]{3,4})?$") then split("-")|map(tonumber)
 else error("格式错误") end | if .[0]>=1025 and .[-1]<=65535 and .[0]<=.[-1]
 then range(.[0];.[-1]+1) else error("端口范围 1025-65535") end)|unique')
 if (( $(jq length <<<"$nums") > 100 )); then yes '将监听超过100个端口，继续？' || exit 0; fi
 bindings='[]'
 for t in "${protocols[@]}"; do
 flag=-ltnp; if [[ $t == UDP ]]; then flag=-lunp; fi
 lines=$(ss -H "$flag")
 if awk -v list="$nums" 'BEGIN{gsub(/[][]/,"",list);n=split(list,x,",");for(i=1;i<=n;i++) used[x[i]]=1}
 !/"mita"/{p=$4;sub(/^.*:/,"",p);if(p in used){print;bad=1}}END{exit !bad}' <<<"$lines"; then die "$t 端口被占用"; fi
 bindings=$(jq -c --arg t "$t" --slurpfile n <(echo "$nums") '.+[$n[0][]|{port:.,protocol:$t}]' <<<"$bindings")
 done
 fw=no
 if yes '用已启用的 UFW 放行新端口？旧规则保留'; then fw=yes; fi
}
daemon(){
 systemctl start mita
 for i in {1..20};do if mita status &>/dev/null;then return;fi;sleep .5;done
 die 守护进程未就绪
}
package(){
 local arch tag url
 arch=$(dpkg --print-architecture)
 [[ $arch == amd64 || $arch == arm64 ]] || die 架构不支持
 local endpoint=/latest
 if [[ -n ${1:-} ]];then
   valid_release "$1" || die 版本异常
   endpoint="/tags/v$1"
 fi
 release_api "$endpoint" >"$tmp/release" || die 无法查询官方版本
 tag=$(jq -er 'select(.draft != true) | .tag_name' "$tmp/release") || die 版本异常
 [[ $tag == v* ]] || die 版本异常
 valid_release "${tag#v}" || die 版本异常
 if [[ -n ${1:-} && $tag != "v$1" ]];then die 目标版本不匹配;fi
 local file=mita_${tag#v}_$arch.deb
 url="https://github.com/enfein/mieru/releases/download/$tag/$file"
 download_release_asset "$tmp/release" "$tag" "$url" "$tmp/mita.deb"
 (umask 022; dpkg -i "$tmp/mita.deb")
 daemon
}
running(){ [[ $(mita status) == *RUNNING* ]]; }
readcfg(){ mita describe config | sed -n '/^[[:space:]]*{/,$p' | jq -e 'select(type=="object")'; }
apply(){
 jq '{dns,portBindings,users:[.users[].name]}' <<<"$cfg"
 yes '确认应用配置？' y || exit 0
 local was=no
 if running;then was=yes;fi
 if [[ -s $tmp/old ]];then readcfg >"$tmp/check";cmp -s "$tmp/old" "$tmp/check" || die 配置已变化请重试;fi
 echo "$cfg" >"$tmp/new.json"
 mita replace config "$tmp/new.json"
 local ok=yes
 if [[ $mode == init ]];then mita start && running || ok=no
 elif [[ $was == yes ]];then
 if [[ $mode == net ]];then mita stop && mita start && running || ok=no
 else mita reload || ok=no;fi
 fi
 if [[ $ok == no ]];then
 if [[ -s $tmp/old ]];then
 echo 尝试恢复原配置
 cp "$tmp/old" "$tmp/old.json";mita replace config "$tmp/old.json"
 if [[ $was == yes ]];then if running;then mita stop;fi;mita start;fi
 else save;fi
 die 应用失败请查看日志
 fi
 save
 if [[ $mode == init ]];then systemctl "$auto" mita;fi
 echo '已保存。选择 1 查看密码。请检查云安全组。'
 if [[ $fw == yes ]];then
 if has ufw && LC_ALL=C ufw status | grep -q '^Status: active';then
 while read -r rule;do ufw allow "$rule";done < <(jq -r '.[]|"\(.port)/\(.protocol|ascii_downcase)"' <<<"$bindings")
 else echo UFW未启用，未修改规则;fi
 fi
}
show_qr(){
 local links link
 if ! links=$(python3 - 3<<<"$m" 4<<<"$cfg" <<'PY'
import json, os, ipaddress, sys
from urllib.parse import quote, urlencode
meta, config = (json.load(os.fdopen(fd)) for fd in (3, 4))
host = (meta.get("host") or "").strip()
if host.startswith("[") and host.endswith("]"):
    host = host[1:-1]
if ":" in host:
    try: host = "[" + str(ipaddress.IPv6Address(host)) + "]"
    except ValueError: sys.exit("IPv6 地址无效，请用菜单 16 更新")
elif not host or any(c in "/?#@[]%\\" or c.isspace() for c in host):
    sys.exit("请用菜单 16 设置有效的公网 IP 或域名")
else:
    host = host.encode("idna").decode()
ports = {}
for b in config.get("portBindings") or []:
    protocol = b.get("protocol")
    if protocol not in ("TCP", "UDP"): sys.exit("端口协议无效")
    first, _, last = str(b.get("portRange") or b.get("port")).partition("-")
    if not first.isdecimal() or not (last or first).isdecimal():
        sys.exit("端口格式无效")
    lo, hi = int(first), int(last or first)
    if not 1 <= lo <= hi <= 65535: sys.exit("端口范围无效")
    ports.setdefault(protocol, []).append((lo, hi))
if not ports: sys.exit("没有可用的监听端口")
params = []
for protocol, ranges in ports.items():
    merged = []
    for lo, hi in sorted(ranges):
        if merged and lo <= merged[-1][1] + 1:
            merged[-1][1] = max(merged[-1][1], hi)
        else:
            merged.append([lo, hi])
    for lo, hi in merged:
        params.extend([("port", str(lo) if lo == hi else f"{lo}-{hi}"), ("protocol", protocol)])
for account in config.get("users") or []:
    name = account["name"]
    password = (meta.get("keys") or {}).get(name)
    if not password:
        print("跳过未保存密码的用户：" + name, file=sys.stderr)
        continue
    query = urlencode([("profile", meta.get("node") or name)] + params)
    print("mierus://{}:{}@{}?{}".format(quote(name, safe=""), quote(password, safe=""), host, query))
PY
 );then return 0;fi
 [[ -n $links ]] || { echo '没有可导出的节点，请检查用户名及本机保存的密码。';return 0; }
 if ! has qrencode;then echo '请安装 qrencode，当前仅输出链接';fi
 while IFS= read -r link;do
   printf '\nMieru 导入链接（含密码，请勿公开）\n%s\n' "$link"
   if has qrencode;then
     printf '%s' "$link" | qrencode -t ANSIUTF8 -m 4 || echo '二维码生成失败，请复制链接'
   fi
 done <<<"$links"
}
action(){
 if [[ $1 == versions ]];then manage_versions versions;return;fi
 if [[ $1 == uninstall ]];then history_flow uninstall;return;fi
 tmp=$(mktemp -d "$dir/.work.XXXXXXXX")
 trap 'rm -rf -- "$tmp"' EXIT
 m=$(meta);fw=no
 case $1 in
 init)
 if has mita;then daemon;cfg=$(readcfg)
 jq -e '((.users|length)+(.portBindings|length))==0' <<<"$cfg" >/dev/null || die 已有配置，请使用修改菜单
 fi
 label;ask 用户名 tom;name=$ans;credential;ports
 auto=disable;if yes 开机自启？ y;then auto=enable;fi
 cfg=$(jq --arg n "$name" --slurpfile b <(echo "$bindings") '{portBindings:$b[0],users:[{name:$n,password:.keys[$n]}],loggingLevel:"INFO"}' <<<"$m")
 dns_policy
 if ! has mita;then
   if [[ -z ${2:-} ]];then yes 安装官方最新版？ y || exit 0;fi
   package "${2:-}"
 fi
 mode=init;apply;resolver
 if [[ -t 1 ]];then show_qr;else echo '运行 mieru qr 查看二维码';fi;;
 show)
 if [[ -f /etc/mieru-menu-resolv.conf ]];then cat /etc/mieru-menu-resolv.conf;fi
 jq '{node,host}' <<<"$m"
 cfg=
 if has mita && cfg=$(readcfg);then
   jq '{dns,portBindings,users:[.users[]?.name]}' <<<"$cfg"
 else cfg=;echo 无法读取实时配置，跳过二维码;fi
 echo '密码取自本机记录，外部修改后可能过期。'
 jq '.keys' <<<"$m"
 if [[ -n $cfg ]];then show_qr;fi;;
 qr) cfg=$(readcfg);show_qr;;
 status) mita status;systemctl is-enabled mita || :;;
 label) label;save;;
 ports|password|add|remove)
 readcfg >"$tmp/old";cfg=$(cat "$tmp/old");mode=user
 jq '{dns,portBindings,users:[.users[].name]}' <<<"$cfg"
 if [[ $1 == ports ]];then
 ports;mode=net;cfg=$(jq --slurpfile b <(echo "$bindings") '.portBindings=$b[0]' <<<"$cfg")
 else
 if [[ $1 != add ]];then
 ask 现有用户名;old=$ans
 jq -e --arg n "$old" 'any(.users[];.name==$n)' <<<"$cfg" >/dev/null || die 用户不存在
 m=$(jq --arg n "$old" 'del(.keys[$n])' <<<"$m")
 fi
 if [[ $1 == remove ]];then
 cfg=$(jq --arg n "$old" 'del(.users[]|select(.name==$n))|if (.users|length)==0 then error("请保留一个用户") else . end' <<<"$cfg")
 else
 ask 用户名 "${old:-}";name=$ans;[[ -n $name ]] || die 用户名不能为空
 if [[ $name != "${old:-}" ]] && jq -e --arg n "$name" 'any(.users[];.name==$n)' <<<"$cfg" >/dev/null;then die 用户名重复;fi
 credential
 cfg=$(jq --arg n "$name" --arg o "${old:-}" --slurpfile info <(echo "$m") '{name:$n,password:$info[0].keys[$n]} as $u|if $o=="" then .users+=[$u] else (.users[]|select(.name==$o)) |= (del(.hashedPassword)+$u) end' <<<"$cfg")
 fi
 fi
 apply;;
 start) daemon;if ! running;then mita start;fi;;
 stop) mita stop;;
 restart) daemon;if running;then mita stop;fi;mita start;;
 logs) journalctl -u mita -n 60 --no-pager;;

 autostart) printf '%s\n' '---- 开机自启 ----
[1]  启用自启
[2]  禁用自启'
 ask '请选择' 1;case $ans in 1) systemctl enable mita;;2) systemctl disable mita;;esac;;
 ip) address;save; echo 已保存节点地址;;
 dns) readcfg >"$tmp/old";cfg=$(cat "$tmp/old");mode=net
 dns_policy
 if [[ $cfg != "$(cat "$tmp/old")" ]];then apply;fi
 resolver;;
 *) echo 无效选项;;
 esac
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
    "https://api.github.com/repos/enfein/mieru/releases$1"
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
  has mita || return 0
  raw=$(dpkg-query -W -f='${Version}' mita 2>/dev/null) || return 0
  raw=${raw#*:}
  raw=${raw%%-*}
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
    printf '\n======== Mieru 版本管理 ========\n'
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

apply_release() (
  local plan tmp was=no
  history_flow version
  if [[ $plan == fresh ]];then
    main update-manager
    action init "$1"
    return
  fi
  [[ -s /etc/mita/server.conf.pb ]] || die '缺少 Mita 服务端配置，已停止。'
  install -d -m700 "$dir"
  tmp=$(mktemp -d "$dir/.work.XXXXXXXX")
  trap 'rm -rf -- "$tmp"' EXIT
  if has mita && running; then was=yes; fi
  package "$1"
  if [[ $was == yes ]] && ! running; then mita start; fi
  echo "Mita 已安装 v$1，保留原配置。"
)

# 四个安装入口使用同一交互流程，内嵌以便单文件运行。
history_flow() {
  local request=${1:-install} choice answer path i stamp
  local blocked=0 menu_busy=0 seen=0 package='' manager_path=''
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
    manager_path=$bin
    local alias_path=/usr/local/bin/mieru drop=/etc/systemd/system/mita.service.d/80-mieru-menu.conf
    local state installed
    mita_menu() {
      grep -Eq '^# Mita (menu bash|interactive manager) v1[[:space:]]*$' "$1" ||
        { grep -Iq 'mieru-menu' "$1" && grep -Iq 'mita describe config' "$1"; }
    }
    mita_meta() { grep -Eq '"(keys|node|host)"[[:space:]]*:' "$1"; }
    mita_node() { grep -q '节点名称：' "$1"; }
    mita_drop() { grep -Fxq '# managed by mieru-menu' "$1"; }
    cache_matches() { [[ $(dpkg-deb -f "$1" Package 2>/dev/null) == mita ]]; }
    check_dir "$dir"
    check_dir /etc/systemd/system/mita.service.d
    check_dir /etc/mita
    if regular "$bin" && [[ ! -s $bin && -L $alias_path && $(readlink "$alias_path") == "$bin" ]]; then
      remember 菜单 "$bin"
    else
      inspect 菜单 "$bin" mita_menu
    fi
    for p in "$bin".tmp.????????; do inspect 菜单 "$p" mita_menu optional; done
    if [[ -L $alias_path && $(readlink "$alias_path") == "$bin" ]]; then
      remember 菜单 "$alias_path"
    elif exists "$alias_path"; then keep_path "$alias_path" '独立命令，保留'; fi
    for p in "$bin.old" "$dir"/mieru-menu.old.*; do inspect 菜单 "$p" mita_menu optional; done
    inspect 配置 "$dir/menu.json" mita_meta
    inspect 配置 "$dir/node.txt" mita_node
    inspect 服务 "$drop" mita_drop
    if regular "$drop" && mita_drop "$drop"; then inspect DNS /etc/mieru-menu-resolv.conf
    elif exists /etc/mieru-menu-resolv.conf; then keep_path /etc/mieru-menu-resolv.conf '缺少管理标记'; fi
    state=$(dpkg-query -W -f='${db:Status-Status}' mita 2>/dev/null || :)
    if [[ -n $state && $state != not-installed ]]; then
      package=mita
      seen=1
      printf '  [软件包] mita (%s)，完整删除时由 dpkg 清除\n' "$state"
      dpkg-query -L mita 2>/dev/null | grep -E '/(mita|mita.service)$' | sed 's/^/  [软件包路径] /' || :
    fi
    installed=$(type -P mita || :)
    local -a candidates=(/usr/bin/mita /usr/local/bin/mita /etc/systemd/system/mita.service /usr/lib/systemd/system/mita.service)
    if [[ -n $installed && $installed != /usr/bin/mita && $installed != /usr/local/bin/mita ]]; then candidates+=("$installed"); fi
    for p in "${candidates[@]}"; do
      [[ -n $p ]] && exists "$p" || continue
      if [[ $package == mita ]]; then
        if dpkg-query -S "$p" 2>/dev/null | grep '^mita:' >/dev/null; then continue; fi
        if [[ $p == /usr/lib/* ]] && dpkg-query -S "${p#/usr}" 2>/dev/null | grep '^mita:' >/dev/null; then continue; fi
      fi
      keep_path "$p" '非软件包管理，避免覆盖' conflict
    done
    for p in /etc/systemd/system/mita.service.d/*.conf; do
      if exists "$p" && [[ $p != "$drop" ]]; then keep_path "$p" '自定义 Mita 设置' conflict; fi
    done
    inspect 配置 /etc/mita/server.conf.pb
    if [[ $package == mita ]]; then
      for p in /etc/mita/* /etc/mita/.[!.]* /etc/mita/..?*; do
        if exists "$p" && [[ $p != /etc/mita/server.conf.pb ]]; then
          keep_path "$p" '软件包目录存在其他内容，避免误删' conflict
        fi
      done
    fi
    for root in /tmp /var/tmp /root "$dir" /var/cache/apt/archives; do
      inspect_cache "$root"/mita_*.deb "$root"/mita.deb
    done
    inspect_cache "$dir"/.work.*/mita.deb
  }
  scan
  if [[ $request == version ]]; then
    (( !blocked )) || die '检测到未知路径或配置冲突，已停止版本切换。'
    if [[ -n $package || -e /etc/mita/server.conf.pb || -e $dir/menu.json || -e $dir/node.txt ]]; then plan=preserve; fi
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
  if [[ $choice != 2 ]]; then
    if [[ $package == mita ]]; then dpkg --purge mita; fi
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

install_menu(){
 local backup
 if [[ -L $bin || ( -e $bin && ! -f $bin ) ]];then
   die "$bin 是链接或特殊文件，未覆盖。请运行 ls -ld $bin 查看。"
 fi
 if [[ -f $bin && ! -s $bin && -L /usr/local/bin/mieru && $(readlink /usr/local/bin/mieru) == "$bin" ]];then
   echo '检测到旧版空菜单，将修复。'
 elif [[ -f $bin ]] && ! grep -Eq '^# Mita (menu bash|interactive manager) v1[[:space:]]*$' "$bin";then
   echo "发现未识别版本的常驻命令：$bin"
   if ! grep -IqE 'mieru-menu|/root/mieru|Mieru 管理' "$bin" || ! grep -Iqi 'mita' "$bin";then
     echo "无法确认 $bin 的来源。确认是旧菜单后可选择保留副本并升级。"
   fi
   ask '确认该文件是旧菜单，保留副本并升级？输入 UPDATE 确认'
   [[ $ans == UPDATE ]] || die 已取消，旧文件未修改
   backup=$(mktemp "$dir/mieru-menu.old.XXXXXXXX")
   cp -- "$bin" "$backup"
   echo "旧菜单已保留在 $backup"
 fi
 local staged
 staged=$(mktemp "$bin.tmp.XXXXXXXX")
 if ! {
   printf '#!/bin/bash\n# Mita menu bash v1\n'
   declare -f mieru_main
   printf '\nmieru_main "$@"\n'
 } >"$staged" || ! bash -n "$staged" || ! chmod 700 "$staged" || ! mv -fT "$staged" "$bin";then
   rm -f "$staged"
   die 菜单安装失败
 fi
}
main(){
 (( EUID == 0 )) || die 请使用root运行
 case ${1:-} in versions|check|upgrade) manage_versions "$1";return;; esac
 local plan=normal
 if [[ ${1:-} == uninstall ]];then history_flow uninstall;return;fi
 if [[ ${1:-} == install || ( $# == 0 && ! $0 -ef $bin ) ]];then
   history_flow
   if [[ $plan == done ]];then return 0;fi
   if [[ $plan == preserve && ! -s /etc/mita/server.conf.pb ]] && ! has mita;then die 没有可保留的Mita配置;fi
 fi
 [[ ! -L $dir ]] || die 菜单目录不能是符号链接
 install -d -m700 "$dir"
 for tool in jq curl openssl python3 ss;do
 if ! has "$tool";then (umask 022; apt-get update;apt-get install -y jq curl openssl iproute2 python3 ca-certificates qrencode);break;fi
 done
 local first=no k rc
 if ! has qrencode && [[ ! $0 -ef $bin ]];then
   (umask 022; apt-get update && apt-get install -y qrencode) || echo '请安装 qrencode，当前仅输出链接'
 fi
 if [[ ! $0 -ef $bin || $plan != normal ]];then
 install_menu
 if ! has mieru && [[ ! -e /usr/local/bin/mieru && ! -L /usr/local/bin/mieru ]];then ln -s "$bin" /usr/local/bin/mieru;fi
 if [[ /usr/local/bin/mieru -ef $bin ]];then echo '管理命令：mieru'
 else echo 'mieru 已被占用，请使用 mieru-menu';fi
 if [[ ${1:-} == update-manager || $plan == refresh ]];then return 0;fi
 if [[ $plan == preserve ]];then
   (tmp=$(mktemp -d "$dir/.work.XXXXXXXX");trap 'rm -rf -- "$tmp"' EXIT
    local was=no
    if has mita && running;then was=yes;fi
    package
    if [[ $was == yes ]] && ! running;then mita start;fi)
   echo '服务端已重装，原配置和用户已保留。'
   return 0
 fi
 if has mita;then echo 检测到已有服务，保留配置;else first=yes;fi
 fi
 case ${1:-} in
   ip|dns|show|qr|status|start|stop|restart|logs) action "$1";return;;
   info) action show;return;;
   update-manager) return 0;;
   ''|menu|install) ;;
   *) die "未知命令：$1";;
 esac
 while :;do
 if [[ $first == yes ]];then k=init;first=no
 else
 printf '\n%s\n' '======== Mieru 管理菜单 ========
[ 1]  查看节点和二维码
[ 2]  显示二维码
[ 3]  查看服务状态
[ 4]  启动服务
[ 5]  停止服务
[ 6]  重启服务
[ 7]  查看日志
[ 8]  版本管理
[ 9]  修改名称和地址
[10]  设置端口和协议
[11]  修改账号密码
[12]  添加用户
[13]  删除用户
[14]  安装或初始化
[15]  设置开机自启
[16]  检测公网 IP
[17]  设置 DNS
[18]  卸载
[ 0]  退出'
 read -rp '请选择 > ' k || break
 case $k in
  1) k=show;; 2) k=qr;; 3) k=status;; 4) k=start;; 5) k=stop;; 6) k=restart;; 7) k=logs;;
  8) k=versions;; 9) k=label;; 10) k=ports;; 11) k=password;; 12) k=add;; 13) k=remove;;
  14) k=init;; 15) k=autostart;; 16) k=ip;; 17) k=dns;; 18) k=uninstall;;
  0) break;; *) echo 无效选项;continue;;
 esac
 fi
 set +e
 (set -e;action "$k")
 rc=$?
 set -e
 if ((rc));then echo 操作未完成;fi
 [[ -f $bin ]] || break
 done
}
main "$@"
}
mieru_main "$@"
