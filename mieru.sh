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
 local arch tag url hash
 arch=$(dpkg --print-architecture)
 [[ $arch == amd64 || $arch == arm64 ]] || die 架构不支持
 curl -fsSL --retry 3 https://api.github.com/repos/enfein/mieru/releases/latest -o "$tmp/release"
 tag=$(jq -er '.tag_name' "$tmp/release")
 [[ $tag =~ ^v[0-9]+\.[0-9]+\.[0-9]+$ ]] || die 版本异常
 local file=mita_${tag#v}_$arch.deb
 hash=$(jq -er --arg f "$file" '.assets[]|select(.name==$f)|.digest|select(test("^sha256:[a-f0-9]{64}$"))' "$tmp/release") || die 无法获取官方校验值
 curl -fSL --retry 3 "https://github.com/enfein/mieru/releases/download/$tag/$file" -o "$tmp/mita.deb"
 echo "${hash#sha256:}  $tmp/mita.deb" | sha256sum -c -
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
 if ! has mita;then yes 安装官方最新版？ y || exit 0;package;fi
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
 update) yes 更新服务端可能断开连接，继续？ || exit 0;package;;
 autostart) printf '%s\n' '---- 开机自启 ----
[1]  启用自启
[2]  禁用自启'
 ask '请选择' 1;case $ans in 1) systemctl enable mita;;2) systemctl disable mita;;esac;;
 ip) address;save; echo 已保存节点地址;;
 dns) readcfg >"$tmp/old";cfg=$(cat "$tmp/old");mode=net
 dns_policy
 if [[ $cfg != "$(cat "$tmp/old")" ]];then apply;fi
 resolver;;
 uninstall) ask '卸载 Mita 和菜单，删除 menu.json、node.txt，保留防火墙规则。输入 DELETE 确认'
 [[ $ans == DELETE ]] || exit 0
 if has mita;then dpkg --purge mita;fi
 if [[ $(readlink /usr/local/bin/mieru || :) == "$bin" ]];then rm /usr/local/bin/mieru;fi
 if grep -qxF '# managed by mieru-menu' /etc/systemd/system/mita.service.d/80-mieru-menu.conf 2>/dev/null;then
 rm -f /etc/systemd/system/mita.service.d/80-mieru-menu.conf /etc/mieru-menu-resolv.conf
 systemctl daemon-reload
 fi
 rm -f "$dir/menu.json" "$dir/node.txt" "$bin";;
 *) echo 无效选项;;
 esac
}
startup_cleanup(){
 local p status reload=no drop=/etc/systemd/system/mita.service.d/80-mieru-menu.conf
 local -a menus=() data=()
 status=$(dpkg-query -W -f='${db:Status-Status}' mita 2>/dev/null || :)
 for p in "$bin" "$bin.old" "$dir"/mieru-menu.old.*;do
   if [[ -f $p || -L $p ]];then menus+=("$p");fi
 done
 if [[ $(readlink /usr/local/bin/mieru || :) == "$bin" ]];then menus+=(/usr/local/bin/mieru);fi
 for p in "$dir/menu.json" "$dir/node.txt";do
   if [[ -f $p || -L $p ]];then data+=("$p");fi
 done
 if grep -qxF '# managed by mieru-menu' "$drop" 2>/dev/null;then
   reload=yes;data+=("$drop" /etc/mieru-menu-resolv.conf)
 fi
 if [[ $status == not-installed ]];then status=;fi
 if [[ -z $status ]] && ! has mita && (( ! ${#menus[@]} && ! ${#data[@]} ));then return 0;fi
 echo '检测到已有 Mieru 相关内容，请核对路径（同名文件可能属于其他程序）'
 if [[ -n $status ]];then echo "系统软件包 mita：$status"
 elif has mita;then echo "非软件包安装的 mita（保留）：$(command -v mita)";fi
 for p in "${menus[@]}";do printf '菜单或同名文件  %q\n' "$p";done
 for p in "${data[@]}";do printf '配置  %q\n' "$p";done
 printf '%s\n' '---- 是否删除后继续安装？ ----
[0]  保留配置并按原流程升级
[1]  仅删除列出的菜单和旧副本
[2]  删除菜单、mita 软件包和配置
[3]  退出'
 ask '请选择' 0
 case $ans in
 0) return 0;;
 1) (( ${#menus[@]} )) || die 没有可删除的旧菜单
    ask '保留服务和节点配置，删除上面列出的菜单及旧副本。输入 MENU 确认'
    [[ $ans == MENU ]] || exit 0;;
 2) ask '卸载 mita 软件包会中断服务，删除上述菜单、配置及保存的密码，保留防火墙规则。输入 DELETE 确认'
    [[ $ans == DELETE ]] || exit 0
    if [[ -n $status ]];then dpkg --purge mita;fi
    for p in "${data[@]}";do rm -f -- "$p";done
    if [[  $reload == yes ]] && has systemctl;then systemctl daemon-reload;fi;;
 3) exit 0;;
 *) die 无效选项;;
 esac
 for p in "${menus[@]}";do rm -f -- "$p";done
}
install_menu(){
 local backup
 if [[ -L $bin || ( -e $bin && ! -f $bin ) ]];then
   die "$bin 是链接或特殊文件，未覆盖。请运行 ls -ld $bin 查看。"
 fi
 if [[ -f $bin ]] && ! grep -Eq '^# Mita (menu bash|interactive manager) v1[[:space:]]*$' "$bin";then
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
 install -d -m700 "$dir"
 for tool in jq curl openssl python3 ss;do
 if ! has "$tool";then (umask 022; apt-get update;apt-get install -y jq curl openssl iproute2 python3 ca-certificates qrencode);break;fi
 done
 local first=no k rc
 if ! has qrencode && [[ ! $0 -ef $bin ]];then
   (umask 022; apt-get update && apt-get install -y qrencode) || echo '请安装 qrencode，当前仅输出链接'
 fi
 if [[ ! $0 -ef $bin ]];then
 if [[ $# == 0 ]];then startup_cleanup;fi
 install_menu
 if ! has mieru && [[ ! -e /usr/local/bin/mieru && ! -L /usr/local/bin/mieru ]];then ln -s "$bin" /usr/local/bin/mieru;fi
 if [[ /usr/local/bin/mieru -ef $bin ]];then echo '管理命令：mieru'
 else echo 'mieru 已被占用，请使用 mieru-menu';fi
 if [[ ${1:-} == update-manager ]];then return 0;fi
 if has mita;then echo 检测到已有服务，保留配置;else first=yes;fi
 fi
 case ${1:-} in
   ip|dns|show|qr|status|start|stop|restart|logs) action "$1";return;;
   info) action show;return;;
   update-manager) return 0;;
   ''|menu) ;;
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
[ 8]  安装或初始化
[ 9]  修改名称和地址
[10]  设置端口和协议
[11]  修改账号密码
[12]  添加用户
[13]  删除用户
[14]  更新服务端
[15]  设置开机自启
[16]  检测公网 IP
[17]  设置 DNS
[18]  卸载
[ 0]  退出'
 read -rp '请选择 > ' k || break
 case $k in
  1) k=show;; 2) k=qr;; 3) k=status;; 4) k=start;; 5) k=stop;; 6) k=restart;; 7) k=logs;;
  8) k=init;; 9) k=label;; 10) k=ports;; 11) k=password;; 12) k=add;; 13) k=remove;;
  14) k=update;; 15) k=autostart;; 16) k=ip;; 17) k=dns;; 18) k=uninstall;;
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
