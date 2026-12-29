#!/bin/bash
# Mita menu bash v1
[ -n "$BASH_VERSION" ] || exec /bin/bash "$0" "$@"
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
label(){
 ask 节点名称 "$(jq -r '.node // "HK-01"' <<<"$m")"; local node=$ans
 ask 公网IP或域名 "$(jq -r '.host // empty' <<<"$m")"
 [[ -n $ans ]] || die 地址不能为空
 m=$(jq --arg n "$node" --arg h "$ans" '.node=$n|.host=$h' <<<"$m")
}
credential(){
 read -rsp '密码（回车随机生成）> ' pw; echo
 if [[ -z $pw ]]; then pw=$(openssl rand -hex 16); fi
 m=$(jq --arg n "$name" '.keys[$n]=input' <<<"$m $(printf %s "$pw"|jq -Rs .)")
}
ports(){
 ask '协议 1 TCP / 2 UDP / 3 TCP+UDP' 1
 case $ans in 1) protocols=(TCP);;2) protocols=(UDP);;3) protocols=(TCP UDP);;*) die 无效协议;;esac
 ask '端口模式 1 单个 / 2 多个 / 3 连续范围' 1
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
 jq '{portBindings,users:[.users[].name]}' <<<"$cfg"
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
 echo '已保存。选择 2 查看密码。请检查云安全组。'
 if [[ $fw == yes ]];then
 if has ufw && LC_ALL=C ufw status | grep -q '^Status: active';then
 while read -r rule;do ufw allow "$rule";done < <(jq -r '.[]|"\(.port)/\(.protocol|ascii_downcase)"' <<<"$bindings")
 else echo UFW未启用，未修改规则;fi
 fi
}
action(){
 tmp=$(mktemp -d "$dir/.work.XXXXXXXX")
 trap 'rm -rf -- "$tmp"' EXIT
 m=$(meta);fw=no
 case $1 in
 1)
 if has mita;then daemon;cfg=$(readcfg)
 jq -e '((.users|length)+(.portBindings|length))==0' <<<"$cfg" >/dev/null || die 已有配置，请使用修改菜单
 fi
 label;ask 用户名 tom;name=$ans;credential;ports
 auto=disable;if yes 开机自启？ y;then auto=enable;fi
 cfg=$(jq --arg n "$name" --slurpfile b <(echo "$bindings") '{portBindings:$b[0],users:[{name:$n,password:.keys[$n]}],loggingLevel:"INFO"}' <<<"$m")
 if ! has mita;then yes 安装官方最新版？ y || exit 0;package;fi
 mode=init;apply;;
 2)
 jq '{node,host}' <<<"$m"
 if has mita;then readcfg | jq '{portBindings,users:[.users[]?.name]}' || echo 无法读取实时配置;fi
 if yes '显示本机保存的明文密码？外部修改后可能过期';then jq '.keys' <<<"$m";fi;;
 3) label;save;;
 4|5|6|7|8)
 readcfg >"$tmp/old";cfg=$(cat "$tmp/old");mode=user
 jq '{portBindings,users:[.users[].name]}' <<<"$cfg"
 if [[ $1 == 4 || $1 == 5 ]];then
 ports;mode=net;cfg=$(jq --slurpfile b <(echo "$bindings") '.portBindings=$b[0]' <<<"$cfg")
 else
 if [[ $1 != 7 ]];then
 ask 现有用户名;old=$ans
 jq -e --arg n "$old" 'any(.users[];.name==$n)' <<<"$cfg" >/dev/null || die 用户不存在
 m=$(jq --arg n "$old" 'del(.keys[$n])' <<<"$m")
 fi
 if [[ $1 == 8 ]];then
 cfg=$(jq --arg n "$old" 'del(.users[]|select(.name==$n))|if (.users|length)==0 then error("请保留一个用户") else . end' <<<"$cfg")
 else
 ask 用户名 "${old:-}";name=$ans;[[ -n $name ]] || die 用户名不能为空
 if [[ $name != "${old:-}" ]] && jq -e --arg n "$name" 'any(.users[];.name==$n)' <<<"$cfg" >/dev/null;then die 用户名重复;fi
 credential
 cfg=$(jq --arg n "$name" --arg o "${old:-}" --slurpfile info <(echo "$m") '{name:$n,password:$info[0].keys[$n]} as $u|if $o=="" then .users+=[$u] else (.users[]|select(.name==$o)) |= (del(.hashedPassword)+$u) end' <<<"$cfg")
 fi
 fi
 apply;;
 9) daemon;if ! running;then mita start;fi;;
 10) mita stop;;
 11) daemon;if running;then mita stop;fi;mita start;;
 12) journalctl -u mita -n 60 --no-pager;;
 13) yes 更新服务端可能断开连接，继续？ || exit 0;package;;
 14) ask '1 启用自启 / 2 禁用自启' 1;case $ans in 1) systemctl enable mita;;2) systemctl disable mita;;esac;;
 15) ask '卸载 Mita 和菜单，删除 menu.json、node.txt，保留防火墙规则。输入 DELETE 确认'
 [[ $ans == DELETE ]] || exit 0
 if has mita;then dpkg --purge mita;fi
 if [[ $(readlink /usr/local/bin/mieru || :) == "$bin" ]];then rm /usr/local/bin/mieru;fi
 rm -f "$dir/menu.json" "$dir/node.txt" "$bin";;
 *) echo 无效选项;;
 esac
}
main(){
 (( EUID == 0 )) || die 请使用root运行
 install -d -m700 "$dir"
 for tool in jq curl openssl ss;do
 if ! has "$tool";then (umask 022; apt-get update;apt-get install -y jq curl openssl iproute2 ca-certificates);break;fi
 done
 local first=no k
 if [[ ! $0 -ef $bin ]];then
 if [[ -e $bin ]] && ! grep -qx '# Mita menu bash v1' "$bin" && ! grep -qx '# Mita interactive manager v1' "$bin";then die 命令路径已占用;fi
 install -m700 "$0" "$bin"
 if ! has mieru && [[ ! -L /usr/local/bin/mieru ]];then ln -s "$bin" /usr/local/bin/mieru;fi
 echo '常驻命令 mieru-menu'
 if [[ /usr/local/bin/mieru -ef $bin ]];then echo '快捷命令 mieru';fi
 if has mita;then echo 检测到已有服务，保留配置;else first=yes;fi
 fi
 while :;do
 if [[ $first == yes ]];then k=1;first=no
 else
 echo '======== Mieru 管理 ========'
 if has mita;then dpkg-query -W mita || :;mita status || :;systemctl is-enabled mita || :;fi
 echo '1 安装或初始化   2 查看节点和密码   3 修改名称和地址
4/5 设置端口和协议   6 修改账号密码   7 添加用户   8 删除用户
9 启动   10 停止   11 重启代理   12 日志
13 更新   14 开机自启   15 卸载   0 退出'
 read -rp '选择 > ' k || break
 [[ $k != 0 ]] || break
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
