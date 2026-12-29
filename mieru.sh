bash <<'MIERU_INSTALL'
set -euo pipefail
exec 3</dev/tty
umask 077

[[ $EUID -eq 0 ]] || {
    echo "请使用 root 用户运行"
    exit 1
}

ARCH=$(dpkg --print-architecture)
case "$ARCH" in
    amd64|arm64) ;;
    *) echo "暂不支持此架构：$ARCH"; exit 1 ;;
esac

ask() {
    read -r -u 3 -p "$1" REPLY
}

echo "=================================="
echo "     Mieru 服务端交互式安装"
echo "=================================="

EXISTING=0
if command -v mita >/dev/null 2>&1; then
    EXISTING=1
    echo "检测到已安装 Mita"
    echo "重新配置将替换原有用户和监听端口"
    ask "是否继续重新配置？[y/N]："
    [[ $REPLY =~ ^[Yy]$ ]] || exit 0
fi

ask "请输入节点名称 [HK-01]："
NODE=${REPLY:-HK-01}

while true; do
    ask "请输入服务器公网 IP 或域名："
    SERVER=$REPLY
    [[ -n $SERVER && ! $SERVER =~ [[:space:]] ]] && break
done

ask "请输入用户名 [tom]："
USERNAME=${REPLY:-tom}

read -r -s -u 3 -p "请输入密码 [回车随机生成]：" PASSWORD
echo

echo
echo "1. TCP（推荐）"
echo "2. UDP"
echo "3. TCP + UDP"

while true; do
    ask "请选择传输协议 [1]："
    case "${REPLY:-1}" in
        1) PROTOCOLS=(TCP); break ;;
        2) PROTOCOLS=(UDP); break ;;
        3) PROTOCOLS=(TCP UDP); break ;;
        *) echo "请输入 1、2 或 3" ;;
    esac
done

echo
echo "1. 单端口"
echo "2. 多端口"
echo "3. 连续端口范围"

valid_port() {
    [[ $1 =~ ^[1-9][0-9]{3,4}$ ]] &&
    (( $1 >= 1025 && $1 <= 65535 ))
}

while true; do
    ask "请选择端口模式 [1]："
    MODE=${REPLY:-1}

    case "$MODE" in
        1)
            ask "请输入监听端口 [16888]："
            PORT=${REPLY:-16888}
            valid_port "$PORT" || {
                echo "端口必须为 1025-65535"
                continue
            }
            PORTS=("$PORT")
            break
            ;;
        2)
            ask "请输入多个端口，例如 16888,26888,36888："
            [[ $REPLY =~ ^[0-9]+(,[0-9]+)+$ ]] || continue
            IFS=',' read -ra PORTS <<< "$REPLY"
            OK=1
            for P in "${PORTS[@]}"; do
                valid_port "$P" || OK=0
            done
            [[ $OK == 1 ]] || {
                echo "存在无效端口"
                continue
            }
            mapfile -t PORTS < <(
                printf '%s\n' "${PORTS[@]}" | sort -nu
            )
            break
            ;;
        3)
            ask "请输入起始端口 [20000]："
            START=${REPLY:-20000}
            ask "请输入结束端口 [20009]："
            END=${REPLY:-20009}
            if valid_port "$START" &&
               valid_port "$END" &&
               (( END >= START && END-START < 100 )); then
                mapfile -t PORTS < <(seq "$START" "$END")
                break
            fi
            echo "端口范围无效，单次最多开放 100 个端口"
            ;;
        *) echo "请选择 1、2 或 3" ;;
    esac
done

ask "是否自动放行已启用的 UFW 防火墙？[y/N]："
FIREWALL=${REPLY:-n}

ask "是否设置开机自启？[Y/n]："
AUTOSTART=${REPLY:-y}

echo
echo "========== 配置确认 =========="
echo "节点名称：$NODE"
echo "服务器：$SERVER"
echo "用户名：$USERNAME"
echo "协议：${PROTOCOLS[*]}"
echo "端口：${PORTS[*]}"
echo "系统架构：$ARCH"
echo "开机自启：$AUTOSTART"
echo "UFW 放行：$FIREWALL"
echo "=============================="

ask "确认安装？[Y/n]："
[[ ${REPLY:-y} =~ ^[Yy]$ ]] || exit 0

echo "[1/5] 安装依赖..."
apt-get update -qq
apt-get install -y curl jq openssl ca-certificates iproute2

if [[ -z $PASSWORD ]]; then
    PASSWORD=$(openssl rand -hex 16)
fi

echo "[2/5] 检查端口..."

for PROTO in "${PROTOCOLS[@]}"; do
    FLAG=-ltnp
    [[ $PROTO == UDP ]] && FLAG=-lunp
    for P in "${PORTS[@]}"; do
        RESULT=$(ss -H "$FLAG" "sport = :$P")
        if [[ -n $RESULT ]] &&
           grep -v '"mita"' <<< "$RESULT" | grep -q .; then
            echo "端口 $P/$PROTO 已被其他程序占用"
            exit 1
        fi
    done
done

TMP=$(mktemp -d)
trap 'rm -rf "$TMP"' EXIT

echo "[3/5] 下载官方最新版本..."

VERSION=$(curl -fsSL --retry 3 \
    https://api.github.com/repos/enfein/mieru/releases/latest |
    jq -er '.tag_name' | sed 's/^v//')

[[ $VERSION =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || {
    echo "获取版本失败"
    exit 1
}

URL="https://github.com/enfein/mieru/releases/download/v${VERSION}/mita_${VERSION}_${ARCH}.deb"

curl -fL --retry 3 "$URL" -o "$TMP/mita.deb"

dpkg -i "$TMP/mita.deb"
systemctl start mita

for i in {1..15}; do
    if mita status >/dev/null 2>&1; then
        break
    fi
    sleep 1
done

echo "[4/5] 生成配置..."

BINDINGS='[]'

for PROTO in "${PROTOCOLS[@]}"; do
    if [[ $MODE == 3 ]]; then
        BINDINGS=$(jq -c \
            --arg range "$START-$END" \
            --arg proto "$PROTO" \
            '. + [{portRange:$range,protocol:$proto}]' \
            <<< "$BINDINGS")
    else
        for P in "${PORTS[@]}"; do
            BINDINGS=$(jq -c \
                --argjson port "$P" \
                --arg proto "$PROTO" \
                '. + [{port:$port,protocol:$proto}]' \
                <<< "$BINDINGS")
        done
    fi
done

printf '%s' "$PASSWORD" | jq -Rs \
    --arg name "$USERNAME" \
    --argjson bindings "$BINDINGS" \
    '{
        portBindings:$bindings,
        users:[{name:$name,password:.}],
        loggingLevel:"INFO"
    }' > "$TMP/config.json"

mita replace config "$TMP/config.json"

if mita status | grep -q RUNNING; then
    mita stop
fi

mita start

if [[ $AUTOSTART =~ ^[Yy]$ ]]; then
    systemctl enable mita
else
    systemctl disable mita
fi

echo "[5/5] 配置防火墙..."

if [[ $FIREWALL =~ ^[Yy]$ ]]; then
    if command -v ufw >/dev/null &&
       LC_ALL=C ufw status | grep -q '^Status: active'; then
        for PROTO in "${PROTOCOLS[@]}"; do
            if [[ $MODE == 3 ]]; then
                ufw allow "$START:$END/${PROTO,,}"
            else
                for P in "${PORTS[@]}"; do
                    ufw allow "$P/${PROTO,,}"
                done
            fi
        done
    else
        echo "UFW 未安装或未启用，请自行检查防火墙"
    fi
fi

STATUS=$(mita status)
echo "$STATUS"

if ! grep -q RUNNING <<< "$STATUS"; then
    echo "启动失败，请检查日志"
    journalctl -u mita -n 30 --no-pager
    exit 1
fi

install -d -m 700 /root/mieru

{
    echo "========== Mieru 节点信息 =========="
    echo "节点名称：$NODE"
    echo "服务器：$SERVER"
    echo "版本：$VERSION"
    echo "用户名：$USERNAME"
    echo "密码：$PASSWORD"
    echo "传输协议：${PROTOCOLS[*]}"
    if [[ $MODE == 3 ]]; then
        echo "端口范围：$START-$END"
    else
        echo "端口：${PORTS[*]}"
    fi
    echo "运行状态：RUNNING"
    echo "===================================="
} | tee /root/mieru/node.txt

chmod 600 /root/mieru/node.txt

echo
echo "安装完成！"
echo "查看节点信息：cat /root/mieru/node.txt"
echo "请同时检查 VPS 服务商的安全组。"
MIERU_INSTALL
