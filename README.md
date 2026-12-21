# X2rayVlessInstall

```bash
bash <(curl -Ls https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/X2rayVlessInstall.sh)
```


# ss2022

```bash
bash <(curl -Ls https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/ss2022.sh)
```

# Snell

[snell.sh](./snell.sh) 包含安装向导、systemd 服务配置和管理命令的 Bash 源码。支持使用 glibc 和 systemd 247+ 的 Linux，架构为 x86_64、aarch64 或 i386。服务端使用 [Snell 官方发布的二进制包](https://kb.nssurge.com/surge-knowledge-base/zh/release-notes/snell)。

在服务器上用 root 运行安装向导。选择 5.0.1 或 6.0.0（测试版），再输入 1024–65535 之间的空闲端口。

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/snell.sh)
```

已下载仓库时，可以先检查源码，再执行 `sudo bash snell.sh`。非交互安装示例为 `sudo env SNELL_VERSION=5.0.1 SNELL_PORT=23456 bash snell.sh`。

脚本按版本和架构校验安装包的 SHA-256，生成随机密钥，配置非 root 服务并设置开机自启。首次安装监听所有 IPv4 地址。请按需在防火墙和云安全组放行所选 TCP 端口，v5 使用 QUIC Proxy Mode 时还需放行同端口 UDP。脚本不会更改防火墙或接管其他安装器创建的服务。

安装或更新成功后，终端会显示一行 Snell 节点。将实际输出复制到 Surge 配置的 `[Proxy]` 区域。以下为示例，实际密钥请勿公开。

```ini
Snell = snell, proxy.example.com, 23456, psk=YOUR_PSK, version=5
```

脚本从 SSH 连接或本机网卡识别公网 IPv4。如果显示 `YOUR_SERVER_IP`，请替换为公网 IPv4 或域名，也可运行 `sudo env SNELL_HOST=proxy.example.com snell info` 指定地址。安装输出重定向到文件或管道时会隐藏节点，避免密钥写入日志。

| 命令 | 用途 |
| --- | --- |
| `snell` | 启动服务 |
| `snell menu` | 打开中文管理菜单 |
| `snell status` / `snell logs` | 查看状态或跟踪日志 |
| `snell stop` / `snell restart` | 停止或重启服务 |
| `snell info` | 再次显示含密钥的 Surge 节点 |
| `snell update` | 重装或切换当前脚本支持的版本，保留配置 |
| `snell uninstall` | 输入 `DELETE` 确认后删除服务、程序、配置和密钥 |

修改 `/etc/snell/snell-server.conf` 后运行 `snell restart`。管理命令保存在 `/usr/local/bin/snell`，日常启停不需要重新下载脚本。
