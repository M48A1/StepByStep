# StepByStep

在支持 systemd 的 Linux 服务器上用 root 运行。四个脚本的主菜单每行一个选项，输入数字后按回车。节点链接和二维码包含凭据，请勿公开。

| 服务 | 打开菜单 | 查看节点和二维码 | 显示二维码 |
| --- | --- | --- | --- |
| VLESS REALITY | `vless` | `vless show` | `vless qr` |
| Shadowsocks 2022 | `ss2022` | `ss2022 show` | `ss2022 qr` |
| Snell | `snell` | `snell show` | `snell qr` |
| Mieru | `mieru` | `mieru show` | `mieru qr` |

主菜单前七项依次为查看节点和二维码、显示二维码、查看服务状态、启动、停止、重启、查看日志。输入 `0` 退出。四个命令都支持 `show`、`qr`、`status`、`start`、`stop`、`restart`、`logs`。

- 旧版 Snell 用户请注意，直接运行 `snell` 现在打开菜单。自动启动脚本中请使用 `snell start`。
- 保留 `mieru-menu`。如果系统已有其他 `mieru` 命令，请使用 `mieru-menu`，例如 `mieru-menu qr`。
- 二维码由服务器本地的 `qrencode` 生成。Snell 和 SS2022 可用 `SNELL_HOST=example.org snell qr` 和 `SS_HOST=example.org ss2022 qr` 指定公网地址。请替换示例域名。Mieru 仅为本机保存了密码的用户生成二维码，密码在外部修改后需同步更新。

## 已安装时只更新菜单

按需运行对应的一行。脚本会检查依赖并更新常驻命令，保留节点配置，不主动重启服务。Mieru 遇到无法识别的旧文件时会询问是否保留副本并升级。

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/X2rayVlessInstall.sh) update-manager
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/ss2022.sh) update-manager
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/snell.sh) update-manager
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/mieru.sh) update-manager
```

## 首次安装

选择对应脚本运行。已有节点只想更新菜单时，请使用上面的 `update-manager`。确认重新安装 SS2022 会重置节点配置和访问规则，默认重新生成密码。

### VLESS REALITY

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/X2rayVlessInstall.sh)
```

### Shadowsocks 2022

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/ss2022.sh)
```

### Snell

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/snell.sh)
```

### Mieru

```bash
bash <(curl -qfsSL --proto '=https' https://raw.githubusercontent.com/M48A1/StepByStep/main/mieru.sh)
```
