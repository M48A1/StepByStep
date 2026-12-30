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

## 历史安装检查和清理

运行下方对应的安装脚本即可检查服务器上的旧文件。没有发现历史安装时，脚本直接进入首次安装。检测到残留时，先列出路径和类型，再显示下列选项。日常打开管理菜单不会触发清理。

| 选择 | 处理方式 |
| --- | --- |
| 1 | 更新常驻菜单，保留服务和配置。 |
| 2 | 输入 `MENU` 后仅删除确认归属的菜单和快捷命令，随后退出。 |
| 3 | 重新安装服务端，沿用原配置和凭据。服务可能短暂中断，缺少可用配置时会停止。 |
| 4 | 输入 `DELETE` 后清理已识别的安装，再全新安装。即使新安装失败，已删除的密钥和配置也无法恢复。 |
| 5 | 输入 `DELETE` 后清理已识别的安装并退出。 |
| 0 或回车 | 退出，不执行清理或安装。 |

已更新的管理菜单也提供卸载入口。直接运行 `vless uninstall`、`ss2022 uninstall`、`snell uninstall` 或 `mieru uninstall` 会展示清单并要求输入 `DELETE`，效果与选项 5 相同。

脚本检查各服务的常用安装路径、systemd 服务、管理命令、配置、节点信息，以及 `/root`、`/tmp`、`/var/tmp` 和相关缓存目录中的特定安装包和临时文件。只删除识别出的项目，保留无关文件、共享依赖、防火墙规则和全局网络设置。Snell 可清理带脚本标记的专用 sysctl 文件。Mieru 通过 dpkg 清除已安装的 mita 软件包。存在自定义服务、共享 Xray 实例或可疑路径时，请先核对保留项。

## 首次安装或检查旧安装

选择对应脚本运行。只想更新菜单时，也可直接使用上面的 `update-manager`。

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
