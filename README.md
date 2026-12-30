# StepByStep

在支持 systemd 的 Linux 服务器上用 root 运行。四个脚本的主菜单每行一个选项，输入数字后按回车。节点链接和二维码包含凭据，请勿公开。

| 服务 | 打开菜单 | 查看节点和二维码 | 显示二维码 |
| --- | --- | --- | --- |
| VLESS REALITY | `vless` | `vless show` | `vless qr` |
| Shadowsocks 2022 | `ss2022` | `ss2022 show` | `ss2022 qr` |
| Snell | `snell` | `snell show` | `snell qr` |
| Mieru | `mieru` | `mieru show` | `mieru qr` |

主菜单前八项依次为查看节点和二维码、显示二维码、查看服务状态、启动、停止、重启、查看日志、版本管理。输入 `0` 退出。四个命令都支持 `show`、`qr`、`status`、`start`、`stop`、`restart`、`logs`。

- 旧版 Snell 用户请注意，直接运行 `snell` 现在打开菜单。自动启动脚本中请使用 `snell start`。
- 保留 `mieru-menu`。如果系统已有其他 `mieru` 命令，请使用 `mieru-menu`，例如 `mieru-menu qr`。
- 二维码由服务器本地的 `qrencode` 生成。Snell 和 SS2022 可用 `SNELL_HOST=example.org snell qr` 和 `SS_HOST=example.org ss2022 qr` 指定公网地址。请替换示例域名。Mieru 仅为本机保存了密码的用户生成二维码，密码在外部修改后需同步更新。

## 服务端版本管理

四个主菜单都用 **第 8 项** 管理服务端版本。已有节点先用下方 `update-manager` 更新常驻菜单。版本管理显示本地服务端版本、最新稳定版、最近测试版和更新状态。打开普通管理菜单不会在后台检查版本。

| 服务 | 版本菜单 | 只检查版本 | 确认后升级稳定版 |
| --- | --- | --- | --- |
| VLESS / Xray | `vless versions` | `vless check` | `vless upgrade` |
| SS2022 | `ss2022 versions` | `ss2022 check` | `ss2022 upgrade` |
| Snell | `snell versions` | `snell check` | `snell upgrade` |
| Mieru / Mita | `mieru versions` | `mieru check` | `mieru upgrade` |

| 选项 | 功能 |
| --- | --- |
| 1 | 安装官方最新稳定版，可重装或手动切回较早的稳定版本。 |
| 2 | 安装最近的测试版。测试版可能早于稳定版，请核对目标版本。 |
| 3 | 指定官方版本号，可带前缀 `v`。需要对应架构的官方安装包。 |
| 4 | 刷新版本和更新状态。 |
| 5 | 仅在稳定版高于本地版本时升级，保留已有配置。无法确认版本时停止。 |
| 0 | 返回。 |

版本切换需要输入 `y` 确认，可能短暂中断服务。新旧版本的配置或客户端协议可能不兼容。切换版本时不会自动执行旧安装清理。只更新菜单用 `update-manager`，升级服务端用 `upgrade`。旧命令 `ss2022 version` 仍显示管理脚本版本。

- Xray、SS2022 和 Mieru 查询官方 GitHub Releases，默认安装最新稳定版。测试版取最近 30 条发布记录中标记为预发布且发布时间最晚的一条。API 限流或网络故障时可稍后重试。
- SS2022 仍可用 `SS_VERSION` 固定安装版本。
- Snell 从 [Surge 官方发布记录](https://kb.nssurge.com/surge-knowledge-base/zh/release-notes/snell) 读取正式版与测试版。本地版本取自受管安装记录。首次安装默认选择官网稳定版，查询失败时提示并回退到 5.0.1。运行 `snell update` 时按回车默认重装当前版本。跨大版本请先检查服务端和客户端配置兼容性。

### 四个脚本的服务端安装包校验

首次安装、重装、升级和切换版本时，校验步骤都自动完成，无需手动填写 SHA-256 或再次确认。切换版本、应用配置和删除旧文件的确认提示仍然保留。

- 找到校验值时，脚本自动核对。摘要不匹配、格式错误或多个来源给出的摘要冲突时，立即停止安装。
- 确认没有对应的官方或内置校验值时，脚本显示警告、下载地址和本地计算的 SHA-256，随后自动继续安装。**此时无法核实安装包完整性。**
- 发布记录查询失败、找不到对应版本或架构的安装包、已列出的校验文件下载失败时，脚本停止安装。Snell 查询官网摘要失败时可使用已有的内置值。

Xray、SS2022 和 Mieru 会检查官方 GitHub Release 中目标安装包的 `digest`，并核对同一发布记录列出的同名 `.sha256`、`.dgst` 或 `SHA256SUMS` 中的对应摘要。Xray 使用官方安装器的 `--local` 选项安装已下载的 ZIP 包。

#### Snell 校验值来源

`snell versions` 支持选择正式版、测试版或手动输入 Snell 5 及以上的版本号。脚本按版本和 CPU 架构从 `dl.nssurge.com` 下载 Linux ZIP 包。解压前会依次查找同名 `.zip.sha256`、`.sha256` 和同目录的 `SHA256SUMS`。5.0.1 和 6.0.0 还内置了 amd64、aarch64、i386 的校验值。

本次主菜单调整将修改 SNI 移至 VLESS 第 13 项，安装或重新安装移至 SS2022 第 12 项，安装或初始化移至 Mieru 第 14 项。卸载入口分别为 VLESS 第 14 项、SS2022 第 13 项、Snell 第 9 项、Mieru 第 18 项。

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
