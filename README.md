# X2rayVlessInstall

```bash
bash <(curl -Ls https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/X2rayVlessInstall.sh)
```



# naiveproxy


```bash
bash <(curl -Ls https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/naiveproxy.sh)
```


# ss2022

```bash
bash <(curl -Ls https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/ss2022.sh)
```



```bash
bash <(curl -fsSL https://raw.githubusercontent.com/M48A1/StepByStep/refs/heads/main/nowhere.sh)
```

# Snell

如果 Linux 服务器已安装并注册了可信的 `snell-server` 服务，可用本仓库的 [snell](./snell) 命令启动它。支持 systemd 和 OpenRC。命令只请求启动服务，不联网下载、不修改配置或开机自启设置。

在服务器上进入本仓库目录，以 root 身份执行一次，或在 `install` 前加 `sudo`。如已有同名命令，先确认其用途，避免覆盖。

```sh
if command -v snell >/dev/null 2>&1 || [ -e /usr/local/bin/snell ] || [ -L /usr/local/bin/snell ]; then
    echo '已有 snell 命令或同名文件，已跳过安装。'
else
    install -m 0755 ./snell /usr/local/bin/snell
fi
```

以后直接运行以下命令。普通用户运行时，如系统已安装 `sudo`，会通过它请求启动权限。

```sh
snell
```

如启动失败，使用 `systemctl status snell-server.service`（systemd）或 `rc-service snell-server status`（OpenRC）检查服务。

> 不建议直接执行 `git.io/Snell.sh` 的免证书校验安装命令。原命令和[第三方脚本的自更新流程](https://github.com/xOS/Snell/blob/a521f5eddd74daa4691f67aa1fd540964e01b7d8/Snell.sh#L2813-L2833)都跳过了 HTTPS 证书校验。尚未安装服务时，请先查阅 [Snell 官方说明](https://kb.nssurge.com/surge-knowledge-base/zh/release-notes/snell)。

