# 月度质量问题报告生成器 — 在线升级部署说明

本项目通过 GitHub Actions 自动构建镜像推送到 GHCR，NAS 上用 1ms.run 加速拉取，
watchtower 自动检测新版本并升级。**代码 push 后，NAS 会自动更新，无需手动传文件、删容器、重新构建。**

## 工作原理

- 代码在 GitHub 公开仓库，`main` 分支每次 push 触发 GitHub Actions 构建 Docker 镜像
- 镜像推送到 GHCR（GitHub 官方容器仓库），标签 `latest`，公开镜像无需登录
- NAS 通过 1ms.run 的加速域名 `ghcr.1ms.run` 拉取镜像（解决国内访问 GHCR 慢的问题）
- watchtower 每 5 分钟检查一次镜像，发现新版本自动拉取并重启应用

照片、报告等数据始终在 NAS 内处理，不经过任何外部服务。

## 首次部署（一次性）

SSH 登录 NAS，创建目录并把配置写进去：

```bash
mkdir -p /volume1/docker/monthly-report && cd /volume1/docker/monthly-report
cat > docker-compose.yml <<'EOF'
services:
  report-generator:
    image: ghcr.1ms.run/leetienfu/monthly-report-generator:latest
    container_name: monthly-report-generator
    ports:
      - "25432:5000"
    restart: unless-stopped
    environment:
      - DOWNLOAD_TTL_HOURS=24
    labels:
      - com.centurylinklabs.watchtower.enable=true

  watchtower:
    image: docker.1ms.run/containrrr/watchtower:latest
    container_name: watchtower
    restart: unless-stopped
    volumes:
      - /var/run/docker.sock:/var/run/docker.sock
    environment:
      - TZ=Asia/Shanghai
      - WATCHTOWER_POLL_INTERVAL=300
      - WATCHTOWER_LABEL_ENABLE=true
      - WATCHTOWER_CLEANUP=true
EOF
docker compose up -d
```

> 路径 `/volume1/docker/monthly-report` 按你 NAS 实际情况改（群晖是 `/volume1/...`，威联通是 `/share/...`）。
> 如果 NAS 上是旧版容器在占用 25432 端口，先执行 `docker compose down` 或删掉旧容器再 up。

两个容器会启动：应用本身 + watchtower。之后无需手动干预。

## 日常使用

- **访问应用**：`http://<NAS_IP>:25432`
- **升级**：在这台电脑改完代码 `git push` 即可，watchtower 会在 5 分钟内自动拉取新镜像并重启应用
- **手动触发升级检查**：
  ```bash
  docker run --rm -v /var/run/docker.sock:/var/run/docker.sock containrrr/watchtower --run-once
  ```

## 常用命令

```bash
# 查看应用日志
docker logs -f monthly-report-generator

# 查看 watchtower 日志（排查自动升级问题）
docker logs -f watchtower

# 重启应用
docker restart monthly-report-generator

# 停止所有服务
docker compose down
```

## 注意事项

1. watchtower 使用 `WATCHTOWER_LABEL_ENABLE=true`，只更新带 `watchtower.enable=true` 标签的容器，
   **不会动 NAS 上的其他容器**。
2. 生成文件保留 24 小时自动清理，可用 `DOWNLOAD_TTL_HOURS` 环境变量调整。
