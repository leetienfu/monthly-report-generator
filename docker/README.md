# 月度质量问题报告生成器 — 在线升级部署说明

本项目通过 GitHub Actions 自动构建镜像推送到 GHCR，NAS 上用 1ms.run 加速拉取，
watchtower 自动检测新版本并升级。**代码 push 后，NAS 会自动更新，无需手动传文件、删容器、重新构建。**

## 工作原理

- 代码在 GitHub 私有仓库，`main` 分支每次 push 触发 GitHub Actions 构建 Docker 镜像
- 镜像推送到 GHCR（GitHub 官方容器仓库），标签 `latest`
- NAS 通过 1ms.run 的加速域名 `ghcr.1ms.run` 拉取镜像（解决国内访问 GHCR 慢的问题）
- watchtower 每 5 分钟检查一次镜像，发现新版本自动拉取并重启应用

照片、报告等数据始终在 NAS 内处理，不经过任何外部服务。

## 首次部署（一次性）

### 1. 准备 GitHub Token

在 GitHub → Settings → Developer settings → Personal access tokens → Tokens (classic) 生成一个 Token，
勾选 `read:packages` 权限。这个 Token 用于 NAS 拉取 GHCR 私有镜像。

### 2. NAS 上登录 GHCR 加速域名

```bash
# 把 <GITHUB_USER> 和 <TOKEN> 换成你的实际值
echo <TOKEN> | docker login ghcr.1ms.run -u <GITHUB_USER> --password-stdin
```

登录凭据会保存到 `/root/.docker/config.json`，watchtower 会读取它来拉取私有镜像。
如果 NAS 用的不是 root 用户，登录后再确认凭据文件路径，并同步修改 `docker-compose.yml` 里 watchtower 的挂载路径。

### 3. 修改 compose 中的占位符

编辑 `docker-compose.yml`，把 `<GITHUB_USER>` 和 `<REPO_NAME>` 换成你的 GitHub 用户名和仓库名。

### 4. 启动

```bash
cd docker
docker compose up -d
```

两个容器会启动：应用本身 + watchtower。之后无需手动干预。

## 日常使用

- **访问应用**：`http://<NAS_IP>:25432`
- **升级**：在这台电脑改完代码 `git push` 即可，watchtower 会在 5 分钟内自动拉取新镜像并重启应用
- **手动触发升级检查**：
  ```bash
  docker run --rm -v /var/run/docker.sock:/var/run/docker.sock \
    -v /root/.docker/config.json:/config.json:ro \
    containrrr/watchtower --run-once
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
3. GitHub Actions 需要仓库开启 Packages 权限（Settings → Actions → General → Workflow permissions 勾选 `read and write`）。
