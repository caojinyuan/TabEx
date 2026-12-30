# TabEx 发布流程与签名

TabEx 的应用内更新只安装**经过发布签名校验**的安装包。本文说明签名机制、首次准备和每次发布的步骤。

## 签名机制

- **算法**：Ed25519（RFC 8032），由 [`tabexplorer/signing.py`](../tabexplorer/signing.py) 用纯 Python 实现，不依赖第三方库，单次校验约 10 ms。
- **签什么**：每个发布附带三个资产：
  | 资产 | 内容 |
  |---|---|
  | `TabEx.zip` | 程序包（顶层 `TabEx\` 目录，含 `TabEx.exe` 与 `TabEx_internal\`） |
  | `TabEx-release.json` | 清单：版本号、标签、发布时间、更新说明、安装包大小与 SHA-256 |
  | `TabEx-release.json.sig` | 用发布私钥对清单原始字节的 Ed25519 签名（Base64） |
- **客户端校验链**：
  1. 只从 `https://github.com/caojinyuan/TabEx/releases/download/` 下载资产。
  2. 用程序内置的公钥（`RELEASE_PUBLIC_KEYS`）校验清单签名；不匹配就不提供应用内安装，只显示发布页链接。
  3. 下载 `TabEx.zip` 时边下边算 SHA-256，大小或哈希与清单不符就丢弃。
  4. 解压时拒绝 `..`、绝对路径和 `TabEx\` 目录以外的条目，并确认包内有 `TabEx.exe` 与 `TabEx_internal\`。
  5. 用户确认重启后，暂存目录中的新版 `TabEx.exe --apply-update` 等待旧进程退出，把旧程序文件移入 `.tabex-update\backup-*`，复制新文件；任何一步失败都还原旧文件。完成后重新启动，并在启动时提示结果（日志：`TabEx_logs\update.log`）。
  6. `TabEx_config\`、`TabEx_logs\`、`TabEx_components\` 等用户数据不会被触碰。下次启动会清理暂存和备份目录。
- **为什么不用 Authenticode 证书**：代码签名证书需要付费购买并做身份验证，而且无法在仓库里自动生成。Ed25519 发布签名能保护**更新通道**的完整性（GitHub 账号或下载链路被篡改时，客户端都会拒绝安装）。Windows SmartScreen 信誉仍需要 Authenticode。如果以后购买了证书，在 `3_release.bat` 打包后、`release.py sign` 之前用 `signtool sign /fd SHA256 /tr <时间戳服务> /td SHA256 TabEx.exe` 签名即可，两者可以叠加使用。

## 首次准备（每位发布者一次）

```powershell
.\.venv\python-3.13.13\python.exe -X utf8 tools\release.py keygen
```

- 私钥写入 `%USERPROFILE%\.tabex\release-signing.key`（32 字节十六进制）。**请离线备份，绝不要提交到仓库。**
- 命令会打印公钥；公钥必须出现在 `tabexplorer/signing.py` 的 `RELEASE_PUBLIC_KEYS` 中，客户端才会信任这把私钥签的发布。
- **轮换密钥**：先发布一个同时包含新旧两个公钥的版本，等用户升级后，再用新私钥签名，并在之后的版本中移除旧公钥。
- **用环境变量提供私钥**：设置 `TABEX_SIGNING_KEY`（私钥十六进制内容）时，`release.py` 会优先读取它，适合在其他机器上临时签名。仓库目前没有启用 GitHub Actions，签名和发布都在本机完成。

## 每次发布

1. 更新 `TabEx.py` 中的 `APP_VERSION`（版本号的唯一来源），同步更新 README 与 `docs/DESIGN.md` 的更新记录。
2. 运行 `3_release.bat`。它依次执行依赖检查、全部回归测试、打包和原生验证；检测到签名密钥时，还会自动在 `artifacts\release\` 生成 `TabEx.zip`、`TabEx-release.json` 和 `.sig`。
   - `2_build_exe.bat` 是日常快速打包：不装依赖、不跑单元测试、不签名，只做几秒原生冒烟检查，**不能用来发布**。
   - 也可以手动签名：`python tools\release.py sign --notes docs\notes-v4.54.md`（`--notes` 是 Markdown 格式的更新说明，会显示在客户端的更新窗口中）。
3. 校验：`python tools\release.py verify`。
4. 提交并推送代码，打标签：`git tag v4.54 && git push origin v4.54`。
5. 上传：
   - 自动：设置 `GITHUB_TOKEN`（需要 repo 权限）后运行 `python tools\release.py publish`。新发布先建成草稿，按 安装包 → 签名 → 清单 的顺序上传完再转为正式发布，客户端不会看到缺少附件的中间状态；加 `--draft` 则停在草稿。
   - 手动：在 GitHub Releases 新建 `v4.54`，上传 `artifacts\release\` 下的三个文件。
6. 验证：在旧版本中点「工具 → 帮助与诊断 → 检查更新」，应出现“已通过发布签名校验”和「下载并安装」按钮。

## 故障处理

| 现象 | 原因与处理 |
|---|---|
| 更新窗口提示“未附带签名清单” | 发布缺少 `.json` 或 `.sig`，补传即可 |
| 检查更新后只显示发布页链接 | 签名不匹配，日志中有 `signed manifest rejected`；确认使用了与公钥对应的私钥 |
| 安装失败并提示已保留原版本 | 查看 `TabEx_logs\update.log`。常见原因是杀毒软件占用了文件，或目录没有写权限 |
| 需要手动回滚 | 旧程序文件在安装目录的 `.tabex-update\backup-*` 中，下次启动前都可以手动复制回去 |
