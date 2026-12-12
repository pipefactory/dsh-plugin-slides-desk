# AGENTS.md — dsh-plugin-slides-desk

`@pipefactory/dsh-plugin-slides-desk` 的唯一仓库。插件源码就在根目录，没有 `codebase/` 子克隆，也没有单独的台账仓库。

## 1. git 通道

本机没有 ssh key，`git@github.com:` 这条路由不通。`origin` 仍写成 SSH 形式，本仓库的 `.git/config` 里靠 `url.https://github.com/.insteadOf=git@github.com:` 重写到 HTTPS；这条本地配置不跟仓库走，换机器 clone 后先跑一次脚本或改回 HTTPS URL。

推送凭据是 Windows 凭据管理器里已存的 github 账号（gcm），`git push origin main` 直接可用。`.env.local` 里的 PAT **只读**（Contents: read），服务 GitHub API；只有把它升级成 contents:write 之后，`--token` 才推得动。

```
python automation/git-https.py --apply push origin main       # 默认 dry-run，只打印
python automation/git-https.py --apply --retries 5 fetch --prune
```

脚本注入上面那条 HTTPS 重写与 `http.version=HTTP/1.1`，并对本机反复出现的连接失败（`Connection was reset`、`Could not connect to server`）自动重试；`--token` 才切换到 PAT 凭据。判据：输出里出现 `main -> main` 或 `Everything up-to-date`。

- 网络在这里会间歇性断，失败先重试，别换通道，也别手工拼 `-c` 参数。
- token 只活在 `.env.local`（已 gitignore）。它一旦出现在被跟踪文件、提交信息、issue/PR 正文或日志里，就按泄露处理：先吊销，再清理。

## 2. 提交

- 标题 `type(scope): 摘要`，type 取 `feat` `fix` `docs` `chore` `refactor` `test` `release`，scope 取 `host` `client` `store` `ui` `ops` `docs`。
- 正文写“为什么”，不是复述 diff。
- `main` 由维护者直推；发版打 annotated tag `vX.Y.Z`，与 `package.json` 的 `version` 一致。
- 历史只追加：已经推送的提交要改，先拿到明确授权，走新提交或 revert。

## 3. 发布

npm 包 `@pipefactory/dsh-plugin-slides-desk`，`publishConfig.access` 为 public，许可证沿用仓库根的 Apache-2.0。发版三件事必须一致：`package.json.version`、tag、GitHub Release。
