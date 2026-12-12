# AGENTS.md — dsh-plugin-slides-desk

`@pipefactory/dsh-plugin-slides-desk` 的唯一仓库。插件源码就在根目录，没有 `codebase/` 子克隆，也没有单独的台账仓库。

## 1. git 通道

本机没有 ssh key，`git@github.com:` 这条路由不通；remote 仍写成 SSH 形式，靠下面这层重写走 HTTPS + token：

```
python automation/git-https.py --apply <git 参数>      # 默认 dry-run，只打印
python automation/git-https.py --apply push origin main
```

脚本注入 `url.https://github.com/.insteadOf=git@github.com:`、`http.version=HTTP/1.1`，以及从 `GITHUB_TOKEN`（环境变量或 `.env.local`）取值的 credential helper；token 不进 remote URL，也不进命令行。

- 推送偶发 `Recv failure: Connection was reset`，原样重试；换成别的通道或手工拼 `-c` 参数都不算解决。
- token 只活在 `.env.local`（已 gitignore）。它一旦出现在被跟踪文件、提交信息、issue/PR 正文或日志里，就按泄露处理：先吊销，再清理。
- 权限判据：`python automation/git-https.py --apply push --dry-run origin main` 返回 `Everything up-to-date` 即写权限正常。

## 2. 提交

- 标题 `type(scope): 摘要`，type 取 `feat` `fix` `docs` `chore` `refactor` `test` `release`，scope 取 `host` `client` `store` `ui` `ops` `docs`。
- 正文写“为什么”，不是复述 diff。
- `main` 由维护者直推；发版打 annotated tag `vX.Y.Z`，与 `package.json` 的 `version` 一致。
- 历史只追加：已经推送的提交要改，先拿到明确授权，走新提交或 revert。

## 3. 发布

npm 包 `@pipefactory/dsh-plugin-slides-desk`，`publishConfig.access` 为 public，许可证沿用仓库根的 Apache-2.0。发版三件事必须一致：`package.json.version`、tag、GitHub Release。
