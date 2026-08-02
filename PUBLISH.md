# 发布到 GitHub 操作指南

> 本文档是给仓库所有者 Fay 的快速操作备忘。按步骤点完，5 分钟内就能把 `cfo-agent` 推到 GitHub 并开启 Pages 演示链接。

---

## 方案 A：GitHub Desktop（推荐，已用过）

1. 安装 [GitHub Desktop](https://desktop.github.com/)；
2. 打开 GitHub Desktop → **File → Add local repository**；
3. 选择本文件夹：`D:\WorkBuddy_Space\073_CFO_Agent_GitHub发布\cfo-agent`；
4. 首次会提示「该目录不是 git 仓库」，点击 **create a repository**；
5. 填写：
   - Repository name：`cfo-agent`
   - Description：财务总监智能体 · 大健康拟上市企业上市审核驾驶舱
   - 勾选 **Keep this code private** 去掉（因为你要 Public）
6. 点击 **Publish repository**；
7. 等上传完成，去网页版仓库确认文件都在。

---

## 方案 B：GitHub 网页直接上传

1. 登录 GitHub → 右上角 **+ → New repository**；
2. 填 Repository name：`cfo-agent`；
3. 选 **Public**；
4. 不要勾选 README / .gitignore / license（我们已经准备好了）；
5. 点击 **Create repository**；
6. 在新仓库页面点击 **uploading an existing file**；
7. 把 `cfo-agent` 文件夹里的所有文件/文件夹拖到上传区；
8. Commit message 写 `init: CFO Agent v3.0.0`，点击 **Commit changes**。

---

## 开启 GitHub Pages 演示

1. 进入仓库 → 顶部 **Settings**；
2. 左侧菜单拉到最下 → **Pages**；
3. **Build and deployment → Source** 选择 **GitHub Actions**；
4. 回到仓库首页，随便改一个文件（比如在 README 里加一行空行）并提交，触发 `.github/workflows/deploy.yml`；
5. 等 1–2 分钟后，访问：

```text
https://你的GitHub用户名.github.io/cfo-agent/
```

例如：`https://fay83.github.io/cfo-agent/`

---

## 想更新怎么办？

- 用 GitHub Desktop：修改本地文件 → 左侧看到变更 → 填 Summary → **Commit to main** → **Push origin**。
- 用网页：直接点文件 → 编辑 → Commit changes。
- 推送后 Pages 工作流会自动重新部署，约 1 分钟生效。

---

## 常见问题

**Q：仓库名可以不改，就用中文名吗？**
A：GitHub 仓库名不支持中文，建议就用 `cfo-agent`。本地文件夹名可以保留中文，不影响。

**Q：Public 后别人会看到我上传的真实财务数据吗？**
A：不会。仓库里只有示例数据。真实数据留在你自己电脑，不要上传。

**Q：License 为什么是 CC BY-NC-ND？**
A：这是「公开可见、禁止商用、禁止二次修改分发」的许可，适合培训演示时甩链接，又避免被直接搬走商用。

---

*发布前最后检查：README 里的「你的用户名」是否已替换为真实 GitHub 用户名？*
