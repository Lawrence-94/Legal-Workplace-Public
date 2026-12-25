# 公开发布流程（仅公开演示目录）

## 1. 分离环境
- 生产法务工作区留在独立的私有目录（企业许可的本地存储／私有仓库）。不要将真实工作区设为公开仓库的克隆目录，不要自动同步。公开目录只含经批准的代码与虚构示例。
- 公共版中的公司档案、Playbook、标准合同和演示案例已替换为虚构骨架。不得填入真实商事信息。需要完整公司专用规则时，请在原私有工作区使用，不将公开版覆盖原工作区。
- Word/PDF/图片发布前分别检查正文、作者和最后修改人、批注、修订（包括删除文字）、文档属性、内嵌对象、自定义 XML、外部链接及图片内容。无法确认授权便不发布。

## 2. 审核后提交
`public-allowlist.json` 是此次快照的逐文件清单和 SHA-256 哈希；不以通配符授权新文件。先审查变更，只有确认可公开的新文件或新内容才手工更新对应清单及哈希。不得添加私有资料，也不得把生成目录整体加入。
- `git add -- <reviewed-paths>`（小范围、明确路径）
- `git diff --cached --stat` 与 `git diff --cached --name-status`
- `node tools/public-release-guard.mjs`（扫描暂存区完整树及实际 blob，不依赖工作区中的隐藏状态）
- 只在公开克隆中配置 `git config core.hooksPath .githooks`。提交和推送前自动调用检查；必要时确保两 hook 文件可执行。
- Git hooks 可被跳过，清单也可以被人修改，不能取代人工发布审核及仓库权限。不得把私人文件简单地设置成 skip-worktree 或 assume-unchanged。已跟踪文件不受 .gitignore 保护。

## 3. 已有公开历史
新提交或新公开快照不能撤回已发布历史、克隆、副本或缓存。若经所有者确认已发布资料不适合公开，先评估临时收紧可见性，再在保留授权私有副本、通知相关人员后由仓库所有者制定历史清理计划。不得在没有明确批准时 force-push、删除仓库、重写历史或改变可见性。相关官方说明：
[Git update-index](https://git-scm.com/docs/git-update-index#_notes)；[GitHub sensitive data removal](https://docs.github.com/en/authentication/keeping-your-account-and-data-secure/removing-sensitive-data-from-a-repository)。

## 4. 安全测试
在独立临时仓库中验证：正常快照通过；更改但未批准的文件、强制暂存的真实案件、原配置路径被拒绝；推送前检查每个新提交，阻止在中间提交夹带文件又在末尾删除的情况。
