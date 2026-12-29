# Contribute one reproducible task / 贡献可复现的任务

1. Search for an existing task ID. Read the [report format](skills/can-ai-do/references/report.md). A new ID can add an app. Keep IDs stable across versions.
2. Use synthetic inputs. Define acceptance before running. Include failures and partial results. Explain the version, exact method and observed output.
3. Export one local report or copy a bundled example. Remove usernames, files, paths, secrets, account IDs and customer material. Keep raw evidence private. Never include installers, proprietary samples or application binaries.
4. Validate with `python skills/can-ai-do/scripts/capabilities.py validate report.json`. Add the reviewed object under `skills/can-ai-do/reports/` with a unique filename. Run `python -m unittest discover -s tests -v`.
5. Open a pull request with a short reproduction guide. Flag anything untested. Submit executable fixtures separately for code review. Do not run contributor commands or private-data tests in CI.

请先查任务 ID，使用模拟数据并写清验收标准、版本、失败情况和实际结果。每次只提交脱敏的 JSON 摘要，使用独立文件名，避免覆盖旧记录。运行上述校验和测试后提交 PR。执行脚本另行审核。不要提交个人路径、真实工程、账户信息、授权文件或安装包。

Only contribute work you may share under the repository's MIT license.
