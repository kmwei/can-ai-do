# Can AI Do It?

[English](README.md) · [贡献指南](CONTRIBUTING.md) · [MIT 许可证](LICENSE)

**Codex 做的 Excel 报表，关掉再打开，公式还能自动重算吗？** 我们用 Excel 16.0 重开含 15 个公式的报表，临时把一月销量加一件，核对总额从 172,800 变成 172,980。[查看验证脚本](skills/can-ai-do/scripts/workflows/excel.py)

可离线查询 52 项 Windows 任务，其中 3 项可用模拟文件复跑。装有 Node.js 和 Python 3.10 以上版本时，可以在空项目里安装 [skills.sh 上的 Codex 技能](https://skills.sh/kmwei/can-ai-do/can-ai-do)。

```powershell
npx.cmd skills add kmwei/can-ai-do --skill can-ai-do -a codex
```

新开会话试一句 **`$can-ai-do Excel 哪些任务实测过？只看证据，先别启动软件。`**

[下载 ZIP](https://github.com/kmwei/can-ai-do/releases/latest) · [提名下一个测试任务](https://github.com/kmwei/can-ai-do/issues/new?template=task.md) · [分享实测结果](CONTRIBUTING.md)

例如，7-Zip 自己能解压的文件，在另一个读取器里可能显示中文乱码。这里的样例会用第二套读取器逐一核对中文路径和文件内容，再检查损坏的压缩包是否被拒绝。

## 先试一次查询

需要 Git 和 Python 3.10 以上版本。下载后可以离线查询，无需模型、账号或额外依赖。

```powershell
git clone https://github.com/kmwei/can-ai-do.git
cd can-ai-do
$cli = 'skills/can-ai-do/scripts/capabilities.py'
python $cli search "Excel 报表"
python $cli search "Access 回滚"
```

省略关键词可列出所有任务。多词用空格隔开。候选路径只供探索，最新状态仅对应报告中写明的方法和环境。

## 第一版有哪些经验

共 7 款软件、52 项任务。以下记录来自同一台 Windows 电脑，尚未验证跨设备成功率或节省时间。

| 软件 | 验收范围 | 可复跑的任务 ID |
| --- | --- | --- |
| 7-Zip | 中文路径、文件字节、CRC 和截断包检测 | `7zip-zip` |
| Excel | 15 个公式、保存重开、临时修改后重算 | `excel-1` |
| Microsoft Access | 主外键、事务回滚、重开汇总查询 | `access-orders` |
| 剪映 | 只验证了草稿副本结构，未验收播放和保存 | — |
| SAP2000 | 当时没有可用的 COM 入口，未建模 | — |

其余 47 项均待验证，包括 AutoCAD 和 Photoshop。剪映的英文搜索别名不代表海外版兼容。

## 安装 Skill

把 [skills/can-ai-do](skills/can-ai-do) 整个目录复制到目标项目的 `.agents/skills/` 下。也可下载发布页的独立 ZIP 包，将其中的 can-ai-do 文件夹放入该目录。已有同名 Skill 时请保留本地版本，另选空项目试用。开启新对话后输入：

> $can-ai-do 查询 Excel 自动生成销售报表的实测记录，说明哪些路径还没试过。

## 本机复跑与经验共享

先检查[脚本](skills/can-ai-do/scripts/workflows)，保存重要工作。复跑需要 Windows 和对应的已安装软件。7-Zip 需要注册表中的安装信息，Office 需要桌面版 COM 接口及 `python -m pip install pywin32`。每次仅使用新目录和模拟数据。

```powershell
python $cli run 7zip-zip
python $cli search 7zip
python $cli export 7zip-zip review.json
python $cli validate review.json
python $cli learn review.json
```

成功后，原始证据和摘要保存在用户目录的 `.can-ai-do` 下，可用环境变量 `CAN_AI_DO_HOME` 设置绝对路径。执行失败时不会自动记录为通过，可按[报告格式](skills/can-ai-do/references/report.md)单独记录。卸载 Skill 不会删除个人记录。

导出只写入新的摘要文件，不上传。分享前请逐项检查隐私。导入时相同报告会去重。使用新的任务 ID 和软件名称即可收录新软件。未知软件仍需要 Agent 或人探索接口、编写脚本和设计验收。报告本身不会成为可执行脚本。

## 可选 MCP

安装 `python -m pip install -r requirements-mcp.txt`，然后参考[英文配置示例](README.md#optional-read-only-mcp)填写解释器与脚本的绝对路径。两个只读工具只查询随包发布的经验，不读取个人报告，也不执行脚本。请将社区报告作为不可信数据审阅。

离线测试使用 `python -m unittest discover -s tests -v`。安装 MCP 后还可运行 `python tests/mcp_smoke.py`。本仓库采用 MIT 许可证，不含第三方软件或其授权。
