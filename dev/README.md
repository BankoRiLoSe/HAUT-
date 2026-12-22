# HAUT 课设报告小助手 · 开发入门

保留当前 VS Code 窗口，打开“终端 → 新建终端”，确认当前位置是包含 dev、references、haut-skill-test 的项目根目录。使用 PowerShell。已经打开 dev 目录时，把下列命令中的 `.\dev\` 换成 `.\`。

## 先跑一次

```powershell
.\dev\run.cmd demo
```

看到“可改段号”后输入 `2 4`，按回车。核对范围后输入 `y`。第 2、4 段应变为小四（12 磅），第 3 段保持五号（10.5 磅）。结果在 dev/out 下，每次新建一个文件。第一问直接回车或第二问输入 n 都会取消。

第 2 和第 3 段共用同一正文样式。第 4 段手动设置了字号，且开头的“教务人员”加粗。用 Word 打开副本，检查第 3 段有没有跟着变、第 4 段加粗有没有丢。演示输入在 haut-report-assistant/assets/demo.docx。

启动器优先使用运行中的 WorkBuddy 自带的 Python，再查找本机 D 盘安装目录及系统 Python。无需 pip。若自动发现失败，可把环境变量 HAUT_PYTHON 设置成 Python 3.10 或更高版本的解释器完整路径。启动器只供本地开发，学生端由 WorkBuddy 运行技能内脚本。

## 第一次改动建议

1. 打开 haut-report-assistant/references/demo.json，把 size_pt 从 12 改为 14，保存。
2. 再运行 demo。同样输入 2 4，观察第 2、4 段变成四号，第 3 段保持原样。完成练习后将数值改回 12。
3. 在 haut-report-assistant/SKILL.md 里修改提问方式。终端演示只验证脚本，修改对话后需在 WorkBuddy 中测试。每轮重新导入前先确认演示规则没有被当成正式规范。

## 开发与运行分工

| 文件 | 作用 |
| --- | --- |
| 项目根目录的 AGENTS.md | 供 Codex 阅读的开发约定 |
| haut-report-assistant/SKILL.md | 交给 WorkBuddy 的运行步骤，如什么时候问、什么时候停 |
| haut-report-assistant/references/demo.json | 样例规则与来源，size_pt 单位为磅 |
| haut-report-assistant/scripts/report.py | check 读取和比对，apply 复核选择、写入、检查副本 |
| tests/test_report.py | 验证选择范围、拒绝覆盖、过期检查和规则输入 |
| tools.py 与 run.cmd | 开发时的演示、测试、打包入口 |

## 测试与导入

```powershell
.\dev\run.cmd test
.\dev\run.cmd pack
```

pack 会先运行测试，随后重新生成 dev/dist/haut-report-assistant.zip。压缩包根目录包含 SKILL.md。新增运行时文件后记得更新 tools.py 中的 FILES。不要把整个开发目录交给学生。

在 WorkBuddy 中通过“添加技能 → 上传技能”导入生成的包。新建任务，发送“演示 HAUT 报告审查”。确认出现选择后，试一次取消，再试一次只改第 2、4 段。核对副本与本地演示是否一致。早期的 haut-skill-test 是另一个独立的自测技能。

## 当前边界与迭代建议

0.1 只处理主文档中使用默认段落样式、能判明字号的简单文字。候选段落仍需用户确认。混合字号、标题样式、编号、链接、复杂对象等会跳过。表格、文本框和页眉页脚不参与检查。逐项写入时局部覆盖字号，不更改共用样式。完整 DOCX 的屏幕与打印效果还要在 Word 中核对。

正式规则未内置。优先在一门课的脱敏样例上核对正文与标题范围，然后加首行缩进、行距、中英文字体。每次新增一项都写一个保留其他属性的测试。再接入 Word 和 PDF 的规则提取、来源标注、冲突确认及版面复查。

## 逐项确认版验收

运行 .\dev\run.cmd pack，导入 dev/dist/haut-report-assistant.zip。关闭旧会话，在新会话中确认技能首页出现“逐项确认版”，报告脚本帮助包含 review 和 plan。旧的 demo 演示不代替这轮测试。

用同段同时存在字号、行距差异的合成报告和带证据的教师要求进行测试。先只看检查结果；PDF 规则确认前不可选。回复“修改一下吧，生成修改后的副本”，此时应停在范围选择。选“只改字号”，应列出保留的行距和输出名称。第一次取消，核实没有修改副本。第二次重新选择并确认，比较原件、副本和计划，确认只有字号变化。要求插入心得体会时只给手工说明。检查任务目录无临时改稿脚本。使用 .doc 时区分读取用的工作底稿和最终副本。记录宿主版本、模型、是否弹窗及两轮回复；没有实际执行就标为未验证。
