# HAUT 软件专业课设报告小助手 · 讨论与开发记录

按时间顺序追加。接续时从末尾读起，同一事项以最新明确决定为准。下列首批条目是 2026-12-21 对此前讨论的回填，按主题整理。操作命令见同目录 README.md。

## 2026-12-21 · 01 目标与使用流程

- **已确认**　面向河南工业大学软件工程专业的 WorkBuddy 课设报告小助手。第一阶段聚焦报告格式，学生需要看到规范依据、当前位置、实际值和建议值，并自主决定是否修改。暂不评价论文内容或代写正文。
- **目标流程**　读取课程规范及学生报告 → 找出规范歧义并确认 → 只读检查 → 分组展示差异，可逐处选择或保留 → 确认后生成副本 → 复查并报告未处理项。保留原件和未选项。
- **资料**　已讨论 Java 编程基础模板（20250602）、面向对象编程模板（含任务书）、目录/心得体会/参考文献补充 PDF（20251225）、毕设基本字体字号 PDF，以及格式汇总表和任务书截图。来自不同课程或年份的要求不能自动合并成一份校级标准。
- **已认可的方向**　允许在单独展示前后差异并获得确认后做文本形式规范化，如标题编号间隔。保留代码内部空白、标点和正文含义。可维护经教师确认的共性规范，逐步扩展。当前尚无正式规则集。

## 2026-12-21 · 02 WorkBuddy 验证与技术选型

- **已验证**　独立自测技能 haut-skill-test 在 WorkBuddy 5.13.2 中完成两轮原生选择。只改字号后，样例正文由 10.5 磅变为 12 磅，缩进仍为 0，解包比对仅该字号字段变化。图片字母识别正确。PDF 阅读组件报 127，备用办法读出该样例文本，尚未验证 PDF 页面视觉解析。
- **选型依据**　同一份合成样例中，thesis-format-fixer 改共享样式后漏掉手动字号，paper_format_agent 改写了页眉，word-format-checker 的核心脚本未改普通正文字号。三个仓库仅供参考，位于项目根目录 references/。
- **开发方案**　WorkBuddy 负责理解与交互，Python 标准库负责 DOCX 的局部操作和复查。不要通过修改全局样式实现逐段修复。技能源码在 dev/haut-report-assistant/，测试和打包工具在 dev/。

## 2026-12-21 · 03 v0.1 实现基线

- **已实现**　scripts/report.py 支持 check 和 apply。规则输入只有 source、size_pt。只处理主文档中的简单默认正文候选，按段号修改字号，校验文档及规则版本，拒绝覆盖文件。标题、复杂文字等跳过，表格、文本框、页眉页脚不在检查范围。
- **已验证**　本地 5 项测试通过，含三段正文的 8 种选择组合。压缩包解压后独立执行，选择第 2、4 段时第 3 段保持不变，局部加粗保留。运行入口为项目根目录下的 `.\dev\run.cmd test`、`.\dev\run.cmd demo`、`.\dev\run.cmd pack`。
- **未验证**　早期兼容性自测与 v0.1 正式原型是两份技能。后者仍需在 WorkBuddy 中验证选择、取消和复查，并在 Word 中核对页面显示。

## 2026-12-21 · 04 v0.2 规则设计方向

- **讨论框架**　Object 表示设置对象，Format 表示字体、段落等属性，Constraint 表示位置、编号、分页等额外要求。LLM 按对象字典提取候选规则，程序校验，歧义交给用户。规则、文档实际值、差异和用户决定分开管理。这是设计草案，尚未接入 v0.1。
- **待核对的原则**　未指定的属性保留原样，明确“不加粗”与未规定加粗分开表示。表格中的短横线含义需要核实。保留来源证据，避免把模板示例或视觉推断写成教师明文要求。
- **曾讨论的备选方案**　按区域嵌套对象、对象组、继承和通用选择器。对象组织方式以第 05 条的用户决定为准。

## 2026-12-21 · 05 对象独立、扁平化

- **用户已确认**　保留 HAUT 常用对象的标准名称，按设置对象平铺。正文、代码、表格各自独立，例如 `body`、`code`、`table`。不按区域继续嵌套，不用 `body.code` 之类的路径，取消对象组。共性可以体现为相同的属性值，当前不引入继承或复杂选择器。此决定取代前一轮的分层和分组提案。
- **当前提案**　每个对象包含 `format` 与 `constraints`。下表是上一轮提出的 44 个候选标识符，尚未逐项定稿。按行排版仅便于阅读，所有标识符平级。

| 序号 | 中文名称与候选标识符 |
| --- | --- |
| 01–04 | 一级至四级标题 `heading_1`、`heading_2`、`heading_3`、`heading_4` |
| 05–08 | 正文 `body`、代码 `code`、编号列表 `numbered_list`、无序列表 `bulleted_list` |
| 09–14 | 图片 `figure`、图题 `figure_caption`、表格 `table`、表题 `table_caption`、表格中文字 `table_text`、公式 `equation` |
| 15–19 | 封面标题 `cover_title`、封面题目 `cover_topic`、其他封面信息 `cover_info`、任务书标题 `task_title`、任务书填写内容 `task_content` |
| 20–21 | 目录标题 `toc_title`、目录正文 `toc_body` |
| 22–27 | 中文摘要标题 `abstract_title`、中文摘要正文 `abstract_body`、中文关键词 `keywords`、英文摘要标题 `abstract_en_title`、英文摘要正文 `abstract_en_body`、英文关键词 `keywords_en` |
| 28–33 | 结论标题 `conclusion_title`、结论正文 `conclusion_body`、总结标题 `summary_title`、总结正文 `summary_body`、心得体会标题 `reflection_title`、心得体会正文 `reflection_body` |
| 34–39 | 参考文献标题 `references_title`、参考文献正文 `references_body`、致谢标题 `acknowledgement_title`、致谢正文 `acknowledgement_body`、附录标题 `appendix_title`、附录正文 `appendix_body` |
| 40–44 | 页眉 `header`、页脚 `footer`、页码 `page_number`、页面设置 `page`、全文 `document` |

- **待定**　表格里的代码适用哪些文字规则、任务书中引导段与列表如何局部指定、目录层级如何表示，仍需结合样例讨论。尚未确定规则冲突优先级。
- **下轮从这里开始**　讨论 Format。先列中文字体、英文字体、字号、加粗、颜色，再列对齐、各类缩进、行距和段前段后间距。逐项确定字段名、类型、单位、取值及缺省行为，再讨论 Constraint。先对齐设计，再改运行时代码。

## 2026-12-21 · 06 记录方式

- **用户已确认**　每轮项目讨论有进展就同步到 dev，以追加方式保留历史。项目根目录 AGENTS.md 已加入接续和记录约定。
- **下一步**　沿用第 05 条的扁平独立对象方向，继续讨论 Format。本轮只建立记录，不改变技能行为。

## 2026-12-21 · 07 按对象讨论属性与约束

- **讨论方法提案**　用户提出逐个对象梳理。建议每次先界定识别范围，再并列列出可设置的格式属性、需检查的约束和处理方式。保留平级对象。相同属性沿用相同字段名和单位，各对象单独取值，不引入对象组或继承。
- **区分能力与要求**　对象可支持的属性和约束是一份候选清单。课程实际启用哪些项目，应按本次材料和人工确认决定。未提及不自动设为零或否。
- **首例候选**　一级标题 heading_1。正文中的章标题和目录同名条目分开。字体、字号、加粗、颜色、对齐、缩进、行距和段前段后属于属性。编号连续性、编号与标题间隔、标题是否孤悬页末可作为约束。区分可直接检查的属性、涉及文本字符的更改和需要渲染的检查。这些尚未定稿或实现。
- **下一步**　先讨论一级标题的属性、单位和约束，再逐个核对其余对象的差异。本轮未改运行代码。


## 2026-12-21 · 08 对象内部的层级与文件分工

- **用户提出**　希望在每个对象下面直接看到该对象的格式与约束，询问拆成三个文件的用途。
- **澄清**　对象之间独立平级与对象内部嵌套并不冲突。原先三个字典的设想用于开发时复用字段定义、约定类型和单位。单靠三份清单还需额外描述每个对象能用哪些字段。
- **简化建议，待确认**　先用一份课程规则 JSON，顶层是 heading_1、body、code 等平级键，各自包含 format 和 constraints。开发时按对象列出允许的属性与约束，后续如有必要再用一个 JSON Schema 统一校验。未明确的要求不填默认值。暂不拆三个字典。本轮未修改技能或规则文件。

## 2026-12-21 · 09 JSON Schema 入门示例

- **讨论**　以 heading_1 为例，课程 JSON 记录具体值，Schema 规定结构、字段类型、必填项和合法范围。对象下保留 format 和 constraints，属性按教师明确要求填，未提及的属性省略。
- **演示验证**　用 PowerShell Test-Json 对内存中的 Draft 2020-12 示例运行 9 个用例。拒绝字符串字号、非布尔加粗、零字号、拼错的字段及缺失的必填容器。15 和 16 均为合法正数，是否提取正确还要对照原文。示例为教学方便要求出现 heading_1，完整规范不应强制每份材料包含所有对象。
- **待定**　是否要求出现的每个对象都带两个子对象，未提及的部分用空对象表示。本轮未新增正式 Schema 或运行时依赖。

## 2026-12-21 · 10 JSON Schema 的适用范围

- **澄清**　Agent Skills 标准只要求技能目录中有符合规范的 SKILL.md。普通 JSON 与 JSON Schema 都是按需选用。当前自测技能和 v0.1 原型都未依赖 JSON Schema，v0.1 由 Python 的 get_rules 直接校验课程规则。
- **建议，待确认**　继续按对象讨论格式和约束，先用示例 JSON 表达。字段较多或需要多个工具共用校验规则时，再评估正式 Schema 与校验器的维护成本。本轮未改实现。

## 2026-12-21 · 11 采用自然语言逐对象讨论，一级标题草案

- **用户方向**　用自然语言逐个对象说明属性与约束的名称、含义。本轮先整理一级标题，不要求先写 JSON Schema。
- **草稿位置**　dev/haut-report-assistant/references/format-guide.md。一级标题 heading_1 包含识别范围、18 个候选格式属性、9 个候选约束和一条按教师截图提取的示例。中英文标识及取舍待讨论。清单只定义可以描述什么，课程未规定的项目不作为判错依据。
- **区分**　Word 开关属于可读取的属性，最终分页效果属于需要渲染核实的约束。章号与标题的间隔独立于字符间距。更改实际空格、编号、标点需另行确认。
- **进度**　已核对字段唯一性，未接入运行时、打包清单或修改 v0.1。接下来先确定一级标题首版保留哪些项目，再核对二、三级标题的差异。


## 2026-12-21 · 12 遍历课程模板，按独立对象扩充格式指南

- **用户要求**　以收集的历次课设模板和原有材料为依据，尽量完整提取每个对象的格式与约束，写入现有自然语言指南。
- **实际完成**　递归清点 17 个文件，7 个 PDF 共 11 页、3 个 DOCX、7 个旧版 DOC。操作系统副本与原件哈希一致，共 16 份不同内容。逐页核对 PDF，读取 DOCX 正文、表格、样式、分节、域、13 条批注及格式示意图。旧版 DOC 从二进制记录提取文字，抽查样式、字符、段落和节属性。原始模板未修改，未逐页重排 Word。
- **指南草案**　更新 dev/haut-report-assistant/references/format-guide.md，保留 01–44 的既有标识，增列 45–55 封面标签、任务书表单、任务书栏名、审核签字区、空行、图表引用、模板说明与占位符、表头、插图内文字、图下注释、表下注释。新增对象为提案。各对象独立，使用共同字段名，按课程记录明文、建议、观察、歧义和预留。模板没有依据的数值不补默认。
- **关键发现**　面向对象任务书中，引言和末段首行 1 字符，编号项整段左缩进 2 字符，相邻任务要求另查。目录字号、上下空行、二级标题段距、表内文字、图号、代码容器、模板颜色与文后章节在不同课程间有差异。保留每条依据及适用范围，需排版的检查单独验证。
- **验证与边界**　核查来源索引、55 个对象编号和标识唯一性、原有 44 个标识、属性与约束完整性及表格列数。项目现有 5 项回归测试通过。此次仅更新指南和本记录，未改变 v0.1 执行逻辑与打包清单。下一步可先确认对象边界与字段取舍，再用两份互有差异的课程材料做规则提取和逐项交互测试。


## 2026-12-21 · 13 任务书局部差异和 DOCX 读取方式

- **用户讨论**　考虑暂缓处理同一栏的细微排版差异，询问能否直接查看 Word 压缩包中的 XML。尚未确定删减范围。
- **核实**　v0.1 已用 ZipFile 直接读取 DOCX 的 word/document.xml 与 word/styles.xml，当前只检查主文档简单正文候选的字号。只读核对 Java 模板任务书，¶42 引言 firstLineChars=200，¶43 编号项 leftChars=200，分别为首行 2 字符和整段左缩进 2 字符。旧版二进制 DOC 改后缀不能转为 DOCX。
- **建议，待确认**　保留指南中的细节。下一版优先做有明确依据的高频格式。任务书同栏不同缩进先保留原样，仅在有明文或明显异常时提示复核，不为此细分更多对象或默认批量修改。模板实际设置与课程要求分别取证。本轮仅追加讨论记录，未改运行代码或规则。


## 2026-12-21 · 14 教师明文与模板示范的两种提取方式

- **用户提出**　区分以自然语言写出的规范与由格式示例体现的要求。两者都需识别适用对象，再按预定义的格式和约束整理。
- **分工建议，待确认**　针对 DOCX，Python 先按位置编号提取段落文字、上下文、样式和局部格式，可按需查编号、表格、节等部件。LLM 结合上下文识别对象、区分教师明文与示范，判断哪些属性适用。明文直接规范化，示范按位置取实测值，并保留来源、适用范围和证据性质。出现冲突时逐属性展示，确认后再采用。只有示范且用途不明的先列为候选，不从单一样例推导普遍约束。
- **只读核对**　数据结构 ¶88 的旁注明确加粗，标题首段文字的 w:b 明确为 0。Java ¶97 的说明文字本身是 12 磅、固定 18 磅，描述的一级标题却是小三、1.5 倍。¶42 和 ¶43 分别为首行 2 字符与左缩进 2 字符。版面结果仍需渲染验证。未变更原型或模板。


## 2026-12-22 · 15 v0.2 实现完成（DOCX 多部件解析、规则引擎与 P0/P1 检查修改）

- **业务路径迁移与工作台对齐**　按用户确认将 `D:\vscode_dev\HAUT软件专业课设报告小助手` 作为唯一业务代码目录，并在工作台 `openspec/changes/v02-docx-parser-and-rules/` 下完成探索、提案、两轮设计审查与开发实施（功能分支 `feature/20261221-report-format`，执行模式先 `strict` 完成 Task 1 与 Task 2，后经用户确认切换 `turbo` 完成 Task 3 至 Task 7）。
- **已实现能力**　全部基于 Python 3.10+ 标准库，无第三方依赖：
  - `scripts/docx_reader.py`：只读解析主文档（含表格、文本框、图片、域代码、分节与分页标记）、样式、自动编号、批注与页眉页脚（暂不含脚注尾注）；通过 `expat` 预检拦截 UTF-16/UTF-32 等编码的 DTD 声明；`rStyle` 不再用 `docDefaults` 覆盖段落样式；支持 `p:<n>`/`t:<ti>/r:<ri>/c:<ci>/p:<pi>`/`tbx:<bi>/p:<pi>`/`hdr:<si>/p:<pi>`/`ftr:<si>/p:<pi>` 五类稳定编号、`effective`/`direct_keys`/`mixed` 分离、表头 `gridSpan` 展开与精简跨容器线索；规范模式不截断、报告模式 400 字截断、超过 20000 字符按章节与表格边界切块且不拆表并保留 3 段重叠；旧版 `.doc` 仅在 Windows 检测到 Microsoft Word 时禁用宏（`$word.AutomationSecurity = 3`）静默转临时 `.docx` 并在系统临时目录内清理。
  - `scripts/rules.py`：内置与 `references/format-guide.md` 全部 55 个对象标题一致的 `OBJECT_CATALOG`，互斥分为 15 个可修改核心对象、2 个只读保护对象（`header`/`footer`）和 38 个仅识别标注对象；顶层固定为 `objects`/`evidences`/`conflicts`（无 `pending` 字段）；严格区分未规定、明确关闭与歧义待确认；实现教师自然语言明文（`explicit`）优先于自身底层格式（`implicit`）并保留被覆盖记录；兼容 `v0.1` 的 `demo.json`。
  - `scripts/report.py`：完整保留 `v0.1` 的 `get_rules`/`inspect`/`apply` 与未修改的 `dev/tests/test_report.py` 5 项测试；新增 `values_match`、`check_v2`、`apply_v2` 与命令行 `v0.1`/`v0.2` 自动路由（`--targets` 为 `{node_id: object_id}`）；支持 12 项 P0 核心属性容差检查与局部修改、P1 分页开关/连续空行/编号间隔/目录对应/图题表题顺序检查；11 类结构空段标记 `protected_blank` 拒删；真实渲染约束统一标记 `needs_render_review`；删除普通空段后按存活序列逐项复查；字节级校验所有 `word/header*.xml`、`word/footer*.xml` 与 `word/styles.xml` 未变更。
  - `dev/tools.py` 与 `SKILL.md`：更新打包清单 `FILES` 为 7 个运行文件（纳入完整 `references/format-guide.md` 与新增脚本），新增 `dev/tests/test_tools.py`；更新 `SKILL.md` 说明按需读取 `format-guide.md`、`.doc`/PDF 边界与 `needs_render_review` 反馈。
- **验证与待办**　待本轮 `turbo` 收口执行统一集中审查（`Batch Review`）与全量验证（`.\dev\run.cmd test`、`.\dev\run.cmd pack`）；交付后仍需在 WorkBuddy 5.13.2 中实机验证多轮交互、取消、PDF 视觉解析及 Word 打开副本核对。


## 2026-12-22 · 16 DOCX 解析器优化与安全定位写回（对象遍历、双视图与副本复查）

- **目标与分支**　针对真实 Word 文档中正文与表格包裹在内容控件、自定义命名页脚漏读及读/写位置映射漂移等问题，在工作台 `openspec/changes/docx-parser-optimization/` 下按 `turbo` 模式于功能分支 `feature/20261222-docx-parser`（基于 `8dbf921`）完成全部 7 项任务与独立集中审查。
- **已实现能力**　保持 Python 3.10+ 标准库与 7 文件打包清单不变：
  - `scripts/docx_reader.py`：提供共享遍历 `iter_document_nodes(root)`，按存储顺序展开内容控件、`AlternateContent` 有效分支与插入修订，保留嵌套表格父表标识与行列跨度，宿主段落不重复拼接文本框文字；按节关系安全解析自定义命名页眉页脚（支持 default/first/even 继承、忽略孤立部件、拒绝外部及越界路径），新增脚注/尾注/批注独立作用域关联并排除分隔符；保留文字片段 `runs` 的 `raw`/`effective`/`direct_keys`/`sources` 与主题字体/颜色解析；提供 `read`（`--view compact`，有效格式去重计数、报告 100 字预览）与 `read_detail`（`--view detail --ids ...`，去重保序返回全文及来源），同时完整保留旧入口 `read_docx` 五键视图、400 字预览与分块能力；独立走查输出 `success`/`partial`/`failed` 三态与 0/2/1 退出码。
  - `scripts/report.py` 与 `SKILL.md`：`_map_document_paragraphs` 与 `_collect_body_sequence` 复用 `docx_reader.iter_document_nodes`，消除跨容器定位漂移；`_compute_v2_revision` 绑定 `LOCATOR_VERSION` 拒绝旧令牌；写回同步清理冲突的主题字体与主题颜色属性，不改 `word/styles.xml`；透传 `status`/`warnings`，`failed` 或无安全目标拒写，`partial` 混选仅改安全项并报告跳过原因；临时内存副本逐字节校验全部非主文档部件（含自定义页脚与未知部件）、主文档未知元素与删除空段后的存活顺序，通过后独占写入新文件。
  - 测试套件：新增 `dev/tests/test_docx_objects.py`（29 项用例覆盖 Traversal/Parts/Runs/Views/Status），扩展 `dev/tests/test_report_v2.py`（5 项跨容器定位、旧令牌、部分成功、存活顺序与篡改复查用例）与 `dev/tests/test_tools.py`（5 项不同工作目录解包读取、非法编号、旧入口与 7 文件清单核验用例）。
- **实际验证**　`python3 -m compileall -q dev/haut-report-assistant/scripts dev/tests` 退出 0；`python3 dev/tools.py pack` 全量运行 80 项单元测试全部通过（`Ran 80 tests in 3.139s - OK`）且 7 文件 zip 清单与 CRC 校验通过；`printf '\n' | python3 dev/tools.py demo` 正常展示并取消退出（退出 0）；独立审查子代理集中审查全部维度通过（0 Critical/Important/DESIGN_ISSUE）。
- **未验证项**　尚未在 WorkBuddy 客户端中实机验证 `--view compact` / `--view detail` 协作流程、取消与多轮交互，尚未在 Microsoft Word / WPS 中打开修改后的真实复杂文档核对视觉排版与渲染效果，且未在 Windows 环境实测 `.doc` 自动调用 Word COM 转换路径。


## 2026-12-22 · 17 拆分对外读取入口为 `read.py` 与 `read_detail.py`

- **用户已确认**　不需要保留旧版 `docx_reader.py` 的对外命令行入口与 400 字旧预览视图，直接拆分为两个独立的对外读取脚本，同时保留公共底层解析库以降低耦合、避免重复实现。
- **已实现改动**　
  - `scripts/docx_reader.py`：收束为纯粹的底层共享 DOCX/DOC 解析核心库（提供 `iter_document_nodes`、`read_docx`、`iter_parsed_objects`、`build_view_meta`、`build_failure`、`open_docx_path`、`emit_json` 等），移除对外 `read` / `read_detail` 视图投影与旧版命令行 `main()` 入口。
  - `scripts/read.py`：独立简单读取工具，提供 `read(path, mode="report")` 与命令行入口 `python "scripts/read.py" "报告.docx" [--mode report|spec]`（报告模式 100 字预览、有效格式去重计数；规范模式保留全文）。
  - `scripts/read_detail.py`：独立精确读取工具，提供 `read_detail(path, ids)` 与命令行入口 `python "scripts/read_detail.py" "报告.docx" --ids "p:1,..."`（去重保序返回完整原文、逐片段格式来源与修订明细）。
  - `dev/tools.py`、`SKILL.md` 与测试：打包清单由 7 个文件扩展为 9 个文件（纳入 `scripts/read.py`、`scripts/read_detail.py`）；更新 `SKILL.md` 及 `test_docx_objects.py`、`test_docx_reader.py`、`test_tools.py` 全部切至两个独立工具入口。
- **实际验证**　`python3 -m compileall -q dev/haut-report-assistant/scripts dev/tests` 退出 0；`python3 dev/tools.py pack` 全量 80 项单元测试全部通过（`Ran 80 tests in 3.424s - OK`），9 文件压缩包清单与 CRC 复查通过；`printf '\n' | python3 dev/tools.py demo` 退出 0。
- **未验证项**　仍待在 WorkBuddy 客户端实机验证 `scripts/read.py` / `scripts/read_detail.py` 交互协作流程、在 Word / WPS 中核对副本视觉排版，以及在 Windows 环境实测 `.doc` 自动转换路径。


## 2026-12-22 · 18 修复分节类型覆盖与 `read.py` 默认字段瘦身

- **问题发现与改动**　在只读实测大型真实样本时发现 `docx_reader.iter_parsed_objects` 中分节字典的 `type`（如 `nextPage`）覆盖了对象类型 `type: "section"`，并观察到 `read.py` 输出中有大量主文档默认位置和常态布尔/空数组重复字段。现已修复分节对象固定输出 `type: "section"` 并将分节符类型保留在 `section_type` 中；同时优化 `read.py` 仅在非默认时输出 `location`、`truncated`/`total_chars`、`writable: false`、`flags` 及不重复 `style_name`，并在 `SKILL.md` 说明缺省约定，在 `test_docx_objects.py` 补充 `test_section_type_not_overwritten` 回归测试。
- **实际验证**　`python3 -m compileall -q dev/haut-report-assistant/scripts dev/tests`、`python3 dev/tools.py pack`（含当前工作区全部 88 项单元测试及 9 文件压缩包清单/CRC 核验）与 `printf '\n' | python3 dev/tools.py demo` 均退出 0；真实大文档（940 段 / 47 表 / 44 图）只读核验 `summary.counts` 准确显示 `section: 1`，`read.py` 输出体积由 `427,509 B` 压降至 `247,277 B`（估算 token 由约 12.7 万降至约 7.5 万）。


## 2026-12-22 · 19 格式配置模板化与配置驱动检查（format-template）

- **目标与分支**　针对教师仅提供一份 Word 模板、原有长指南易导致漏项与误用他课样例的问题，在工作台 `openspec/changes/format-template/` 下按 `turbo` 模式于当前分支 `feature/20261222-docx-parser` 完成全部 5 项实施任务、两轮独立集中审查与统一验证，完整保留 `docx-parser-optimization` 基线能力。
- **已实现能力**　仍仅依赖 Python 3.10+ 标准库：
  - `references/format-template.json` 与 `references/AGENTS.md`：交付 55 类平级对象全 `null` 空白模板（不含课程预填值，包含 `body.format.size_pt`、`toc_body.constraints.toc_entry`、`document.constraints.extra_blank_lines`）与简短填写说明（含复制、证据、冲突、扩展、旧配置补证与直接使用指引）；更新 `SKILL.md` 引导优先阅读填写说明、复制空表并按需局部查阅 `format-guide.md`。
  - `scripts/rules.py`：`_validate_v2_doc` 与 `load_rules` 接受空白模板、空分组、`null`、合法零值、布尔 `false` 与自由扩展对象/属性，同时严格校验已知字段类型与单位（带路径报错）、拒绝重复证据 ID 与悬空/自引用，保持 `OBJECT_CATALOG`/`FORMAT_KEYS`/`CONSTRAINT_KEYS` 与 `resolve_rules` 保护不变；新增 `prepare_rules(doc)`，分离原始表与生效规则集，仅对已知目标且有完整来源/定位的证据批量调用一次 `resolve_rules`，按路径合并冲突并阻断手填绕过，严格区分布尔与数字并输出缺证、缺定位、值不符、冲突与未知扩展诊断。
  - `scripts/report.py`：`check_v2` 统一消费 `rules.prepare_rules`，取消题注位置、目录对应、连续空段与关闭渲染约束的默认检查，显式透传 `rule_diagnostics`/`unchecked_rules`/`skipped`，无生效规则时不报整篇通过；`apply_v2` 写入令牌绑定原始校验规则与生效规则集，11 类受保护空段及页眉页脚/`styles.xml` 写入保护独立于规则开关始终生效。
  - `dev/tools.py` 与测试：发布白名单由 9 项扩充为 11 项（新增 `references/AGENTS.md` 与 `references/format-template.json`），增加缺失资源预检；新增 `dev/tests/test_format_template.py`，扩充 `test_rules.py`、`test_report_v2.py` 与 `test_tools.py` 端到端解包填表测试。
- **实际验证**　`python3 -m compileall -q dev/haut-report-assistant/scripts dev/tests dev/tools.py`、`python3 dev/tools.py test`（104 passed, 0 failed）、`python3 dev/tools.py pack`（11 项清单与 CRC 校验通过）与 `printf '\n' | python3 dev/tools.py demo` 均退出 0；两轮独立只读集中审查全部维度通过（0 Critical/Important/DESIGN_ISSUE/Minor）；本轮按 `turbo` 策略未执行 `git commit` 与 `git push`。
- **未验证项**　尚未在 WorkBuddy 客户端实机验证“复制空表 → 填证 → 检查 → 局部修改”完整交互体验，也未在 Windows 环境下运行 `dev\run.cmd test` 与 `dev\run.cmd pack`。

## 2026-12-22 · 20 WorkBuddy 逐项确认与安全写回

- 用户确认本轮沿用空白模板，公共规则另议。沿用原有程序接口，学生流程采用 review、plan、apply --plan。教师要求、实际格式和学生确认分开记录。缺少对齐依据或无法比较单位时需要核对，不能作为可改项。
- 学生可根据章节、摘录、表题与行列及规范引用定位。局部写入校验计划和范围，复查未选属性，禁止自编修改脚本。旧版 Word 可显式保留同一转换底稿。
- 工作台 workbuddy-review-selection 以 abf8f69 为基线，在独立功能分支副本上实施，未提交或推送。Windows 集中验证共 141 项通过，含本轮新增 37 项。发布清单保留 11 项。旧样本只读复检显示，PDF 未确认时无可自动修改项。真实 WorkBuddy 选项、模型遵守情况和 Word 自动转换仍需另行验收。
