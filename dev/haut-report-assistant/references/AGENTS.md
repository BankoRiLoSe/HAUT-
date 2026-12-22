# 格式配置填写说明

本说明用于指导从教师提供的模板或规范材料填写课程格式配置。填好的同一份 JSON 文件直接传给 `scripts/report.py review` 、plan 和 apply --plan 的 `--rules` 参数，无需二次转换。

## 1. 复制与直接使用

1. 复制 `references/format-template.json` 到学生本次任务目录（例如 `course-rules.json`），**禁止修改原始空表**。
2. 顶层始终仅保留 `objects`、`evidences`、`conflicts` 三个字段，不新增 `pending` 等顶层键。
3. 未在教师材料中出现的对象和未规定的字段保持 `null` 或直接删除；空白、`null` 与省略均不触发检查。
4. 明确的 `false`（如 `bold: false`、`toc_entry: false`）和合法零值（如段前 `0`）不是空白，会按规则生效或关闭相应开关。
5. 填写完成后直接使用该副本作为 `--rules` 输入，不需要再生成另一份配置。

## 2. 选材与按需查指南

- 仅以当前课程选定的教师模板或教师补充文件为依据。学生待检报告只提供实测值，**严禁**将学生报告或他课历史示例充当教师标准。
- `references/format-guide.md` 仅作为对象识别、字段含义与边界说明的参考，**按需查阅对应对象章节**，禁止每次一次性读入全文。
- 常用专项开关：
  - 目录核对使用 `toc_body.constraints.toc_entry`（布尔值）及标题级 `toc_entry`。
  - 连续空段检查使用 `document.constraints.extra_blank_lines: true` 显式开启。
  - 图题、表题位置使用 `figure_caption.constraints.caption_position` 与 `table_caption.constraints.caption_position`（如 `"below"` / `"above"`）。

## 3. 实测、明文与逐项证据

- **每条生效规则都必须有对应证据**：在 `objects.<object_id>.<section>.<key>` 填入非空值时，必须在 `evidences` 中提供对象、分组、键、类型和值均匹配的记录。
- 每条证据包含 10 个字段：`id`（唯一）、`object_id`、`section`、`key`、`value`（规范化值）、`raw`（教师原文或实测描述）、`origin`（`explicit` 教师明文 / `implicit` 模板对象实际排版 / `inferred` 模型推断）、`source`（教师文件名）、`locator`（具体位置，如章节及原文开头、表格行列、批注或可验证的页码）、`overridden_by`（被覆盖时填胜出证据 `id`，否则 `null`）。
- **明文优先于实测**：明确描述对应对象的教师文字或批注记为 `explicit`，优先于模板对象自身排版 `implicit`。说明文字自身的字体字号不代表它所要求的目标样式，必须分开记录并保留 `overridden_by`。
- **只有 Word 模板时**：没有单独文字说明的情况下，读取相应对象具有代表性的实际排版，记为 `implicit` 证据并写清定位。程序无法自动核实原文是否真实，填写时必须回到教师材料定位核实。

## 4. 冲突与歧义处理

- 同一适用范围内若出现同级矛盾（如两处正文实测分别为 12 磅和 10.5 磅且无更高优先级明文）、歧义标记（如 `—`、`-`、`–`）或仅有未确认的 `inferred` 推断，必须将候选来源保留在 `conflicts` 中，确认前不参与检查和修改。
- 显式冲突不能通过在 `objects` 中手填目标值绕过。解决冲突时需回查教师材料并请学生确认，修正证据记录并解除同键冲突后再重新检查。

## 5. 自由扩展与旧配置补证

- **自由增删改**：允许新增自定义对象或属性；已知字段仍严格校验类型和取值（如 `size_pt` 限 1–1638 磅、步长 0.5，且不混用布尔与数字）。程序不支持的扩展对象或未知属性会原样保留并按路径标为“未检查”，不影响其他有效规则，也不获得写入权限。
- **旧配置补证**：已有缺少证据的三段式配置文件须对照原教师材料逐项补录证据；缺证字段会被单独停用并提示路径，程序不得凭空编造来源。独立旧版演示配置仍走 `references/demo.json` 演示流程。

## 6. 最小填写示例（合成数据）

下面是一段仅用于说明结构的合成示例，不代表任何课程标准：

```json
{
  "objects": {
    "body": {
      "format": {
        "size_pt": 12,
        "bold": null
      }
    }
  },
  "evidences": [
    {
      "id": "e1",
      "object_id": "body",
      "section": "format",
      "key": "size_pt",
      "value": 12,
      "raw": "有效字号 12 磅",
      "origin": "implicit",
      "source": "示例模板.docx",
      "locator": "第 1 章的首个示范段落",
      "overridden_by": null
    }
  ],
  "conflicts": []
}
```

PDF 证据保留带扩展名的真实文件名。确认范围另存于本轮来源清单，不要改写教师依据。模板实测要能定位到具体段落，内部段号不能单独充当展示位置。
