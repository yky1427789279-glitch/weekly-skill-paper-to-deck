# SUBMISSION — `weekly-skill`：论文 → 学术 PPT（两步命令、证据可追溯）

> 本提交物是一个可安装的 Skill 包（根目录 `SKILL.md`，`name: weekly-skill`）。平台安装到
> `/skills/weekly-skill` 后，由官方 DeepSeek Harness 在 3 个固定案例上运行。提交包只含
> UTF-8 文本文件，不含任何二进制、预制答案或账号凭证。作品仓库：见 `GITHUB_URL.txt`。

## 好任务：这道题解决什么真实问题

论文是连续叙述，学术 PPT 是页级离散表达——两者的转换不是"把段落切成行"，而是一次结构重写。
现有 Agent 最常见的失败不是"生成不出幻灯片"，而是生成一份**看起来像 PPT、却进不了真实科研
流程**的产物：摘要按顺序贴进页面、图表编号与正文引用错位、数字在搬运中被改写、长句溢出或
被缩成看不清的字号、模板的母版/页脚/配色被覆盖、备注要么缺失要么重复页面文字、换机打开
后字体替换版面崩坏。

本题要求把这些失败逐个变成可核验的工程约束：**主线与论文贡献一致、每页能回溯到图表/章节/
页码、成品在指定模板与软件版本中能打开、放映、编辑、复跑**。这正是科研组会、答辩和会议
汇报每天都要做、而目前没有可靠工具的事。

## 好作品：方案怎么用

### 一句话

模型做智力工作（读论文、定主线、写结论式标题和讲稿），脚本做机械工作（模板继承、文字适配、
证据定位、数字审计、导出、合规报告）。模型面对的表面只有 **两条命令 + 一个 JSON 文件**——
因为官方 Harness 每个案例只有 64 次模型请求 / 900 秒，任何多步管线都会把预算吃在流程本身。

### 流程

```bash
python3 /skills/weekly-skill/scripts/ppt.py inspect   # 读 /input，索引论文，打印 brief.md
#   读 work/paper.txt（带 [p.N] 页标记），写 work/deck.json（一页一个对象）
python3 /skills/weekly-skill/scripts/ppt.py build     # → /app/output/presentation.pptx + PDF + 预览 + result.json
```

`inspect` 一次输出作者需要的全部信息：模式（build/edit/adapt）、**精确页数**、语言、模板布局、
起始 deck 各页（edit/adapt）、**workorder 指令**、图表 id、关键数字、带页码的论文大纲；并写入
`result.json` 骨架（result-first：中断也有合同形状的诚实结果）。

`deck.json` 用**人类可读定位**而非不透明 id：`"source": "p.4"`、`"Fig. 2"`、`"§3.1"`、
`"Table 1, p.8"` 或 14 字以上的原文引用。角色决定版面：`method` → 编号步骤卡片 + 箭头；
`conclusion` → 要点卡片 + 底部"边界"条；`result` → 放大的图/表 + 关键数字条；
`table` → 原生可编辑表格（CSV 数据表或内联行列）。

`build` 做转换与自动补全，**永不阻断**：
- 定位解析 → 证据单元；复合定位、文件名、章节名都认；认不出的在输出里提示。
- **数字审计**：页面上每个数字对照所引页面；未标 source 的数字在全论文检索并自动补上页码；
  PDF 提取造成的空格数字（`7 . 7 · 10 19`）按定位豁免；论文里真没有的数字列入
  `human_review` 并在终端标红——绝不静默放过。
- **workorder 覆盖**：每条指令自动映射到页（build 按页位、edit 按起始页），3/3 applied。
- **页数**：多出的 agenda/section 自动裁掉，不足时补 closing/agenda，仍不符则明确提示。
- edit/adapt：只写要改的页；未提及的页**按原顺序**自动 keep；锁定页不动；缺省字段保留原内容
  （只改标题不会清空正文、图和备注）。
- 然后构建（母版/主题/字号/配色/尺寸全继承，哈希校验）→ LibreOffice 导出 PDF → 渲染预览
  与 montage → 23 项合规检查 → 完整 `result.json`（含 `content_map`、`claim_source_map`、
  `human_review`、版本与变更记录）。

### 交付物

`/app/output/`：`presentation.pptx`（可编辑）、`presentation.pdf`、`preview/montage.png` +
`slide-NN.png`、`result.json`（`case_id, status, editable_source, export_artifact, content_map,
compliance_checks, exceptions` + `slides[]`、`human_review`、`uncertainty`）、
`claim_source_map.json`、`plan.json`、`time_record.json`、`change_records.json`、`versions/`。

### 适用条件与限制

一篇论文 + 可选数据表/图片；中文或英文；模板布局决定可放置内容；图按提取原样使用（绝不从像素
重绘）；无 LibreOffice 时 PPTX 照常产出、`status: partial` 并说明缺 PDF；扫描版/加密 PDF、
未提取出的图、缺失模板都以明确异常码进入 `uncertainty`，不补造数据。

## 好效果：有无对比，效果如何

### 对照设置（本地代理，非平台评分）

平台固定案例与白板由组织方持有，参赛者无法访问；以下是我们在**同一输入、同一模板、同一
软件版本**下用本地代理案例做的对照，脚本与案例随仓库公开，任何人可复跑。
朴素基线 = `scripts/local_baseline.py`：模拟"没有 Skill 的 Agent"——把论文段落按顺序贴进
页面、无备注、无证据、不改版面。

### 真实论文端到端（Attention Is All You Need，15 页双栏 PDF，中文，16:9 模板，10 页）

| 指标 | 朴素基线 | 加载 weekly-skill |
|---|---|---|
| 页数 = workorder 精确要求 | 10 | **10** ✓ |
| 有讲稿的页 | 0 / 10 | **10 / 10** |
| 原生可编辑表格 / 图 | 0 / 0 | **3 / 1**（表 2 BLEU、表 3 消融、表 1 复杂度，原生表格） |
| 平均标题长度（结论式 vs 标签式） | 14.7 字符（"3.2 Attention"） | **27.1 字符**（"英德翻译达到 28.4 BLEU，超过此前所有模型 2 BLEU 以上"） |
| 模板尺寸继承 | 改变了幻灯片尺寸 | **完全继承**（母版/主题/尺寸哈希一致） |
| 每页证据定位（content_map） | 无 | **10 / 10** |
| 逐条 claim → 原文引用映射 | 无 | **48 条 claim，48 条带证据与原文引用** |
| 数字审计 | 无 | **59 个数字全部核对**；2 个 PDF 空格数字按定位豁免；0 个未匹配 |
| workorder 指令 | — | **3 / 3 applied** |
| 合规检查 | — | **22 pass / 0 fail**，`status: ok` |
| 端到端脚本耗时 | — | inspect 1.4 s + build 6.4 s（含 PDF 导出与预览） |

### 三种模式（合成案例，可复跑）

| 模式 | 作者写的 | 结果 |
|---|---|---|
| build | 7 页完整 deck.json | 22 pass，`status: ok`；故意放入的 99.7% 被标记进 human_review |
| edit | 2 页改动 + 1 新页，其余不写 | 8 页；未提及的 3 页按原序保留，锁定页哈希不变，正文保留；`ok` |
| adapt | **1 条**改动 | 其余 6 页自动在目标模板上重建并继承标题/正文/图/备注；`ok` |

以上三组 + 真实论文构建在作品仓库的 GitHub Actions（Ubuntu，Python 3.12，LibreOffice）上每次推送
自动复跑，当前全部通过（`finalize: status=ok`，仓库首页有 CI 徽章）——任何人克隆仓库即可复跑，不依赖作者机器。

### 与上一版的对比（同系列题，作者自述）

同系列题「学术 PPT 生成与编辑」上一版（18 命令、7 步流程、不透明 evidence id、阻断式校验）
平台 62–64 分。本版针对平台期根因重构：模型面缩至 2 命令 + 1 JSON；校验改为自动补全不阻断；
卡片贴合内容 + 步骤箭头；边界条与要点卡分离。**本版尚未在本题平台上评分**，以上为本地
代理证据；平台评分以官方 Harness 的 3 案例 × 3 重复为准。

### 创新点与边界

- 新增能力：人类可读定位 → 证据单元的自动解析；不可阻断的数字审计（自动补页、PDF 空格豁免、
  真缺失标记）；edit/adapt 稀疏写入 + 原序保留；result-first 合同骨架。
- 方法改进：从"模型适配管线"转为"管线适配模型"——在 64 请求预算内把智力预算留给读论文。
- 边界：不做论文精读结论生成、不做图形美化、不做写作润色；不重绘位图图；单论文单案例。
- 未验证：官方 Harness 下的真实触发率与得分；多栏复杂排版的提取质量；非中英文论文。
