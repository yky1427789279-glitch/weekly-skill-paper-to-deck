# weekly-skill — 论文 → 学术 PPT（Playground「论文转学术 PPT」参赛作品）

[![CI](https://github.com/yky1427789279-glitch/weekly-skill-paper-to-deck/actions/workflows/ci.yml/badge.svg)](https://github.com/yky1427789279-glitch/weekly-skill-paper-to-deck/actions/workflows/ci.yml)
*Linux CI：check-package → build / edit / adapt 冒烟 → 真实论文（arXiv）构建，均要求 `status=ok`*

> 作品本体在 **[`weekly-skill/`](weekly-skill/)**（入口 [`weekly-skill/SKILL.md`](weekly-skill/SKILL.md)）。
> 本仓库是 Playground 题目 **ppt-c7b80f0d「论文转学术 PPT」** 的参赛作品；同系列题「学术 PPT 生成与编辑」的上一版见 [weekly-skill (v2.0.1)](https://github.com/yky1427789279-glitch/weekly-skill)。

一个纯文本、可安装的 Skill：输入一篇论文 PDF + `case.json` / `material.json` / `slide-workorder.json` + PPTX 模板（或起始 deck），
输出**可编辑**的 `presentation.pptx`（母版/主题/尺寸完全继承模板）、真实导出的 PDF 与预览图、讲稿备注、
页级证据映射，以及合同形状的 `result.json`。

**模型做智力工作，脚本做机械工作；模型面对的只有两条命令 + 一个 JSON 文件。**

```bash
python3 weekly-skill/scripts/ppt.py inspect   # 读 /input，索引论文，打印 brief.md（页数/指令/图表 id/公式/关键数字/大纲/环境），写 result.json 骨架（不写 PPTX；需要草稿时加 --draft）
#   读 work/paper.txt，写 work/deck.json（schema: weekly-skill/references/deck-schema.md）
python3 weekly-skill/scripts/ppt.py build     # → presentation.pptx + PDF + 预览 + result.json
python3 weekly-skill/scripts/ppt.py verify    # 可选：对成品目录做一次独立自查
```

`build` 会把能机械修的都修掉并逐条报告（超长标题/要点截短、多余要点移入讲稿、锁定页改动丢弃、图注改号……），
再对数字、单位、图表编号引用、方法名做审计；只有需要作者判断的事才以 ⚠ 标出。

## 效果（本地代理 A/B，可复跑）

同一篇论文（Attention Is All You Need）、同一 16:9 模板、10 页中文汇报：

| 指标 | 朴素基线（无 Skill） | weekly-skill |
|---|---|---|
| 有讲稿的页 | 0 / 10 | **10 / 10** |
| 原生表格 / 图 | 0 / 0 | **3 / 1** |
| 平均标题（结论式 vs 标签式） | 14.7 字符 | **27.1 字符** |
| 逐条 claim → 原文引用 | 无 | **48 条全部带证据定位** |
| 数字审计 | 无 | **59 个数字全部核对** |
| 合规检查 | — | **22 pass / 0 fail，status ok** |

![real-paper montage](docs/preview/attention-zh-montage.png)

三种模式（合成案例）：[build](docs/preview/synthetic-build-montage.png) · [edit](docs/preview/synthetic-edit-montage.png) · [adapt](docs/preview/synthetic-adapt-montage.png)。

## 仓库结构

```
weekly-skill/              参赛作品（与提交包逐字节一致）
cases/build|edit|adapt/    合成自测案例（含 deck.json），CI 跑这三组
cases/real-attention/      真实论文案例（fetch.sh 下载 arXiv PDF；deck.json 为作者所写）
tests/boundary_tests.py    题面点名的边界条件 + 鲁棒性路径（页数区间/加密 PDF/稀疏模板/溢出/锁定页/审计…），52 项断言
docs/                      A/B 结果、边界测试结果与预览图
.github/workflows/ci.yml   check-package + 三模式 smoke + verify + 边界测试 + 真实论文（要求 status=ok）
```

## 复跑

```bash
pip install python-pptx pymupdf pillow pyyaml        # + LibreOffice (soffice) 用于 PDF 导出
python weekly-skill/scripts/ppt.py check-package
for m in build edit adapt; do
  python weekly-skill/scripts/ppt.py build --input cases/$m --work /tmp/w_$m --output /tmp/o_$m --deck cases/$m/deck.json
done
(cd cases/real-attention && sh fetch.sh) && \
  python weekly-skill/scripts/ppt.py build --input cases/real-attention --work /tmp/w_r --output /tmp/o_r --deck cases/real-attention/deck.json
```

每次 `build` 末行应为 `finalize: status=ok`。

## 范围与限制

一篇论文单案例；中/英文；图按提取原样使用，绝不从像素重绘；无 LibreOffice 时仍产出 PPTX 并在 `result.json` 标明缺 PDF。
详见 [`weekly-skill/references/failure-playbook.md`](weekly-skill/references/failure-playbook.md)。

## License

MIT — see [LICENSE](LICENSE) and [`weekly-skill/LICENSES.md`](weekly-skill/LICENSES.md)。
