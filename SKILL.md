---
name: weekly-skill
description: 把科研论文、图表与旧演示稿迁入指定 PowerPoint 母版，交付可编辑 PPTX、真实预览、逐页讲稿和可回查证据。用于整册学术汇报与模板适配，不用于单纯摘要。
---

# 学术 PPT 模板适配 1.4.0

先读真实约束与资料，尽早生成整册可编辑稿，给渲染和纠错预留时间。脚本不做文献判断。安装路径 `/skills/weekly-skill`；在 `/app/work` 工作，在 `/app/output` 交付。限 900 秒、64 次请求，不等时间节点。

## 1. 扫描材料，确定整册主线

```sh
mkdir -p /app/work /app/output
cd /app/work
cat /input/case.json
find /input -type f | sort
# 替换为真实绝对路径；没有旧稿就省略最后一个参数
python3 -B /skills/weekly-skill/run.py scan TARGET.pptx PAPER.pdf OLD.pptx
```

读任务书和合同：受众、语言、页数、时长、模板、旧稿保留要求、文件名和输出字段。按物理页读完整来源；扫描是索引，不是阅读证明。表图、公式、无文本层和分面直接看原页，必要时 OCR 后回查。用 `original-N.json` 定位旧稿页与备注；它是迁移依据，不是科学事实源。

拟齐整册：问题 → 设计/对照 → 结果 → 限制。每页一句可辩护的主张，一个主要证据，一段可讲的备注。先加总秒数和页数。从 `template.json` 选真实母版版式及占位符，不默认套旧稿。把难排的解释移到备注，保留图例和坐标，不以整页截图代替可编辑稿。

## 2. 写计划并落盘

看 [最小示例及接口](GUIDE.md)。按顺序填 `plan.json`，不复制示例内容：

- 顶层：真实 `template`、已读 `sources`、`count`、`seconds`。每页：`layout`、`claim`、`seconds`、`notes`、`items`、`evidence`。对象名页内唯一；用真实占位符 `idx`，复杂单槽用 `flow_idx`。
- 页内先放关键表图；优先原生表或内嵌图表，保留原编号与分面，等比缩放、不裁漏共享图例。每条 `evidence` 将实际对象关联到 `file/page/loc/quote`。比较项补 `facts`，逐一核对组、值、单位、样本量和时间点；派生值写公式和舍入。未报告不等于零；相关不等于因果。
- 迁移旧稿写 `old`、`changes`：旧页、改动及其理由。对替代布局、主观取舍和无法判断的点记理由或限制。材料未给、证据不足、运行失败分别标记。
- 把实际 `output_contract` 映射到 `result`，字段类型吻合时才用 `$slides`、`$files` 等引用。合同要求 PNG 时设 `deliver_png:true`。不自造字段、不套示例页数。

```sh
python3 -B /skills/weekly-skill/run.py make plan.json
```

先写部分 JSON 和 PPTX，再真实导出。没有渲染器就保留 PPTX 和诚实状态。看最早的 BLOCK，修关键问题后用新空目录重做，勿混入旧导出。正式目录仍须按当次合同摆放。

## 3. 打开最终文件，再确认

由 `last-run.json` 找渲染和诊断。逐页比对 PNG/PDF、PPTX 和原页：母版、页脚、字体替换、截断、图例、原生对象、备注、组值、图表和旧稿更改。逐项核对原合同字段、交付路径及 `case_id`。默认 `partial`，按实更新状态。

```sh
python3 -B /skills/weekly-skill/run.py seal --out /app/output
python3 -B /skills/weekly-skill/run.py check
```

2：修阻断或诚实留部分成果。1：人工核实提示并记录依据。0：仅机器通过。改演示稿须重新导出；改交付或来源须重审。只交本案要求的文件，不交资料副本或开发测试。
