# 使用与维护 · 1.4.0

## 最小示例（仅演示接口，不是正式任务或答案）

在新的工作目录放一个可编辑的 `target.pptx`，须含标题槽。调用脚本不需要安装到个人配置，S 指向本包。正式运行用原始 `/input/case.json` 而非下方探针。以下输入只演示一页；真实研究按要求通读全材料。

```sh
S=/skills/weekly-skill
printf 'Format probe\n' > probe.txt
printf '%s\n' '{"case_id":"probe","output_contract":{"required_fields":["case_id","slides","files","status"]}}' > case.json
python3 -B "$S/run.py" scan target.pptx probe.txt
python3 - <<'PY'
import json
m=json.load(open('template.json',encoding='utf8'))
part,slot=next((n,s) for n,l in m['layouts'].items() for s in l['slots'] if s['type'] in ('title','ctrTitle') and s['box'])
p={'template':'target.pptx','sources':['probe.txt'],'seconds':10,'count':1,
   'slides':[{'layout':part,'seconds':10,'claim':'Format probe','notes':'Check the title by editing the inherited placeholder.',
    'items':[{'role':'title','name':'heading','text':'Format probe','idx':slot['idx']}],
    'evidence':[{'file':'probe.txt','page':1,'loc':'line 1','quote':'Format probe','objects':['heading']}]}],
   'result':{'status':'partial','slides':'$slides','files':'$files'}}
json.dump(p,open('plan.json','w',encoding='utf8'))
PY
python3 -B "$S/run.py" make plan.json --case case.json --out draft
# 打开 draft 的真实交付稿，检查图像、讲稿和结果并按实际情况更新状态，再运行：
python3 -B "$S/run.py" seal --out draft
python3 -B "$S/run.py" check
```

示意输出（导出成功、尚未终审）：`draft/talk.pptx`、`draft/talk.pdf`、`draft/result.json`。结果包含 `case_id: probe`、`status: partial`、`slides[0].bindings[0]`（含文件、物理页、定位、实际 shape_id）及 `files`（交付件→SHA-256）。检查记录在工作目录，不是额外案例答案。空目录保护：每次 `make` 用新的目录，运行各步时保持工作目录不变。`last-run.json` 指向最近一次完成建稿的记录。每个案例独立工作，下一次运行前保存要保留的引用。

## 只读模板与页面接口

- `template` 是目标 pptx/potx；`sources` 列原论文、旧稿、补充文件。`scan` 第一个参数是模板，其后是单独的 PDF、PPTX、UTF-8 文本等，按给定顺序从 1 编号。`source-N.txt` 标物理页；`original-N.json` 列旧页、形状、表格文本、媒体与图表部件路径。图片型 PDF 先看原件再决定 OCR。scan.json 逐项记录文件、页数、稀疏页和摘要；重复扫描以最新 scan.json 的成功项为准，失败项回到原文件，不读取上次留下的同号索引。扫描是索引，不是已经阅读或核实的证明。
- `count` 目标总页数，`seconds` 目标总秒数；由 Agent 对照任务书填写，绝不从示例推断。`case_id` 默认取原值。`filename` 默认为 `talk.pptx`，PDF 同名；若合同要求其他路径，在独立目录按合同处理并自行复核路径、哈希和引用，不能把未通过的自动检查说成通过。`deliver_png` 决定是否交同名 `-pages/` 子目录。`styles` 把角色映射到样式，`min_pt` 把角色映射到最低字号。`changes`、`uncertainty` 可在全局及各页记录。
- 页 `layout` 填完整部件名或 slideLayoutN.xml 中的 N，不是列表下标。`idx` 指占位符编号，省略自动匹配，`null` 只配合明确 `box:[左,上,宽,高]` 自由框。单位 pt，1 英寸 72 pt。原始版式、母版和主题保留；样例页自身的标题、图标、徽标不自动复制。模板确实允许时才声明页 `fallback_layouts` 或对象 `fallback_idx` 候选数组，核对 recovery。一个版式不能放下所有内容时先换允许的版式。
- **一个槽放图文**：页设 `flow_idx:1`（用实际内容槽编号），提供一个 image/rows/chart、最多一个 body、最多一个 caption 或 source；这三者都不填 idx 或 box。标题单独使用标题占位符。根据有效槽大小扣除图注、间隙并为解释保留可读宽度；图像 contain 等比居中。不要用于已指定精确坐标的任务。当一个图/表与一个正文都未指定位置，而版式只有一个可用内容槽，工具可自动分配。两个不同占位符继承同一母版框时，优先换未被使用且兼容的槽，否则在同一版式内分开内容；映射记录保留实际 idx。必须人工确认分配。明确要求叠放时可标 allow_overlap:true，精确模板任务显式指定位置。复杂多图使用模板分栏或逐个指定容器。
- 每个 `items` 对象用页内唯一的 `name`。文本示例 `{"role":"body","name":"explanation","text":"简明解释","pt":20}`。角色 title、subtitle、body、caption、source、footer、number（动态页码）。文字默认继承主题，可设 pt、bold、align（l/ctr/r）、anchor（t/ctr/b）、color（主题色或 6 位 RGB）、latin、ea。以模板字号优先；无规格可先用标题 30、正文 20、图注 15 pt。`fc-match` 与 PDF 字体记录结合检查实际替代。注意背景对比和打印时黑白可读性。
- 原生表格 `{"name":"measure","rows":[["指标","单位"],["长度","mm"]],"widths":[2,1],"pt":17,"ref":"Table 1"}`；数字用字符串保留位数。图表 `{"name":"series","chart":{"deck":"old.pptx","part":"ppt/charts/chart1.xml"},"ref":"Fig. 2b"}` 只迁移真实内嵌图表与内部依赖，核对缓存、工作簿、系列、颜色。禁止从截图猜值。图片 `{"name":"panel","image":"plot.png","alt":"读图线索","ref":"Fig. 2b"}`。先渲染原页确认四边，再 `python3 -B "$S/evidence.py" crop paper.pdf 4 0.08,0.14,0.84,0.46 plot.png 240`，坐标为左上归一化 x,y,w,h。保留原裁图旁的 JSON，检查来源页、裁切框、图片哈希。共用图例与坐标轴不可漏裁。

## 从主张反查到文件

`evidence` 每条用**物理页号，从 1 开始**；纯文本 page=1，loc 为行号。`quote` 是短引文，不是模型的转述；`objects` 明确支持哪些真实对象。单一证据未填 objects 时仅作页内映射，不能代替实质判断。多证据分别指向相应对象。图号和分面在正文、图注、引用中写全。关键数字可加 `facts`，例如以下独立的接口片段：

```json
{"file":"study.pdf","page":4,"loc":"Table 2, row A","quote":"Rate Group A = 25%","objects":["measure"],"facts":[{"object":"measure","group":"Group A","metric":"Rate","value":"25","unit":"%","display":{"group":"甲组","metric":"比例"}}]}
```

`display` 仅是翻译别名，`timepoint` 可选。验证器重读真实单元格或文本，寻找同一行/分句的标签和数字；这不能判断因果、相关、OCR 或多层列表头；单系列分类图可检查缓存组值，不代替对工作簿、单位或复杂图的人工检查。缺文字层时保留精确定位和人工读图结论；不要虚造锚点。旧稿内容冲突以源研究为准，列明旧页、原说法、新说法、来源和不确定性。`old` 可为旧页号或列表，合并、舍弃理由写入 changes。

`result` 是 Agent 按案例写的结果结构。值为完整标记时可引用 `$case_id`、`$pptx`、`$pdf`、`$files`、`$slides`、`$sources`、`$evidence_sources`、`$renderer`、`$changes`、`$uncertainty`、`$issues`、`$status`。只用符合本案类型的标记。`$slides` 包含页号、主张、对象证据、旧页、时间、版式和导出记录；需要其他结构时直接写原合同规定的数组或对象。`$sources` 是输入来源的哈希映射，可包含模板、旧稿与原图；`$evidence_sources` 只列引用过的材料；旧稿即使被引用也不充当研究结论的独立依据。自定义分析、结论、复核说明、局限由 Agent 按实填写。绑定值和原文件必须一致，修改绑定值先修 plan。不要把原始语料、个人信息、整份工作记录作为交付件。

## 环境、恢复与维护

原创文本工具，Python 3.9+，无需网络。`deck.py` 处理普通 Transitional OOXML；`evidence.py`、`proof.py` 处理索引和证据；`render_check.py` 检查 PDF 位置；`gate.py` 检查结果；`run.py` 串联。`office.py` 是可选的 Windows 导出器，仅在本机装有 PowerPoint 和 Python 包 comtypes 时使用，不要求 PowerShell。Linux 默认 LibreOffice Impress/soffice 独立配置导出，`--timeout 90` 限一次 Office 调用，不代表全流程时限。PDF 优先 PyMuPDF，回退 Poppler（pdfinfo、pdftoppm、pdftotext，裁图还需 Pillow）；jsonschema 4 可选，缺失时仅识别常见类型与必需键。特殊合同仍须人工逐项验证，工具不访问外部引用。扫描/渲染器来自运行环境，不承诺预装。

缺软件、图片失效或不能保真的特殊对象（外链、宏、动画、SmartArt 等）明确记录。未能建稿时优先纠正脚本提示的页码/槽位；导出失败时保留可编辑稿，确认工具可用后用新目录重试一次。为避免混入旧页，重试成功在最终目录仅放本次要求的文件，使用 `seal --out 最终目录` 重读。`seal` 不替你判断研究内容，`check` 检查最近选择的交付目录；失败的新版不继承旧稿通过状态。若要单独复核此前已成功 seal 的另一目录，用 `check --out DIR`。已绑定文件、工作中间件、源材料或结果被改动须重新核验。机器通过不等于人工检查或比赛成绩。维护时同时验证正确输入、单字段错配、缺渲染器和真实导出；勿消除真实错误来换取无提示。
