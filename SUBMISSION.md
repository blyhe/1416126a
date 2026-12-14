# weekly-skill · v1.5

## v1.5 原生图表与来源复查

参考 Anthropic skills/pptx 的原生图表原则与 Gitee xiaozilin/ppt-master 的可编辑对象路线，自行用 python-pptx（含其 XlsxWriter 依赖）实现，不下载外部脚本。示例仍默认输出表格。若要演示柱图，把第二页 boxes 改为下列数组并删除该页专用于表格的 bindings；同步改讲稿为“看柱顶标注，缓存组较低；未给出区间，不能判断稳定性”，保留表 A 出处。

```json
[{"rect":[0.1,0.38,0.8,0.52],"chart":{"ref":1,"label":"中位延迟","unit":"ms","rows":[["基线","18.0"],["缓存","12.0"]]}}]
```

ref 从 1 开始，要求同一条原句含每个连续的组名、值、单位；按原文小数位传字符串，单系列分组柱图，不支持误差线、混合精度及由位图读数。嵌入工作簿，回读图表序列和 PDF 文字，不替代对图形、指标口径及工作簿逐格复核。

## 好任务

把论文或指定科研材料变成按给定母版、起始文件和页数／讲解时间约束制作的可编辑学术演示：先重组主线，再为每页主张保留逐条原文定位，生成讲者备注，实际导出并核验可读性。重点防图表张冠李戴、装饰性“结论”、数量单位变形和新旧稿迁移错乱。不是论文复核/新研究、科研制图、人工审稿的替代物。

## 好作品 · 目录与运行

从本目录运行示例时先设置 `S` 为本目录的绝对路径，再切换到独立工作目录。平台设置 `S=/skills/weekly-skill`。缺依赖时可在有对应离线轮子的环境运行 `python -m pip install --no-index --find-links /path/to/wheels python-pptx==1.0.2 Pillow PyMuPDF`。Windows 走 PowerPoint 时还需 pywin32。Linux 使用 PATH 下的 LibreOffice。

`SKILL.md` 是执行指令；`deck.py` 负责检查输入、读取母版和生成可编辑 PowerPoint；`check.py` 负责核对模板内原句和数字、边界、备注，并实际用 PowerPoint / LibreOffice 导出回读 PDF 和每页 PNG；`example.json` 是明确的虚构接口示例，不是题目案例、分数或金标准；`SUBMISSION.md` 是使用说明。

支持已有 PPTX 和文本型 PDF。扫描 PDF 可用系统已有 `pdftoppm` + `tesseract` 后人工核对；DOCX/TXT/MD 由 Agent 直接阅读并按证据页标注。至少 Python 3.10、`python-pptx`、Pillow、PyMuPDF、PowerPoint 桌面版或 LibreOffice。使用现有可用依赖，无需联网安装或 API。请始终使用运行器指定路径：`S=/skills/weekly-skill`。材料仅从运行器提供位置读取，工作文件放 `/app/work`，最终交付 `/app/output`；不得提交测试案例、预置答案、轨迹或含密材料。

```sh
python "$S/deck.py" inspect /input inventory
# Agent 按实际母版和检查出的布局、占位符写 /app/work/plan.json
python "$S/deck.py" build /app/work/plan.json /app/output
python "$S/check.py" /app/work/plan.json /app/output
```

### 最小样例

复制 `example.json` 到 `/app/work/plan.json`，在工作目录创建一页 UTF-8 `paper.txt`：

```text
同机、预热后的配对回放。
表 A：基线 18.0 ms，缓存 12.0 ms，均为中位延迟。
冷启动未测量。
```

用 Python `python -c "from pptx import Presentation; p=Presentation(); p.slides.add_slide(p.slide_layouts[0]); p.slides.add_slide(p.slide_layouts[1]); p.save('template.pptx')"` 创建本地演示母版。从工作目录执行 `python "$S/deck.py" build plan.json demo` 再执行 `python "$S/check.py" plan.json demo`，输出留在 demo 目录。这里只展示输入契约，不是论文转 PPT 结果。

计划格式：`case_id`、`audience`、`base` 母版/起始稿路径、输出文件名 `name`、精确 `count`、允许讲解时长上限 `seconds`，以及逐页的 `layout`（版式索引）、`slots`（占位符 idx 到文本）、`seconds`、`notes`、`refs`、`change`。引用字段为原文文件 `file`、从 1 开始的真实页码 `page`、图号/段落等定位 `loc`、可回查原句 `quote`。起始稿修改页声明 `old`（从 1 开始）。非占位符文本用 `replace` 字典按输入检查清单里的形状 id 替换；原生表格、图片或文本框用 `boxes` 提供工作区资源路径、相对矩形和内容。主张须见于页内；复杂修改前读取 `inventory/*.json` 的真实形状名称、id 和布局。几何用相对坐标 `[x,y,w,h]`，范围 0..1。

输出：可编辑 `<name>.pptx`、逐页证据 `evidence.json`、检查记录 `checks.json`、真实 PDF 和 `page-NN.png` 预览。运行器要求的 `result.json` 必须保留输入 `output_contract` 原键、原类型、`case_id` 和状态；由 Agent 按合同逐键生成，不能拿内部证据表取代，也不能给合同臆加字段。

## 不完整情形和真实边界

PDF 锁定、文本为空、OCR 无法可靠回读、图表面板定位不明、引用或单位无法证实、页数/模板占位符不匹配时，不靠名称猜测，不合成科研数字；尽可能交付能核验的部分，并区分缺材料、证据不确定与工具失败。当前 `check.py` 精确逐字匹配引用、页内数字单位和文字 PDF 导出；这是严格的告警筛查，可能将格式差异视为错误，需读原页复核。版面几何及文字回读不能替代人工判断图面效果、演讲质量、语义蕴含、字体嵌入、动画、受保护对象关系和跨机器兼容；提供的本机 PowerPoint/LibreOffice 单次导出不是目标环境多软件/多机证明。未能实际目检的图片不得说成已目检通过。文档式未套用真实模板、表格或不受支持的 SmartArt、图表、公式、对象时不虚称保真；确有必要则用原生 OOXML 对象做指定变更并回读关系，无法确认就注明。

## 离线自查

逐项检查输出合同、文件和 PPTX 通过 PowerPoint/LibreOffice 可打开及导出，页数与讲解时限符合约束。对每个 `refs` 按物理页、印刷页、面板和短句回到真实原页；核对表头、单位、精度、样本条件、区间、图注，以及“作者结果/他人结果/示意/推断”。检查每页主张在视觉层可见，备注与页内文字不同且没有无来源新事实。打开全部渲染 PNG 放大核查缺字、溢出、布局和引用；计划、导出和预览 SHA/版本记录相符。对已有稿核对所有约束的旧页、保留物和逐页变更理由。离线样例仅测工具链，不声称替代平台三例、重复运行和基线对照；结果以平台正式运行记录为准。

## 来源与版本

沿用本地 v1.1 模板与证据工作流。v1.2 加入来源和计划散列、局改对象 XML 差异。v1.3 增加整页图片、模板提示语和导出异常字符筛查。图像面积达到页幅 90% 会提示人工确认，合法背景也会触发。对象差异只覆盖顶层形状 XML，不能保证外链目标、主题及媒体字节未变化。

## 好效果 · 离线复现

v1.4：结合本地学术汇报内容组织技能的计时和问答方法，新增原表单元格旧值保护、表行定位、必显内容、页序及最终合同检查。可选依赖 jsonschema 4（离线轮包安装）；不支持远程引用。按入口约定填写 role、claim、uncertainty、每条引用的 supports；时间估算按中文每秒约 4 字、英文每分钟约 130 词，加 pause 秒，不代替实测。表格局改保留首文字片段样式，复杂混排需另验。

同一四页虚构输入对照：在图注保留正确组值、故意交换表中数值，修复前整页搜索漏报，修复后按表行报告两处错配。多列无法逐字绑定时回查原始表头和脚注，不得拼造引文。

示例输出（虚构数据）：talk.pptx 共四页，问题、结果、边界、建议分别为 20、55、25、20 秒；第二页可编辑表格，另有 talk.pdf、四张 PNG 和两份 JSON 记录。验收时第一页面向预热条件，第二页表 A 基线 18.0 ms、缓存 12.0 ms，第三页禁止外推，第四页仅提出补测建议。用本机 PowerPoint 12.0 实际导出。仅改第二页表头，首尾页预览字节不变，旧值不匹配则拒绝构建。另以原模板重建并标注起始页，验证迁移来源路径。交换表内两组延迟，数字集合未变，两项 bindings 均告警。构建后向原文追加字符，引用仍匹配但版本检查告警。这些是工具级对照，未测正式案例、基础 Agent 增益或异构母版保真度。
