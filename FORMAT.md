# 输入、排版和复核接口　1.0

## 运行环境

脚本源文件均在 scripts/。可在 Python 3.10+ 运行，实测 Python 3.12。标准库可装配常规 OOXML。推荐安装 lxml 5+ 保留复杂命名空间，Poppler 工具提供 pdftotext、pdftoppm、pdffonts，LibreOffice Impress 提供 soffice。可选 Pillow 用于截图裁剪，PyMuPDF 可替代 Poppler 提取和裁剪，pypdfium2 可替代纯文本提取。示例生成空模板需 python-pptx 1.0.2。使用系统包或 PyPI 正式发行版。在允许安装的 Debian 类环境可用以下命令，平台有预装工具时直接用已有版本。

```bash
apt-get install libreoffice-impress poppler-utils fontconfig fonts-noto-cjk
python -m pip install "lxml>=5" Pillow python-pptx==1.0.2
```

用 `python -V`、`soffice --version`、`pdftotext -v`、`fc-match '字体名'` 记录实际版本和替代字体。页面语言须有对应字形。模板明确限定字号、字体和颜色时优先遵守。工具仅处理本地受信任的普通文件，不上传研究材料。

## 从材料到计划

`python scripts/sources.py a.pdf b.txt --out ledger` 按传入次序生成 S1、S2 和每页文本。PDF 一律用从 1 开始的物理页，印刷页码、图号、表内行列另写进 locator。文本以换页符分隔，DOCX 只提取正文段落，统一视为逻辑页 1，须给章节和段落。CSV/JSON 还要记字段、行号或键路径。索引保留原始哈希，修改输入或文件次序后须重建并核对全部引文。

```bash
python scripts/sources.py a.pdf --page 4 --out full.png
python scripts/sources.py a.pdf --page 4 --rect 0.06 0.14 0.88 0.51 --dpi 220 --out fig.png
python scripts/talk.py --inspect base.pptx > structure.json
```

裁剪参数依次为左、上、宽、高在整页的比例，示例数值只演示接口。先看全页，再定框。核对纵轴原点、断轴、误差条、颜色图例和单位都在框内。需要可编辑数据图时用来源中的可核对数据和 python-pptx 原生图表另行实现并重验，不能把截图称为可编辑图表。

### 最小可运行示例（虚构，不是实际论文）

设 K 为本 Skill 的绝对目录，另建空目录运行。示例脚本创建简短模拟记录、两页讲述计划、演示用空模板及案例契约。数据只用于检验引用与格式。

```bash
python "$K/examples/demo.py"
python "$K/scripts/sources.py" source.txt
python "$K/scripts/talk.py" --case case.json --out out --draft
python "$K/scripts/talk.py" --case case.json --out out
# 查看真实渲染并写 review.json 后再执行
python "$K/scripts/talk.py" --case case.json --out out --finalize review.json
```

示意输出为 out/talk.pptx、talk.pdf、可用时的 preview-*.png、notes.md、evidence.json、plan.json、audit.json 和 result.json。示例中第 2 页的 Table A 对应 source.txt 逻辑页 1，B 行读数为 51 g。把计划中的 51 g 改为 81 g 而保留原引文，重跑应提示第 2 页需复核 81。草稿及未复核导出均为 partial。

### plan.json 字段

可直接阅读 examples/demo.py 了解完整结构。路径按当前工作目录解析。文件名区分大小写。

| 键 | 用法 |
|---|---|
| base、filename | 输入 .pptx 或 .potx，输出为单独 .pptx 文件名，默认 talk.pptx。 |
| thesis、constraints | 主结论和约束。count 为精确页数，max/min 为范围，seconds 为时长上限，均用整数。另记 audience、language、锁定内容和模板规则供复核。 |
| changes、uncertainty | 修改及原因、未决点及其影响。区分 material_missing、indeterminate、execution_failed。可保留部分成果时设 partial 为 true。 |
| fields | 逐项落实 output_contract 的实际结果，可覆盖通用 slides、sources、main_result、artifacts 等字段。case_id、status、issues、audit_file 由脚本写入。 |
| slides | 按放映顺序排列，每页写 title、claim、seconds、notes、evidence、items 及 layout 或 reuse。title 要在页中真实出现。另可加 role、transition、limitations、original_page 等页级记录。 |

evidence 是数组。每项写 source、page、locator、supports 和 quote。例如示例第 2 页可用下列一项支持两个表格单元格，参考值和局限另列。

```json
{"source":"S1","page":1,"locator":"Table A","supports":"A 与 B 的读数","quote":"Scale A read 53 g and scale B read 51 g."}
```

原句定位会做 Unicode 与空白规范化。多栏错序时缩短到唯一连续片段。纯图像可以写 region（分图及框坐标）和 visual_check（实际看到的关系、读数和复核方法），同时保留 supports。此标志只说明记录了目视核对。推算值写入页内 derived 数组，逐项给出 inputs、formula、value、单位和舍入方法，自己重算。遇到年份或页脚序号等非数据数字可用 nondata 数组附 value 和 reason。不能据此消除未核对的数据警告。

### 模板和对象

structure.json 的 points 是画布宽高，所有 box 都是绝对磅值 [左,上,宽,高]，原点在左上。layout 使用 slideLayoutN.xml 的 N，可能不连续。slot 是占位符 idx，id 是起始页已有对象编号，二者不可混用。先将页眉、徽标、页脚、保留图形和母版装饰划为禁入区，再按实际可用范围选版式。模板中的默认样例文字不等于真实内容。

- 新建页用 layout，优先使用 slot。没有合适槽位时，若模板允许才用有明确 box 的文本框。不要覆盖页脚。需要页码、固定署名和日期时按任务填入实际相应槽位。示例 `{"slot":0,"text":"比较受同一负载限制","pt":28,"bold":true}`。
- 修改旧页用 reuse（原放映顺序，1 起算，每页至多一次）。items 中 `{"id":4,"text":"修订后的句子"}` 替换原框文本，默认沿用首段和首个文本运行的样式。混排、超链接和公式需额外检查。未触及的对象保留。明确删除才写 `{"id":5,"delete":true}`。无改动的正文用空 items，notes 仍须填写。若任务要求原样保留备注，应另行保留其原 XML。原样保留页也要校对原主张。
- 文本可选 pt、bold、font、color（主题 accent1 等或六位十六进制）、gap（段后磅值）、align（l/ctr/r）、plain（重置原段落格式）。无指定时先从正文约 18–24 pt、标题约 28–34 pt 试排，按真实页面尺寸校正。避免大段居中。每页仅突出一个关键对照。
- 原生表格用 rows 二维等长字符串数组，第一行表头，weights 为各列相对宽度。图片用 image 指向实际 PNG，alt 说明图号和读图含义。二者用 slot 或 box，替换旧图表可指定 id，必要时显式给 box。图片等比放入，图注另用文本框。不要把同一槽位重复分配。
- 多母版、分节、内部跳转、组合形状、动画和内嵌工作簿需专项检查。脚本只直接编辑顶层对象，未使用的媒体可能留在压缩包中，不适用于脱敏。保留页链接指向删除页时先修复引用或保留目标。复杂情况在工作目录调整代码，保留模板关系并回读。任务禁止换模板时不得静默使用默认模板。

## 复核和异常

`talk.py` 可显式传 --case、--plan、--index、--out。正式生成在独立配置目录调用 LibreOffice。缺少它时用 --draft，然后通过实际可用的 Office 引擎另行导出同一版 PDF，运行 `talk.py --verify-pdf 路径` 加原有参数。脚本读取页数和文本，保留可用的字体清单。仅有图片预览时保留真实图片，注明未完成 PDF 检查。避免用旧 PDF 充数。每个案例用干净的输出目录。

review.json 需包含 science（核对主张、条件、单位和已读范围）、render（按页的具体检查结论数组）、template（母版与起始稿修改、环境版本、字体）、contract（案例必交项和路径检查）以及可选 unresolved 数组。只有真实检查之后才填写。finalize 会核对计划和成品哈希。数字和几何检测是筛查，不能排除错组、同数不同单位或图文遮挡。若检查项误报，保留原告警并附逐项复核依据，按真实契约整理最终状态。

加密文件无已授权明文时报告材料缺口。扫描页用实际安装的 OCR 语言包核读，关键数值回到原图。图提取失败时保留可核实的文字结论和原图定位；若图是硬要求则标出缺项。公式图保留编号与符号定义，无法确认的上下标不转写。页数冲突先合并次要信息。模板、渲染或依赖失败时保留已完成文件、报错步骤、受影响页及可行的恢复方式。
