# 计划与验收文件

## 执行命令

`S`表示技能目录，`P`表示用户论文项目目录；执行时换成实际路径。产物全部留在P，迭代使用新文件名。任何清理、文字修订或格式处理前先保留未排版原稿。格式器会在输出目录自动保存直接输入的`原文件名_未排版.docx`，已有同名文件时增加序号，原文件始终只读。

```text
python "S/scripts/inventory_docx.py" "P/input.docx" --out "P/inventory.json"
python "S/scripts/format_docx.py" "P/input.docx" --plan "P/plan.json" --output "P/formatted.docx" --report "P/changes.json"
python "S/scripts/validate_docx.py" "P/formatted.docx" --plan "P/plan.json" --original "P/input.docx" --report "P/validation.json"
python "S/scripts/render_office.py" "P/formatted.docx" --backend wps --plan "P/plan.json" --output-dir "P/render"
```

每次任务先运行 `python "S/scripts/update_skill.py" --auto`，再运行 `python "S/scripts/ensure_sources.py"`。发布配置在`references/update.json`，更新包必须附带同名技能压缩包和manifest.json，哈希及回归测试通过后才覆盖；临时恢复文件在更新结束后删除。

## AI 逐页看图

使用 `requirements-optional.txt` 中的 PyMuPDF。`render_office.py` 会把最终 PDF 的每个物理页导出为 144 dpi 的 PNG，保存在最终目录下的 `pages` 中。由 AI 在脚本检查期间逐张打开原尺寸图片，按实际页码记录观察结果。禁止用读取文件名、统计图片数量、识别文字或一张缩略总览图代替逐页看图。

- 查看整页时，检查页边距、标题和正文的相对位置、目录、页眉页脚、空白页、段落跨页和孤立标题。对照前后两页查看跨页表格、图题、表注和脚注是否分离。
- 放大到 200% 查看表格线宽、图中文字、公式上下标、正文引号和书目斜体。若细节仍看不清，用 PyMuPDF 的 `page.get_pixmap(dpi=300, clip=区域)` 从 PDF 重新截取局部并打开图片。逐项对照原页与校方样例，检查表格线条、遮挡、断字和缺字。
- 每页书目都要检查首行是否顶格、续行缩进是否一致、两端排版是否产生异常空隙、链接是否断开、页码是否放在卷期之后。对照原版 PDF 的栏和行，确认作者和题名属于同一条。核对同年字母后缀与正文，授权修改时同步处理。
- 将逐页观察写入 `review.json` 的 `ai_visual_review`。键为从 1 开始的 PDF 物理页码，值写明页面内容、检查位置、看到的具体情况和结论。空白页说明前后章节及原因。问题同步记入 `ai_text_review.unresolved`，修正后重新渲染并检查新版本。未查看的页面留空，报告的 `unreviewed_pages` 会列出页码。

## AI 阅读与脚本检查

每一轮都让 AI 和脚本独立检查同一份文档。渲染前检查排版稿，渲染后检查最终 DOCX 和 PDF。用新文件名保留每轮的记录。

1. 后台启动上面的 `validate_docx.py` 命令，将报告写入本轮目录。当前 AI 同时用 `inventory_docx.py` 读取本轮 DOCX，输出到 `reading.json`。AI 在阅读脚本报告之前，先独立写下发现。执行检查的 AI 就是当前助手，所有材料留在本地项目中。
2. AI 按文档顺序对照原稿逐段阅读 `paragraphs` 的 `text`，核对标题、正文、数字、图表、公式和引文。在最终 PDF 上逐页核实分页、缩进和斜体。原文是双栏 PDF 时，逐栏核对每条书目的起止位置，特别检查同一行的期刊名、卷期和页码顺序。
3. 文中每处引文都要找到文后条目，每条书目也要找到对应引文。按原稿逐一核对作者及排序、年份与字母后缀、题名、期刊名、卷期、页码、斜体和 DOI 或网址。查看 PDF 链接目标，保留链接中的连字符。题名内的年份范围保留原样。多音字、同年后缀及来源矛盾的记录要逐条查证。
4. 将独立阅读结果写入本轮 `review.json` 的 `ai_text_review`。在 `summary` 写明实际阅读范围、发现和依据。在 `references` 中用每条书目的 `plan_id` 作键，值为原稿页码或段落、可识别的作者年份、核对结果和必要的更正说明。无书目时使用空对象。把待查问题写入 `unresolved` 数组。逐条阅读后填写，禁止脚本批量代填。
5. 阅读脚本报告，逐项合并两路发现。若页码出现在期刊名之前，对照原页确认顺序。生成译文时在内容文件中按题名、期刊、卷期、页码、链接的顺序重排该条，重新标记期刊名和卷号的斜体区间。有分歧时查看原文和排版页面，记录判断依据。需要改文稿时保留原件，按授权修正后重做两路检查。最终用 `--review` 核验同一版本的记录。缺少 AI 记录、遗漏条目或存在待查问题时维持待复核状态。

## 校内检测与反复迭代

本地排版、实际渲染和检查结束后，先把本轮DOCX/PDF和检查结果交付用户，再让用户选择是否进行内网检测。检测是可选项，账号配置与上传都发生在用户选择之后。

- 用户自行检测：使用`references/site.json`中的公开入口自行上传。本轮检测结束后，用户可把DOCX、PDF或TXT报告放到P并告知路径，由代理分析报告和继续修改。
- Agent自动检测与收敛：用户一次性授权Agent在本任务中上传当前稿及后续修改稿。首次选择代传时运行 `python "S/scripts/site_check.py" --setup`，由用户输入账号、邮箱和入口；登录状态用 `--check` 验证。授权范围明确后运行：

```text
python "S/scripts/site_check.py" --upload "P/final.docx" --report-dir "P/site-report" --language 中文 --yes
```

获得连续上传授权后，Agent自行执行完整循环，不要求用户逐轮操作：

1. 上传当前DOCX并下载本轮报告，绑定该DOCX哈希。
2. 分析有效格式问题，回到本轮原始输入调整plan；需要文字格式修正时先记录前后对照。
3. 用新文件名生成DOCX，保存该轮未排版输入，重新执行结构检查和内容保真检查。
4. 用Word/WPS更新目录并渲染，复核实际分页、奇数页、声明同页、字体、图表和公式。
5. 本地复核通过后自动上传新版本，下载下一份报告并继续循环。

持续迭代，直到内网报告无有效格式错误，同时本地结构检查、内容保真和逐页复核通过。不得把同一版本重复上传冒充迭代，也不得擅自改动研究问题、数据、结果或引用来消除格式提示。缺少材料、必须让用户决定的正文改动、网站不可用或授权失效时，暂停并明确说明；其他格式问题由Agent继续处理，不因轮数增加而提前停止。每轮DOCX、报告和复核记录都要保留，最终交付无错版本及完整迭代记录。

用户选择不检测时，正常交付本地排版结果并注明“未进行内网检测”。网站报告与实际分页、内容保真共同判断，不能只凭网站结果宣布合格。

新写作需要封面时，默认使用`assets/cover-template.docx`首页模板，用户也可提供新版官方样例替换。以下命令提取首页校徽并在内容文件前加入检测兼容封面；已有封面须审阅后显式使用`--replace-cover`：

```text
python "S/scripts/make_cover.py" --content "P/content.json" --output "P/content-with-cover.json" --replace-cover --title "论文题目" --student-id "12位学号" --student-name "姓名" --advisor "导师姓名" --advisor-title "导师职称"
```

清点后须由代理审阅全文并编制plan，不能直接将suggested_role视为已确认角色。未决修订先由用户决定接受/拒绝范围，保留原件。旧DOC先转新DOCX并核对；扫描件须恢复结构并记录OCR不确定处。

渲染使用Word时将backend改为word。读取render-summary.json的final_directory，对其中updated.docx再次运行检查器（输出新报告）；它与rendered.pdf才是本轮复核对象。LibreOffice需明确可执行路径，目前仅做PDF渲染，另核对DOCX域缓存是否保存。目录缺域时由代理插入真实TOC，不手填页码。

反复修改时回到本轮原始输入调整plan，再生成新版本；不要直接将含旧BNU-psy-thesis定位书签的输出重新输入格式器。文本格式修正须先记录前后文本，在新副本执行，再重新清点并绑定新哈希。

完成逐页、引用和内容复核后，按本文件的记录格式填写review.json，以最终DOCX哈希绑定，执行：

```text
python "S/scripts/validate_docx.py" "P/final.docx" --plan "P/plan.json" --original "P/input.docx" --review "P/review.json" --rendered-pdf "P/rendered.pdf" --report "P/acceptance.json"
```

## 段落计划

`inventory_docx.py` 为 DOCX 每一段（含表格、文本框）生成稳定清点编号。建议角色仅用于协助判断；审阅全文后另写plan，不能直接把建议复制成已确认计划。

```json
{
  "profile": "bnu-psychology-2021",
  "input_sha256": "原始DOCX的SHA-256",
  "paragraphs": {
    "p00000": {"role": "cover_title"},
    "p00020": {"role": "heading1"},
    "p00021": {"role": "body", "spans": [{"start": 8, "end": 9, "italic": true}]},
    "p00080": {"role": "reference", "spans": [{"start": 40, "end": 54, "italic": true}]}
  },
  "tables": {"t00000": {"kind": "data", "header_rows": 1}}
}
```

全部有内容段落均需role，数据表需显式分类；空段落可保留。支持的role见profile.styles；data为三线统计表，form为开题表单，preserve保留自定义表布局并单独复核。字符区间是当前段落中纯文本的零基左闭右开范围，按Unicode字符计数，不包含域代码。先检查真实文本，再确定斜体字段或统计变量范围。对复杂超链接/域/公式段不能安全拆run时，引擎拒绝spans；用专门OOXML编辑保持所有非文本子节点，或在排版软件中修改，再重新清点与验证。

引擎添加 `bnu_psy_thesis_p00000` 等书签供检查器定位；这些是内部定位，不能用于伪造内容合格。输入哈希不一致说明计划已过期，重建计划。文本内容修改与格式修改分开：除内置直引号转弯引号外，引擎不重写文本。引号替换逐处记录在排版报告的`quote_changes`中，替换前后字符数一致，既有spans偏移不受影响。其他标题空格、标点等修改须记录明确的修改清单，用新副本修改，然后把该副本作为本次排版的原始输入，保存前后对照。

## 检查器

```text
python scripts/validate_docx.py final.docx --plan plan.json --original input.docx --report validation.json
```

返回0表示完整验收通过，1表示结构/内容保真错误，2表示仍待复核。`--structural-only`只适用于开发测试：可在结构通过时返回0，但report.ready_to_submit仍为false。`--mode partial`只能验证片段，不能宣称完整本科论文合格；`--mode proposal`不要求毕业论文前置部分。格式器也接受同名`--mode`参数，默认thesis。

格式器和检查器报告中的`component_reminders`列出缺少或未完整识别的论文大组块。完整论文交付时必须把这些提醒转告用户，措辞友好，不补造内容，不评价论文研究内容。`quote_changes`记录引号替换；检查报告的`checks.quotes_curly_and_fonts`确认可见文字没有直引号，且中英文弯引号字体正确。

## 新写作的内容文件

仅把用户确认的真实内容放入blocks，不自动补研究内容：

```json
{
  "blocks": [
    {"role": "cover_title", "text": "用户给定论文题目"},
    {"role": "toc_title", "text": "目  录"},
    {"type": "toc"},
    {"role": "heading1", "text": "1  前言"},
    {"role": "body", "text": "经过核对的正文内容。"},
    {"type": "table", "kind": "data", "header_rows": 1, "rows": [["变量", "结果"], ["用户提供的变量", "用户提供的真实值"]]}
  ]
}
```

```text
python scripts/build_docx.py content.json --output input.docx --plan plan.json
```

从原始论文 PDF 新建译文时，给 `build_docx.py` 和所有 `validate_docx.py` 命令加上 `--source-pdf 原文.pdf`，需要 PyMuPDF。生成脚本按作者、年份和题目排列连续且可识别的英文条目，展开 PDF 合字，修正页码范围符号。只有原 PDF 有唯一匹配链接时才按原链接恢复断行。AI 对照原始材料复核修改。已有 DOCX 保留原文与顺序，发现的文字问题单独列出。

上述只是结构示意，缺完整论文组件时检查器会报缺项。段落支持spans；image需要真实本地path、width_cm；formula接收已有可编辑OMML，不能用未解析的LaTeX冒充Word公式。

## Office更新后的保真

检查器允许Office重建自动目录缓存、重新编号样式及移动内部书签，也允许加入不改变数学表达式的空格式节点；这些需要按内容语义比较。排版器显式禁止Office压缩图片，并在Office保存后恢复原稿内嵌图片字节，同时保留更新后的目录和分页。正文、统计数值、公式运算结构、符号和图片字节仍独立核对。不能把重生成目录的正常文本变化误判为正文丢失，也不能用“软件正常化”解释真实数据改变。

## 实际渲染和复核

排版软件更新域可能重建目录缓存。渲染后重新清点缓存条目、核对其字体与段落；必要时再次排版并重渲染。不要以先前的目录缓存或先前截图验证修改后的文件。

复核记录示例，仅在实际完成检查后填写：

```json
{
  "docx_sha256": "最终DOCX的SHA-256",
  "rendered_pdf_sha256": "该版本渲染PDF的SHA-256",
  "reviewer": "实际复核者及日期",
  "ai_visual_review": {
    "1": "本页内容、具体位置和实际观察结果"
  },
  "ai_text_review": {
    "summary": "实际阅读范围、发现及核对依据",
    "references": {
      "p00080": "原稿页码或段落、作者年份、核对结果"
    },
    "unresolved": []
  },
  "checks": {
    "official_cover": true,
    "all_pages_visual": true,
    "physical_odd_pages": true,
    "toc_page_accuracy": true,
    "fonts_available": true,
    "citations_bijective": true,
    "reference_metadata_and_italics": true,
    "statistics_preserved": true,
    "figures_and_tables": true,
    "content_complete": true
  },
  "notes": "页数、核对方式、已修问题；无图表时注明为何该项不适用"
}
```

再次执行检查器加 `--review review.json --rendered-pdf rendered.pdf`，生成新的验收报告。复核者可以是实际完成检查的代理或人；不得把上述示例作为全true默认值。原稿缺内容、封面或引用信息，就维持待复核/缺项状态并说明所需材料。
