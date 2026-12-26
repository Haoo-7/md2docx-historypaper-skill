# 踩坑记录（editor_sdk 通道 + 脚注处理）

全部在一次完整的投稿排版任务中实测踩过并解决。build_paper.py / postprocess.py 的代码已内置对应修复，此处记录原因，便于排查与迁移到其他工具链时避坑。

## editor_sdk（edsdk.py）的五个坑

1. **脚注编号格式工具不暴露**：①编号 + 每页重排只能保存后改 XML——sectPr 里写 `<w:footnotePr><w:numFmt w:val="decimalEnclosedCircle"/><w:numRestart w:val="eachPage"/></w:footnotePr>`（postprocess 第 3 步）。
2. **`doc_insert_footnote` 的 idx 是"插到该字符之前"**，且占位符会被脚注结构切成两段导致 `doc_find` 后续匹配不到（find 不跨结构边界）。解法：先 `doc_find_and_set(delete)` 删占位符，再在 token 原 begin 处插脚注。
3. **`doc_set_document_style` 的对齐映射有 bug**：jc 传 both/justify 都写成 `w:val="end"`（右对齐）。必须 XML 后处理改回 both（postprocess 第 1 步）。
4. **插入的正文 run 被显式写入 `rFonts ascii/hAnsi=SimSun`**，覆盖 docDefaults 的 Times New Roman，西文会变宋体。后处理把这两个槽换成 Times New Roman，eastAsia 保持宋体（postprocess 第 2 步）。标题/楷体的 run 自带全槽字体，不受影响。
5. **`doc_set_page_number` 必须传 `section_index`**，不传直接报错。

## 脚注 XML 的两个坑

6. **脚注 id 要从 2 开始**：Word 惯例 id=-1/0 留给 separator/continuationSeparator，必须补这两个条目，真实脚注 id 顺延 +2（document.xml 的引用和 footnotes.xml 的条目要同步改）。
7. **重建 footnotes.xml 必须整体生成**，不能逐条 regex 替换——id 顺延后新旧 id 碰撞，会互相覆盖（实测覆盖错过多条内容，逐条抽验"编号-内容"对应才发现）。

## 其他实测经验

8. `create_doc` / `save_file` 返回纯文本不是 JSON，解析要兼容（`file_id=` 正则 / "saved to"）。
9. `--json` 传含反斜杠的 Windows 路径会被 bash 吞转义，一律用 `--json-file` + 正斜杠路径。
10. 脚注文本 run SDK 默认给 Arial + sz18，字号恰好是小五但字体要换；`doc_insert_footnote` 的 content 只收纯文本，斜体只能后处理按登记的子串切 run。
11. 交付后用户可能在编辑器里改文档（删重复脚注、改页码、改措辞）——每轮问答前先重扒 docx 核对当前状态，别拿交付时的快照答话。
12. `doc_get_outline` 对不用 Heading 样式的文档返回空——本流程的标题是 Normal 段+显式字体，大纲为空是预期，验证用 XML 解包。
13. **后处理必须幂等**：脚注 id 顺延与 footnotes.xml 重建只能按"首次运行"做一次；postprocess.py 已加 separator 检测跳过重复重建。任何绕过脚本的手动 XML 编辑后再跑后处理，先确认文档状态。
14. **spec 不允许孤儿脚注**：build 只插入被引用的占位符，postprocess 按 spec 全量重建；两者基数必须一致，否则编号-内容整体错位。build 与 postprocess 均有断言拦截，看到断言消息先修 spec，不要手工改文档绕过。

## 验证

`scripts/verify_docx.py <docx> --spec <spec.json>` 固化了全部可机械判定项（zip、脚注标记与条目一一对应、id 从 2 开始、separator/①编号/每页重排、docDefaults 两端对齐+firstLineChars=200+TNR/宋体、无 SimSun 西文、脚注小五无 Arial、标题黑体居中无缩进、页脚 PAGE、无残留占位符、脚注数量/编号-内容/斜体数与 spec 一致）。退出码非 0 逐项修完再交付；之后再用 `scripts/strict_check_docx.py <docx>` 做 OOXML 包级严格校验，并在 Windows 下尽量用 Word COM 只读打开确认无损坏弹窗。

## OOXML 严格校验、精确页码与定稿保护（实测增补）

15. **`docProps/core.xml` 自闭合 `<dc:title/>` 导致重复 `<dc:title>`**：`python-docx` 默认模板自带空的自闭合 `<dc:title/>`，若代码用 `if "<dc:title>" in core` 判断会漏匹配并追加第二个 `<dc:title>`，违反 `CT_CoreProperties`（`maxOccurs="1"`），Microsoft Word 会直接弹出「发现无法读取的内容」（LibreOffice/WPS 常放行）。`scripts/build_paper_local.py` 已修复，交付前用 `scripts/strict_check_docx.py` 拦查。
16. **OOXML 子元素顺序与 `xmlns:r` 命名空间**：`<w:pPr>` 中 `w:keepNext` 须在 `spacing/ind/jc` **之前**、`w:jc` 须在 `spacing/ind` **之后**、`w:sectPr` 须在末尾；`<w:rPr>` 中 `w:i`/`w:iCs` 须位于 `w:rFonts` 与 `w:sz`/`w:szCs` **之间**；`<w:document>` 若缺 `xmlns:r`，写入 `footerReference`/`headerReference` 的 `r:id` 即成非良构 XML。
17. **脚注页码精确核定与 OCR/电子版陷阱**：
    - 禁止以全文页码范围（如 `第57—66页`、`pp. 3-43`）替代具体引证页码；每条事实、数据、引文须定位到原件实际印刷页；
    - 切忌把 PDF 页序当印刷页码，须从页眉/页脚计算偏移；警惕扫描 PDF 的 **OCR 页脚反序数字**（如 `'5 7'` 实为 `75`、`'8 5'` 实为 `58`）与**数字内部被插入空格**（如 `75. 37%`、`4 700 万`），检索前先正则消除数字间空白，存疑页渲染 PNG 目视核对；
    - 手术修改 `word/footnotes.xml` 时注意 `w:id` 因 `-1`/`0` 留给 separator 而从 `2` 起算（`fn N` 对应 `w:id = N+1`），切勿错位替换；
    - **原书附录确无印刷页码时直接写`附录一《……》`，无需特别标注`（无页码）`**；仅存无页码 `.epub` 电子版时不臆造纸书页码。
18. **定稿/过检正文保护与 `~$` 锁文件**：当用户明确已手动微调或通过 AI 检测（如朱雀），仅要求核定页码或改引文格式时，**严禁从 Markdown 重建**；直接解压修改 `word/footnotes.xml` 并断言 `word/document.xml` SHA-256 修改前后完全一致。写入前检查 `~$*.docx` 锁文件，若正被 Word 占用则另存新文件名，绝不强杀用户 Word 进程。
19. **Word COM 实测与 PowerShell 转义坑**：Windows 下用 `New-Object -ComObject Word.Application` 设 `Visible=$false`、`DisplayAlerts=0` 只读打开并调用 `ComputeStatistics`，可捕获 XML 脚本难察觉的 schema 弹窗；复杂 Python/PS 逻辑写入独立 `.py`/`.ps1` 文件并以 `python -X utf8` 运行，避免内联引号与 `$` 被 PowerShell 吞噬。
