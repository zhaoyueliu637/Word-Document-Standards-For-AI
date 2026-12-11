# Word 实现参考

## 字体、颜色和继承

- 在 `w:rFonts` 中设置 `w:eastAsia` 为 `SimSun` 或 `SimHei`，将 `w:ascii`、`w:hAnsi`、`w:cs` 设置为 `Times New Roman`。`python-docx` 的 `font.name` 只设置 `ascii` 和 `hAnsi`。设置显式字体时一并清除对应的 `asciiTheme`、`hAnsiTheme`、`eastAsiaTheme` 和 `cstheme`。中英混排的标点或非中文东亚文字显示异常时，按语言拆分对应文字运行，并核实字体具备所需字形。[Microsoft Open XML 字体属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.runfonts)
- 使用 `w:color w:val="000000"`，清除主题色及 `themeTint`、`themeShade`。从文档默认和实际用到的段落样式入手，再检查继承、链接样式、字符样式、表格条件样式和直接格式。粗体、斜体和强调等字符样式可以继承所在段落的字体，避免把标题里的局部强调改回宋体。[Microsoft Open XML 文字颜色](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.color)
- 在新文档中，移除空白模板给标题带入的装饰性主题色边框，保留模板要求的边框，并检查表头底纹和对比度。列表标记可由 `numbering.xml` 的 `w:lvl/w:rPr` 单独控制。数字编号采用 Times New Roman，项目符号保留能正确显示标记的字形。在应用样式时检查链接的 `Hyperlink`、`FollowedHyperlink` 和链接内部运行。需要统一黑色时保留下划线与原链接关系。题注、页码字段结果和自动目录也可有自己的样式和颜色。
- 中文正文首行使用 `w:ind w:firstLineChars="200"` 表示 2 字符。应用前清理该段落样式中冲突的首行或悬挂缩进属性。优先按字符设置，工具仅支持固定长度时，12 磅正文可用约 24 磅作近似值并查看成品。[Microsoft Open XML 字符缩进](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.indentation.firstlinechars)
- 局部修订带超链接、域或修订标记的段落时，在 Word 中编辑对应文字，或只修改 XML 中目标文字节点。`python-docx` 给 `paragraph.text` 整段赋值会重建行内内容，导致原有格式和这些结构丢失。

## 文档属性

- 检查核心属性中的 `creator`、`lastModifiedBy`、`title`、`subject`、`description`（备注）、`keywords` 和 `category`。检查扩展属性中的 `Company`、`Manager`、`Template` 和 `Application`，以及自定义属性是否含工具插入的生成标识。默认留空可选人填字段，并清理本次生成自动带入的标识。保留正常文件结构和有明确用途的技术属性，核查修改后文件可正常打开。
- DOCX 的常见属性部件为 `docProps/core.xml`、`docProps/app.xml` 和 `docProps/custom.xml`。属性部件的实际位置可由包级关系确定。Word 的文档检查器可辅助查看属性和隐藏内容。按需移除具体属性，保留已有批注、修订及其它需要保留的内容。若删除整个可选部件，使用包感知工具维护关系与内容类型。[Microsoft Word 文档检查器](https://support.microsoft.com/en-us/office/collab-files/remove-hidden-data-and-personal-information-by-inspecting-documents-presentations-or-workbooks)
- 空白模板也可能带有默认备注、作者、旧时间戳和编辑器名称。检查最后一次保存的输出，包括转换器或编辑器最后写回的值。核查文档内具体可见内容和属性的存在情况，按实际检查结果描述交付状态。

## `python-docx` 示例

片段适用于从 `python-docx` 内置空白模板新建文档。把同样的写法用于实际用到的角色样式，按任务设置字号、段距、表格和页眉页脚。有实际模板或编辑已有文档时，按授权范围处理对应的样式和属性。日期和扩展属性的示例使用 `python-docx` 1.2 的底层接口，换用其他版本时重新核对保存结果。

```python
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.oxml import serialize_part_xml
from docx.oxml import parse_xml
from docx.oxml.ns import qn


def set_text_style(style, chinese_font):
    run_properties = style.element.get_or_add_rPr()
    fonts = run_properties.get_or_add_rFonts()
    for attribute in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme', 'hint'):
        fonts.attrib.pop(qn(f'w:{attribute}'), None)
    for attribute in ('ascii', 'hAnsi', 'cs'):
        fonts.set(qn(f'w:{attribute}'), 'Times New Roman')
    fonts.set(qn('w:eastAsia'), chinese_font)

    color = run_properties.get_or_add_color()
    for attribute in ('themeColor', 'themeTint', 'themeShade'):
        color.attrib.pop(qn(f'w:{attribute}'), None)
    color.set(qn('w:val'), '000000')


def omit_elements(root, tags):
    for tag in tags:
        element = root.find(tag)
        if element is not None:
            root.remove(element)


document = Document()
set_text_style(document.styles['Normal'], 'SimSun')
for name in ('Title', 'Heading 1', 'Heading 2', 'Heading 3'):
    set_text_style(document.styles[name], 'SimHei')

# python-docx 的空白模板可能带有默认作者和备注。
properties = document.core_properties
for name in ('author', 'last_modified_by', 'title', 'subject', 'comments',
             'keywords', 'category', 'content_status', 'identifier', 'version'):
    setattr(properties, name, '')

# 避免沿用空白模板的旧时间戳和编辑器信息。
omit_elements(properties._element, map(qn, ('dcterms:created', 'dcterms:modified')))
app_part = document.part.package.part_related_by(RT.EXTENDED_PROPERTIES)
app_properties = parse_xml(app_part.blob)
app_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
omit_elements(app_properties, (f'{{{app_ns}}}{name}' for name in (
    'Application', 'AppVersion', 'Template', 'Company', 'Manager',
)))
app_part._blob = serialize_part_xml(app_properties)
```

可用混排标题「项目报告 2026」和正文「样本 A 的通过率为 98.5%（试运行）。」抽查保存后的文档。核对汉字、数字、半角标点和全角标点的字体，抽查实际使用的表头、链接和页码，并单独核对 `docProps` 属性。
