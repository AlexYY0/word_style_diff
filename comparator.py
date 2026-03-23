import difflib
import re
import traceback
from collections import defaultdict

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


def get_resolved_font_properties(run, paragraph):
    """Resolve font properties for a run, considering inheritance from paragraph style."""
    font = run.font
    style_font = paragraph.style.font

    # Helper to get property or fallback to style
    def get_prop(run_val, style_val):
        return run_val if run_val is not None else style_val

    # Size (Pt)
    size = get_prop(font.size, style_font.size)

    # Name
    name = get_prop(font.name, style_font.name)

    # Color (RGB)
    color = font.color.rgb if font.color and font.color.rgb is not None else style_font.color.rgb

    # Bold and Italic
    bold = get_prop(font.bold, style_font.bold)
    italic = get_prop(font.italic, style_font.italic)

    return (size, name, color, bold, italic)

def get_resolved_paragraph_properties(paragraph):
    """Extract resolved paragraph-level properties."""
    pf = paragraph.paragraph_format

    alignment = pf.alignment
    line_spacing = pf.line_spacing
    first_line_indent = pf.first_line_indent

    return (alignment, line_spacing, first_line_indent)

def get_all_properties(paragraph):
    """提取段落中已解析的字体属性和段落属性。"""
    run_props = []
    for run in paragraph.runs:
        if run.text.strip():  # Skip empty runs
            run_props.append(get_resolved_font_properties(run, paragraph))

    para_props = get_resolved_paragraph_properties(paragraph)
    return {"run_properties": set(run_props), "paragraph_properties": para_props}

def get_current_heading(element):
    """向上查找最近的 Heading 标题。"""
    curr = element
    while curr:
        if isinstance(curr, type(element)) and hasattr(curr, 'style') and 'Heading' in curr.style.name:
            return curr.text.strip()
        # 这里需要更智能的遍历，python-docx 的遍历结构比较复杂
        # 简单方案：在主文档中寻找该元素前面的 Heading
        curr = curr.previous_paragraph if hasattr(curr, 'previous_paragraph') else None
    return "Root"

def build_style_reference(doc):
    """Build a reference map of {style_name: ...} and {(heading, rows, cols): [table_data, ...]} ."""
    style_ref = defaultdict(dict)
    style_ref_table = {}
    style_ref_heading = {}
    current_heading = "Root"
    heading_text_num = "0"

    # 遍历文档体
    for element in doc.element.body:
        if element.tag.endswith('p'):
            p = Paragraph(element, doc)
            if 'Heading' in p.style.name:
                current_heading = p.text.strip()
                heading_text_num = get_heading_text_num(current_heading)
                # 存储标题样式
                heading_props = get_all_properties(p)
                if current_heading not in style_ref_heading:
                    style_ref_heading[current_heading] = {"run_properties": set(), "paragraph_properties": set()}
                style_ref_heading[current_heading]["run_properties"].update(heading_props["run_properties"])
                style_ref_heading[current_heading]["paragraph_properties"].add(heading_props["paragraph_properties"])
                if p.style.name not in style_ref_heading:
                    style_ref_heading[p.style.name] = {"run_properties": set(), "paragraph_properties": set()}
                style_ref_heading[p.style.name]["run_properties"].update(heading_props["run_properties"])
                style_ref_heading[p.style.name]["paragraph_properties"].add(heading_props["paragraph_properties"])
            else:
                # 存储段落样式
                style_name = p.style.name
                props = get_all_properties(p)
                if style_name not in style_ref[heading_text_num]:
                    style_ref[heading_text_num][style_name] = {"run_properties": set(), "paragraph_properties": set()}
                style_ref[heading_text_num][style_name]["run_properties"].update(props["run_properties"])
                style_ref[heading_text_num][style_name]["paragraph_properties"].add(props["paragraph_properties"])
                if style_name not in style_ref:
                    style_ref[style_name] = {"run_properties": set(), "paragraph_properties": set()}
                style_ref[style_name]["run_properties"].update(props["run_properties"])
                style_ref[style_name]["paragraph_properties"].add(props["paragraph_properties"])
        elif element.tag.endswith('tbl'):
            table = Table(element, doc)
            rows = len(table.rows)
            cols = len(table.rows[0].cells) if rows > 0 else 0

            table_name = get_table_caption(table, doc)

            # key = (current_heading, table_name, cols)
            key = (table_name, cols)

            table_data = {}
            for r_idx, row in enumerate(table.rows):
                for c_idx, cell in enumerate(row.cells):
                    for p in cell.paragraphs:
                        if p.text.strip():
                            props = get_all_properties(p)
                            if (r_idx, c_idx) not in table_data:
                                table_data[(r_idx, c_idx)] = {"run_properties": set(), "paragraph_properties": set()}
                            table_data[(r_idx, c_idx)]["run_properties"].update(props["run_properties"])
                            table_data[(r_idx, c_idx)]["paragraph_properties"].add(props["paragraph_properties"])

            if key not in style_ref_table:
                style_ref_table[key] = []
            style_ref_table[key].append(table_data)
    return style_ref_heading, style_ref, style_ref_table



def compare_documents(template_path, filled_path):
    try:
        doc_template = Document(template_path)
        doc_filled = Document(filled_path)
        discrepancies = []

        # 1. Build Style Reference (使用新的智能结构)
        style_ref_heading, style_ref, style_ref_table = build_style_reference(doc_template)

        # 2. Compare against Style Reference
        current_heading = "Root"
        heading_text_num = "0"
        table_instance_tracker = {} # (heading, rows, cols) -> count
        para_instance_tracker = {} # heading -> count

        para_iter = iter(doc_filled.paragraphs)
        table_iter = iter(doc_filled.tables)

        for element in doc_filled.element.body:
            if element.tag.endswith('p'):
                p = next(para_iter)
                if 'Heading' in p.style.name:
                    current_heading = p.text.strip()
                    heading_text_num = get_heading_text_num(current_heading)
                    para_instance_tracker[current_heading] = 0 # 切换章节，段落计数重置

                    # Heading样式判断
                    heading_actual_props = get_all_properties(p)
                    if current_heading in style_ref_heading:
                        standard_ref_heading = style_ref_heading[current_heading]
                    else:
                        standard_ref_heading = style_ref_heading[p.style.name]

                    heading_discrepancies_found = []
                    if not heading_actual_props["run_properties"].issubset(standard_ref_heading["run_properties"]):
                        heading_discrepancies_found.append("字体属性不匹配")
                    if heading_actual_props["paragraph_properties"] not in standard_ref_heading["paragraph_properties"]:
                        heading_discrepancies_found.append("标题属性不匹配")

                    if heading_discrepancies_found:
                        discrepancies.append(
                            f"【标题差异】\n"
                            f"  - 章节: {current_heading}\n"
                            f"  - 内容: '{p.text.strip()[:20]}...'\n"
                            f"  - 差异: {'，'.join(heading_discrepancies_found)}。\n"
                        )
                else:
                    para_instance_tracker[current_heading] = para_instance_tracker.get(current_heading, 0) + 1
                    para_count = para_instance_tracker[current_heading]

                    # 段落对比逻辑 (保持不变)
                    style_name = p.style.name
                    actual_props = get_all_properties(p)

                    discrepancies_found = []
                    standard_ref = None
                    checked_heading = []
                    if style_name in style_ref[heading_text_num]:
                        checked_heading.append(heading_text_num)
                        standard_ref = style_ref[heading_text_num][style_name]
                        if not actual_props["run_properties"].issubset(standard_ref["run_properties"]):
                            discrepancies_found.append("字体属性不匹配")
                        if actual_props["paragraph_properties"] not in standard_ref["paragraph_properties"]:
                            discrepancies_found.append("段落属性不匹配")
                    # 获取堂兄弟节点
                    if standard_ref is None or len(discrepancies_found) > 0:  # 重新判断
                        cousin_levels = get_cousin_levels(heading_text_num)
                        for cousin_level in cousin_levels:
                            if style_name in style_ref[cousin_level]:
                                checked_heading.append(cousin_level)
                                discrepancies_found.clear()  # 清空，重新判断
                                standard_ref = style_ref[cousin_level][style_name]
                                if not actual_props["run_properties"].issubset(standard_ref["run_properties"]):
                                    discrepancies_found.append("字体属性不匹配")
                                if actual_props["paragraph_properties"] not in standard_ref["paragraph_properties"]:
                                    discrepancies_found.append("段落属性不匹配")
                                break
                    # 获取兄弟节点
                    if standard_ref is None or len(discrepancies_found) > 0:
                        brother_levels = get_brother_levels(heading_text_num)
                        for brother_level in brother_levels:
                            if style_name in style_ref[brother_level]:
                                checked_heading.append(brother_level)
                                discrepancies_found.clear()  # 清空，重新判断
                                standard_ref = style_ref[brother_level][style_name]
                                if not actual_props["run_properties"].issubset(standard_ref["run_properties"]):
                                    discrepancies_found.append("字体属性不匹配")
                                if actual_props["paragraph_properties"] not in standard_ref["paragraph_properties"]:
                                    discrepancies_found.append("段落属性不匹配")
                                break
                    # 获取祖父节点
                    if standard_ref is None or len(discrepancies_found) > 0:
                        grandfather_levels = get_grandfather_levels(heading_text_num)
                        for grandfather_level in grandfather_levels:
                            if style_name in style_ref[grandfather_level]:
                                checked_heading.append(grandfather_level)
                                discrepancies_found.clear()  # 清空，重新判断
                                standard_ref = style_ref[grandfather_level][style_name]
                                if not actual_props["run_properties"].issubset(standard_ref["run_properties"]):
                                    discrepancies_found.append("字体属性不匹配")
                                if actual_props["paragraph_properties"] not in standard_ref["paragraph_properties"]:
                                    discrepancies_found.append("段落属性不匹配")
                                break
                    # 全局样式
                    if standard_ref is None:
                        if style_name in style_ref:
                            global_check = True
                            standard_ref = style_ref[style_name]
                            if not actual_props["run_properties"].issubset(standard_ref["run_properties"]):
                                discrepancies_found.append("字体属性不匹配")
                            if actual_props["paragraph_properties"] not in standard_ref["paragraph_properties"]:
                                discrepancies_found.append("段落属性不匹配")


                    if discrepancies_found:
                        discrepancies.append(
                            f"【段落差异】\n"
                            f"  - 章节: {current_heading}\n"
                            f"  - 位置: 第{para_count}个段落 (样式: {style_name})\n"
                            f"  - 内容: '{p.text.strip()[:20]}...'\n"
                            f"  - 差异: {'，'.join(discrepancies_found)}。\n"
                        )
                    else:
                        if len(checked_heading) > 1:
                            discrepancies.append(
                                f"【请注意】：虽然没有检测到差异，但该段落与标准文档的{'、'.join(checked_heading[:-1])}样式存在差异，但与标准文档的{checked_heading[-1]}样式一致。\n"
                                f"  - 章节: {current_heading}\n"
                                f"  - 位置: 第{para_count}个段落 (样式: {style_name})\n"
                                f"  - 内容: '{p.text.strip()[:20]}...'\n"
                                f"  - 差异: {'，'.join(discrepancies_found)}。\n"
                            )
            elif element.tag.endswith('tbl'):
                table = next(table_iter)
                rows = len(table.rows)
                cols = len(table.rows[0].cells) if rows > 0 else 0

                table_name = get_table_caption(table, doc_filled)

                # key = (current_heading, rows, cols)
                max_match = (0, None)
                for style_key, table_data_list in style_ref_table.items():
                    # 最长公共子串（LCS）
                    matcher = difflib.SequenceMatcher(None, style_key[0], table_name)
                    match = matcher.find_longest_match(0, len(style_key[0]), 0, len(table_name))
                    if match.size > max_match[0]:
                        max_match = (match.size, style_key)
                # key = key if key else list(style_ref_table.keys())[0]
                if max_match[1] is None:
                    continue
                key = max_match[1]

                # 获取当前表是该结构下的第几个
                count = table_instance_tracker.get(current_heading, 0)

                template_tables = style_ref_table[key]
                standard_table_data = template_tables[0]

                for r_idx, row in enumerate(table.rows):
                    for c_idx, cell in enumerate(row.cells):
                        for p_f in cell.paragraphs:
                            if p_f.text.strip():
                                actual_props = get_all_properties(p_f)

                                if (r_idx, c_idx) in standard_table_data:
                                    standard_cell_data = standard_table_data[(r_idx, c_idx)]
                                    # 表格差异对比
                                    diffs = []
                                    if not actual_props["run_properties"].issubset(standard_cell_data["run_properties"]):
                                        diffs.append("字体属性不匹配")
                                    if actual_props["paragraph_properties"] not in standard_cell_data["paragraph_properties"]:
                                        diffs.append("段落属性不匹配")

                                    if diffs:
                                        discrepancies.append(
                                            f"【表格差异】\n"
                                            f"  - 章节: {current_heading}\n"
                                            f"  - 位置: 第{count+1}个表格，行{r_idx+1}，列{c_idx+1}\n"
                                            f"  - 内容: '{p_f.text.strip()[:20]}...'\n"
                                            f"  - 差异: {'，'.join(diffs)}。\n"
                                        )

                # 更新表实例计数
                table_instance_tracker[current_heading] = count + 1

        return "\n".join(discrepancies) if discrepancies else "未发现格式差异。"
    except Exception as e:
        # 获取详细日志堆栈
        traceback.print_exc()
        return f"发生错误: {e}"

def reset_level(level):
    """
    把字符串序号升级，重置为1
    - 10 -> 1
    - 10.10 -> 10.1
    - 10.10.10 -> 10.10.1
    - 10.10.10.10 -> 10.10.10.1
    :param level: 字符串序号
    :return: 重置后的字符串序号
    """
    return re.sub(r'(\d+)(?=[^.]*$)', '1', level)

def high_level(s):
    """
    把字符串序号升级，变成高位，并且最后一位置为1
    - 10.10 -> 1
    - 10.10.10 -> 10.1
    - 10.10.10.10 -> 10.10.1
    :param s: 字符串序号
    :return: 字符串序号升级
    """
    parts = s.split('.')
    # 保留前 len(parts)-2 段，并添加 '1'
    return '.'.join(parts[:-2] + ['1'])

def get_cousin_levels(level):
    """
    获取堂兄弟级序号列表
    :param level: 字符串序号
    :return: 堂兄弟级序号
    """
    try:
        # 分割字符串
        parts = level.split('.')
        if len(parts) == 3:
            return [f'{parts[0]}.{i}.{parts[2]}' for i in range(int(parts[1]) - 1, 0, -1)]
        elif len(parts) == 2:
            return [f'{i}.{parts[1]}' for i in range(int(parts[0]) - 1, 0, -1)]
        elif len(parts) == 1:
            return [f'{i}' for i in range(int(parts[0]) - 1, 0, -1)]
    except Exception as e:
        return level


def get_brother_levels(level):
    """
    获取兄弟级序号列表
    :param level: 字符串序号
    :return: 兄弟级序号
    """
    try:
        # 分割字符串
        parts = level.split('.')
        if len(parts) == 3:
            return [f'{parts[0]}.{parts[1]}.{i}' for i in range(int(parts[2]) - 1, 0, -1)]
        elif len(parts) == 2:
            return [f'{parts[0]}.{i}' for i in range(int(parts[1]) - 1, 0, -1)]
        elif len(parts) == 1:
            return [f'{i}' for i in range(int(parts[0]) - 1, 0, -1)]
    except:
        return level


def get_grandfather_levels(level):
    """
    获取祖父级序号列表
    :param level: 字符串序号
    :return: 祖父级序号
    """
    try:
        # 分割字符串
        parts = level.split('.')
        if len(parts) == 3:
            return [f'{i}.{parts[1]}.{parts[2]}' for i in range(int(parts[0]) - 1, 0, -1)]
        elif len(parts) == 2:
            return [f'{i}.{parts[1]}' for i in range(int(parts[0]) - 1, 0, -1)]
        elif len(parts) == 1:
            return [f'{i}' for i in range(int(parts[0]) - 1, 0, -1)]
    except Exception as e:
        return level


def get_heading_text_num(text):
    """
    获取标题前面的序号
    :param text: 标题
    :return: 标题前面的序号 或 标题
    """
    match = re.match(r'^([\d.]+)', text)
    if match:
        return match.group(1)
    return text

def get_table_caption(table, doc):
    """获取表格上方的标题（caption）。"""
    # 获取表格的前一个兄弟元素
    prev = table._tbl.getprevious()
    while prev is not None:
        if prev.tag.endswith('p'):  # 是段落
            p = Paragraph(prev, doc)
            text = p.text.strip()
            # 如果段落文本以"表"开头，很可能是表格标题
            if text.startswith('表') or '表' in text:
                return text
            # 如果遇到了其他内容（非空段落），停止查找
            if text:
                return ''
        prev = prev.getprevious()
    return ''

if __name__ == '__main__':
    print(high_level('10'))
    print(high_level('10.10'))
    print(high_level('10.10.10'))
    print(high_level('10.10.10.10'))
    print('------------------------')
    print(reset_level('10'))
    print(reset_level('10.10'))
    print(reset_level('test'))
    print('------------------------')
    print(get_cousin_levels('10.10.10'))
    print(get_cousin_levels('10.10'))
    print(get_cousin_levels('10'))
    print(get_cousin_levels('标题'))
    print('------------------------')
    print(get_brother_levels('10.10.10'))
    print(get_brother_levels('10.10'))
    print(get_brother_levels('10'))
    print(get_brother_levels('标题'))
    print('------------------------')
    print(get_grandfather_levels('10.10.10'))
    print(get_grandfather_levels('10.10'))
    print(get_grandfather_levels('10'))
    print(get_grandfather_levels('标题'))
