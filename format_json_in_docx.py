import os
import re
import json
from datetime import datetime

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt, RGBColor


def normalize_json_whitespace(s: str) -> str:
    """把 Word 里常见的奇怪空白字符替换成普通空格。"""
    if not isinstance(s, str):
        return s
    # 不间断空格 U+00A0
    s = s.replace("\u00a0", " ")
    return s.strip()


def try_parse_json(raw_text: str):
    """尝试解析 JSON"""
    cleaned = normalize_json_whitespace(raw_text)

    def _attempt(s: str):
        try:
            return json.loads(s)
        except Exception:
            return None

    # 直接尝试解析
    obj = _attempt(cleaned)
    if obj is not None:
        return True, obj

    # 修正右括号数量不平衡
    s = cleaned
    for _ in range(3):
        changed = False

        if s.count("}") > s.count("{"):
            idx = s.rfind("}")
            if idx != -1:
                s = s[:idx] + s[idx + 1:]
                changed = True

        if s.count("]") > s.count("["):
            idx = s.rfind("]")
            if idx != -1:
                s = s[:idx] + s[idx + 1:]
                changed = True

        if not changed:
            break

        obj = _attempt(s)
        if obj is not None:
            return True, obj

    # 修正常见“少逗号”的情况
    s2 = s
    for _ in range(3):
        new_s = re.sub(r'}(\s*)"', r'},\1"', s2, count=1)
        if new_s == s2:
            break
        s2 = new_s
        obj = _attempt(s2)
        if obj is not None:
            return True, obj

    # 还不行就算了，当成“伪 JSON”处理
    return False, cleaned


def looks_like_json(raw_text: str) -> bool:
    """判断是否像 JSON"""
    text = raw_text.strip()
    if not ((text.startswith("{") and text.endswith("}")) or
            (text.startswith("[") and text.endswith("]"))):
        return False
    return ":" in text


# ---- 颜色配置：字段和值不同色 ----
COLOR_FIELD = RGBColor(0x2E, 0x7D, 0x32)    # 绿色，字段
COLOR_VALUE = RGBColor(0x15, 0x5F, 0xC0)    # 蓝色，值
COLOR_NUMBER = RGBColor(0xF0, 0x40, 0x40)   # 红色，数字
COLOR_BOOL_NULL = RGBColor(0x6A, 0x1B, 0x9A) # 紫色，布尔值和null
COLOR_PUNCT = RGBColor(0x55, 0x55, 0x55)     # 深灰（括号/逗号/冒号）
COLOR_DEFAULT = RGBColor(0x33, 0x33, 0x33)   # 默认深色


def _add_run(paragraph, text: str, color: RGBColor):
    """在段落中添加一个设置好字体/颜色的 run。"""
    if not text:
        return None
    run = paragraph.add_run(text)
    font = run.font
    font.name = "Consolas"
    font.size = Pt(10)
    font.color.rgb = color
    return run


def write_json_to_cell(cell, obj, indent: int = 0):
    """
    把 Python 对象以 JSON 形式写入 cell（多行 + 语法高亮）。
    """
    # 清空 cell 原有内容
    for p in list(cell.paragraphs):
        p._element.getparent().remove(p._element)

    indent_unit = "  "

    def write_line(text_parts, level):
        paragraph = cell.add_paragraph()
        pf = paragraph.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        if level > 0:
            _add_run(paragraph, indent_unit * level, COLOR_DEFAULT)
        for text, color in text_parts:
            _add_run(paragraph, text, color)

    def render_inline(v):
        """为 JSON 值提供适当的颜色"""
        if isinstance(v, str):
            return [("\"", COLOR_PUNCT),
                    (v, COLOR_VALUE),
                    ("\"", COLOR_PUNCT)]
        elif isinstance(v, (int, float)):
            return [(str(v), COLOR_NUMBER)]
        elif isinstance(v, bool):
            return [(str(v).lower(), COLOR_BOOL_NULL)]
        elif v is None:
            return [("null", COLOR_BOOL_NULL)]
        else:
            return [(json.dumps(v, ensure_ascii=False), COLOR_DEFAULT)]

    def render(value, level):
        """递归渲染 JSON 对象"""
        if isinstance(value, dict):
            write_line([("{", COLOR_PUNCT)], level)
            items = list(value.items())
            for i, (k, v) in enumerate(items):
                parts = [
                    ("\"", COLOR_PUNCT),
                    (str(k), COLOR_FIELD),
                    ("\"", COLOR_PUNCT),
                    (": ", COLOR_PUNCT),
                ]
                if isinstance(v, (dict, list)):
                    write_line(parts, level + 1)
                    render(v, level + 1)
                else:
                    parts.extend(render_inline(v))
                    if i < len(items) - 1:
                        parts.append((",", COLOR_PUNCT))
                    write_line(parts, level + 1)
            write_line([("}", COLOR_PUNCT)], level)
        elif isinstance(value, list):
            write_line([("[", COLOR_PUNCT)], level)
            for i, item in enumerate(value):
                if isinstance(item, (dict, list)):
                    render(item, level + 1)
                    if i < len(value) - 1:
                        write_line([(",", COLOR_PUNCT)], level + 1)
                else:
                    parts = render_inline(item)
                    if i < len(value) - 1:
                        parts.append((",", COLOR_PUNCT))
                    write_line(parts, level + 1)
            write_line([("]", COLOR_PUNCT)], level)
        else:
            write_line(render_inline(value), level)

    render(obj, indent)


def write_colored_text_to_cell(cell, code_text: str):
    """处理 '伪 JSON' 并按关键词着色"""
    for p in list(cell.paragraphs):
        p._element.getparent().remove(p._element)

    text = code_text.replace("\u00a0", " ")
    lines = text.splitlines() or [""]

    for line in lines:
        paragraph = cell.add_paragraph()
        pf = paragraph.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)

        i = 0
        n = len(line)
        while i < n:
            ch = line[i]

            # 字符串
            if ch == '"':
                j = i + 1
                while j < n:
                    if line[j] == '"' and line[j - 1] != '\\':
                        j += 1
                        break
                    j += 1
                token = line[i:j] if j <= n else line[i:]
                _add_run(paragraph, token, COLOR_VALUE)
                i = j
                continue

            # 数字
            if ch.isdigit() or (ch == '-' and i + 1 < n and line[i + 1].isdigit()):
                j = i + 1
                while j < n and (line[j].isdigit() or line[j] in ".eE+-"):
                    j += 1
                token = line[i:j]
                _add_run(paragraph, token, COLOR_NUMBER)
                i = j
                continue

            # true / false / null
            if line.startswith("true", i):
                _add_run(paragraph, "true", COLOR_BOOL_NULL)
                i += 4
                continue
            if line.startswith("false", i):
                _add_run(paragraph, "false", COLOR_BOOL_NULL)
                i += 5
                continue
            if line.startswith("null", i):
                _add_run(paragraph, "null", COLOR_BOOL_NULL)
                i += 4
                continue

            # 标点
            if ch in "{}[]:,":
                _add_run(paragraph, ch, COLOR_PUNCT)
                i += 1
                continue

            # 其他字符
            _add_run(paragraph, ch, COLOR_DEFAULT)
            i += 1


def create_table_with_code(doc: Document, code_text: str,
                           is_real_json: bool = False, json_obj=None):
    """创建一个表格用于展示代码块"""
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)

    # 背景
    tcPr = cell._element.tcPr
    if tcPr is None:
        tcPr = cell._element.get_or_add_tcPr()
    # 浅灰背景
    shd = parse_xml(r'<w:shd {} w:fill="FAFAFA"/>'.format(nsdecls("w")))
    tcPr.append(shd)
    # 边框颜色同背景，基本看不出来
    tcBorders = parse_xml(r'''
    <w:tcBorders {}>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="FAFAFA" />
        <w:left w:val="single" w:sz="4" w:space="0" w:color="FAFAFA" />
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="FAFAFA" />
        <w:right w:val="single" w:sz="4" w:space="0" w:color="FAFAFA" />
    </w:tcBorders>'''.format(nsdecls("w")))
    tcPr.append(tcBorders)

    if is_real_json and json_obj is not None:
        write_json_to_cell(cell, json_obj, indent=0)
    else:
        write_colored_text_to_cell(cell, code_text)

    return table


def process_elements(elements, doc: Document):
    """处理段落中的 JSON"""
    paragraphs = list(elements)

    capturing = False
    json_str = ""
    json_paragraphs = []
    curly_depth = 0
    square_depth = 0

    for para in paragraphs:
        text = para.text
        for ch in text:
            # 正在捕获 JSON 时，确保当前段落在 json_paragraphs 中
            if capturing and para not in json_paragraphs:
                json_paragraphs.append(para)

            if ch == "{":
                if not capturing:
                    capturing = True
                    json_str = "{"
                    json_paragraphs = [para]
                    curly_depth = 1
                    square_depth = 0
                else:
                    json_str += ch
                    curly_depth += 1
            elif ch == "}":
                if capturing and curly_depth > 0:
                    json_str += ch
                    curly_depth -= 1
            elif ch == "[":
                if not capturing:
                    capturing = True
                    json_str = "["
                    json_paragraphs = [para]
                    square_depth = 1
                    curly_depth = 0
                else:
                    json_str += ch
                    square_depth += 1
            elif ch == "]":
                if capturing and square_depth > 0:
                    json_str += ch
                    square_depth -= 1
            else:
                if capturing:
                    json_str += ch

            # 一个完整 JSON 结束
            if capturing and curly_depth == 0 and square_depth == 0:
                candidate = json_str

                if looks_like_json(candidate):
                    ok, parsed_or_text = try_parse_json(candidate)
                    if ok:
                        print(f"格式化 JSON（含高亮）成功：{str(parsed_or_text)[:40]}...")
                        new_table = create_table_with_code(
                            doc,
                            code_text="",
                            is_real_json=True,
                            json_obj=parsed_or_text,
                        )
                    else:
                        print(f"无法严格解析为 JSON，但仍按代码处理：{candidate[:40]}...")
                        new_table = create_table_with_code(
                            doc,
                            code_text=parsed_or_text,
                            is_real_json=False,
                        )

                    # 在第一个相关段落之后插入“代码区域”
                    first_p = json_paragraphs[0]._element
                    parent = first_p.getparent()
                    if parent is not None:
                        parent.insert(parent.index(first_p) + 1, new_table._element)
                    else:
                        print("⚠️ first_p 的 parent 为 None，附加到文档末尾。")
                        doc._element.body.append(new_table._element)

                    # 删除所有包含该 JSON 的原始段落（包括最后一行的 `}`）
                    for p in json_paragraphs:
                        p_elm = p._element
                        p_parent = p_elm.getparent()
                        if p_parent is not None:
                            p_parent.remove(p_elm)
                else:
                    print(f"略过非 JSON 片段：{candidate[:40]}...")

                # 重置状态
                capturing = False
                json_str = ""
                json_paragraphs = []
                curly_depth = 0
                square_depth = 0

        # 行结束时，如果还在捕获，确保当前段落已加入列表（再保险）
        if capturing and para not in json_paragraphs:
            json_paragraphs.append(para)


def process_document(doc_path: str, save_path: str):
    doc = Document(doc_path)

    # 顶层段落
    process_elements(doc.paragraphs, doc)

    # 表格单元格中的段落
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.paragraphs:
                    process_elements(cell.paragraphs, doc)

    doc.save(save_path)
    print(f"处理完成，已保存到：{save_path}")


if __name__ == "__main__":
    # 原始文件
    doc_path = r"D:\*.docx"

    # 输出目录
    out_dir = r"D:\输出"
    os.makedirs(out_dir, exist_ok=True)

    # 带时间戳的输出文件名
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = os.path.splitext(os.path.basename(doc_path))[0]
    save_path = os.path.join(out_dir, f"{base_name}-JSON排版-{ts}.docx")

    process_document(doc_path, save_path)
