import sys
from typing import Dict, List, Optional, Tuple
from copy import deepcopy

import mysql.connector
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.table import Table as DocxTable


def connect_mysql(host: str, port: int, user: str, password: str, database: str):
    return mysql.connector.connect(
        host=host,
        port=port,
        user=user,
        password=password,
        database=database,
        charset="utf8mb4",
        auth_plugin="mysql_native_password",
    )


def fetch_tables(cursor, schema: str) -> List[Dict]:
    sql = (
        "SELECT TABLE_ID, TABLE_SCHEMA, TABLE_NAME, TABLE_COMMENT, MODULE_NAME "
        "FROM t_table WHERE TABLE_SCHEMA=%s ORDER BY MODULE_NAME, TABLE_NAME"
    )
    cursor.execute(sql, (schema,))
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, row)) for row in cursor.fetchall()]


def fetch_columns(cursor, schema: str, table_name: str) -> List[Dict]:
    sql = (
        "SELECT TABLE_COLUMN_ID, TABLE_SCHEMA, TABLE_NAME, ORDINAL_POSITION, COLUMN_NAME, "
        "COLUMN_COMMENT, COLUMN_TYPE, COLUMN_KEY, IS_NULLABLE, COLUMN_DEFAULT, DATA_TYPE, "
        "CHAR_LEN, NUMERIC_PRECISION, NUMERIC_SCALE, CHARACTER_SET_NAME, COLLATION_NAME, EXTRA "
        "FROM t_table_column WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY ORDINAL_POSITION"
    )
    cursor.execute(sql, (schema, table_name))
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, row)) for row in cursor.fetchall()]


def fetch_indexes(cursor, schema: str, table_name: str) -> List[Dict]:
    sql = (
        "SELECT TABLE_INDEX_ID, TABLE_SCHEMA, TABLE_NAME, NON_UNIQUE, INDEX_NAME, SEQ_IN_INDEX, COLUMN_NAME "
        "FROM t_table_index WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY INDEX_NAME, SEQ_IN_INDEX"
    )
    cursor.execute(sql, (schema, table_name))
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, row)) for row in cursor.fetchall()]


def fetch_dictionaries(cursor) -> List[Dict]:
    sql = (
        "SELECT DIC_ID, DIC_CODE, DIC_NAME, DIC_TYPE_CODE, DIC_TYPE_NAME FROM t_table_dic "
        "ORDER BY DIC_TYPE_CODE, DIC_CODE"
    )
    cursor.execute(sql)
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, row)) for row in cursor.fetchall()]


def _insert_paragraph_after(paragraph, text: str = "", style: Optional[str] = None):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = paragraph._parent.add_paragraph()
    new_para._p = new_p
    if style:
        try:
            new_para.style = style
        except Exception:
            pass
    if text:
        run = new_para.add_run(text)
        run.font.size = Pt(10.5)
    return new_para


## 删除未使用的旧函数


## 删除未使用的旧函数


def _insert_paragraph_after_element(document: Document, element, text: str = "", style: Optional[str] = None):
    new_p = OxmlElement("w:p")
    element.addnext(new_p)
    new_para = document.add_paragraph()
    new_para._p = new_p
    if style:
        try:
            new_para.style = style
        except Exception:
            pass
    if text:
        run = new_para.add_run(text)
        run.font.size = Pt(10.5)
    return new_para


def find_paragraph_by_text(document: Document, keyword: str):
    for p in document.paragraphs:
        if p.text and keyword in p.text:
            return p
    return None


def _find_next_table_after_paragraph(document: Document, paragraph) -> Optional[DocxTable]:
    body = document.element.body
    elements = list(body.iterchildren())
    # locate paragraph element
    try:
        p_el = paragraph._p
    except Exception:
        return None
    found = False
    for el in elements:
        if el is p_el:
            found = True
            continue
        if not found:
            continue
        if el.tag == qn("w:tbl"):
            return DocxTable(el, document)
        # skip until first table
    return None


def group_by_module(tables: List[Dict]) -> Dict[str, List[Dict]]:
    grouped: Dict[str, List[Dict]] = {}
    for t in tables:
        module = t.get("MODULE_NAME") or "未分配模块"
        grouped.setdefault(module, []).append(t)
    return grouped


## 删除未使用的旧函数


def _el_to_paragraph(document: Document, el):
    from docx.text.paragraph import Paragraph
    return Paragraph(el, document)


def _el_to_table(document: Document, el):
    return DocxTable(el, document)


def _delete_table_body_rows_keep_header(table: DocxTable):
    # 保留第一行作为表头，删除后续所有行
    while len(table.rows) > 1:
        row = table.rows[1]
        row._tr.getparent().remove(row._tr)


## 删除未使用的旧函数


def _clone_table_after(document: Document, after_el, template_tbl_el):
    new_tbl_el = deepcopy(template_tbl_el)
    after_el.addnext(new_tbl_el)
    return _el_to_table(document, new_tbl_el), new_tbl_el


def _compute_length_text(col: Dict) -> str:
    # 从 COLUMN_TYPE 或 CHAR_LEN/NUMERIC_PRECISION/NUMERIC_SCALE 推导长度
    t = (col.get("COLUMN_TYPE") or "").lower()
    if "(" in t and ")" in t:
        try:
            length_text = t[t.index("(") + 1 : t.index(")")]
            # 若长度为纯数字，且大于2000，则用2000表示
            if length_text.isdigit() and int(length_text) > 2000:
                return "2000"
            return length_text
        except Exception:
            pass
    if col.get("DATA_TYPE", "").lower() in ("decimal", "numeric"):
        p = col.get("NUMERIC_PRECISION")
        s = col.get("NUMERIC_SCALE")
        if p is not None:
            return f"{p},{s or 0}"
    if col.get("CHAR_LEN") is not None:
        try:
            v = int(col.get("CHAR_LEN"))
            return "2000" if v > 2000 else str(v)
        except Exception:
            return str(col.get("CHAR_LEN"))
    if col.get("NUMERIC_PRECISION") is not None:
        try:
            v = int(col.get("NUMERIC_PRECISION"))
            return "2000" if v > 2000 else str(v)
        except Exception:
            return str(col.get("NUMERIC_PRECISION"))
    return ""


def _get_heading_level(paragraph) -> Optional[int]:
    try:
        name = paragraph.style.name or ""
    except Exception:
        name = ""
    name = str(name)
    if name.startswith("Heading"):
        parts = name.split()
        if len(parts) > 1 and parts[1].isdigit():
            return int(parts[1])
    if name.startswith("标题"):
        suffix = name.replace("标题", "").strip()
        if suffix.isdigit():
            return int(suffix)
    return None


def find_chapter_block(document: Document):
    body = document.element.body
    elements = list(body.iterchildren())

    start_idx = None
    start_level = None
    for i, el in enumerate(elements):
        if el.tag == qn("w:p"):
            p = _el_to_paragraph(document, el)
            lvl = _get_heading_level(p)
            txt = (p.text or "")
            if lvl == 3 and ("xx" in txt.lower()) and ("业务" in txt):
                start_idx = i
                start_level = 3
                break
    if start_idx is None:
        for i, el in enumerate(elements):
            if el.tag == qn("w:p"):
                p = _el_to_paragraph(document, el)
                txt = (p.text or "")
                if ("3.2.1" in txt) and ("业务" in txt):
                    start_idx = i
                    start_level = _get_heading_level(p) or 3
                    break
    if start_idx is None:
        raise RuntimeError("未找到模板章节：3.2.1.xx业务")

    collected = []
    end_idx = start_idx
    for j in range(start_idx, len(elements)):
        el = elements[j]
        if j > start_idx and el.tag == qn("w:p"):
            p = _el_to_paragraph(document, el)
            lvl = _get_heading_level(p)
            if lvl is not None and lvl <= start_level:
                break
        collected.append(el)
        end_idx = j
    return collected, elements[end_idx]


def delete_chapter_xx_business(document: Document):
    body = document.element.body
    elements = list(body.iterchildren())
    start_idx = None
    start_level = None

    # 找到“xx业务”起始段
    for i, el in enumerate(elements):
        if el.tag == qn("w:p"):
            p = _el_to_paragraph(document, el)
            txt = (p.text or "")
            low = txt.lower()
            lvl = _get_heading_level(p)
            if (lvl == 3 and "xx" in low and "业务" in txt):
                start_idx = i
                start_level = _get_heading_level(p) or 3
                break

    if start_idx is None:
        return False

    # 计算结束位置：下一个标题级别<=当前级别
    end_idx = start_idx
    for j in range(start_idx + 1, len(elements)):
        el = elements[j]
        if el.tag == qn("w:p"):
            p = _el_to_paragraph(document, el)
            lvl = _get_heading_level(p)
            if lvl is not None and lvl <= start_level:
                break
        end_idx = j

    # 删除该范围元素
    for k in range(start_idx, end_idx + 1):
        body.remove(elements[k])
    return True


def render_module(document: Document, anchor_para, module_name: str, module_tables: List[Dict], schema: str, cursor):
    # 整章克隆：先克隆模板“3.2.1.xx业务”章节
    chapter_block, chapter_end_el = find_chapter_block(document)
    anchor_el = anchor_para._p
    inserted = [deepcopy(el) for el in chapter_block]
    last = anchor_el
    for el in inserted:
        last.addnext(el)
        last = el

    from docx.text.paragraph import Paragraph
    # 第一个元素视为模块标题段
    module_title_p = Paragraph(inserted[0], document)
    module_title_p.clear()
    module_title_p.add_run(module_name)

    # 在该新章节范围内找示例子块（标题+两表）
    title_el = None
    field_tbl_el = None
    index_tbl_el = None
    for el in inserted:
        if el.tag == qn("w:p") and title_el is None:
            txt = (Paragraph(el, document).text or "").lower()
            if ("table_name" in txt) or ("表" in txt and "xx" in txt):
                title_el = el
        elif el.tag == qn("w:tbl") and title_el is not None and field_tbl_el is None:
            field_tbl_el = el
        elif el.tag == qn("w:tbl") and title_el is not None and field_tbl_el is not None and index_tbl_el is None:
            index_tbl_el = el
            break

    # 去掉字段表与索引表之间的空段落（如果模板中存在）
    if title_el is not None and field_tbl_el is not None and index_tbl_el is not None:
        cur = field_tbl_el.getnext()
        from docx.text.paragraph import Paragraph
        while cur is not None and cur != index_tbl_el:
            nxt = cur.getnext()
            if cur.tag == qn("w:p"):
                if (Paragraph(cur, document).text or "").strip() == "":
                    cur.getparent().remove(cur)
            cur = nxt

    # 如果没有示例子块，退回到简单插入模块标题
    if title_el is None or field_tbl_el is None or index_tbl_el is None:
        # 返回一个新的空段落作为锚点，避免追加到文档末尾
        return _insert_paragraph_after(anchor_para, "", style=None)

    sample_sub = [title_el, field_tbl_el, index_tbl_el]
    anchor_in_chapter = index_tbl_el

    for idx_t, t in enumerate(module_tables):
        if idx_t == 0:
            cur_title_el = title_el
            cur_field_tbl_el = field_tbl_el
            cur_index_tbl_el = index_tbl_el
        else:
            new_els = []
            for el in sample_sub:
                new_el = deepcopy(el)
                anchor_in_chapter.addnext(new_el)
                new_els.append(new_el)
                anchor_in_chapter = new_el
            # 无空段，按顺序获取
            cur_title_el, cur_field_tbl_el, cur_index_tbl_el = new_els[0], new_els[1], new_els[2]

        # 标题：使用 TABLE_COMMENT，若为空则用 TABLE_NAME；在后面追加【table_name】
        tp = Paragraph(cur_title_el, document)
        tp.clear()
        base_title = str(t.get("TABLE_COMMENT") or t.get("TABLE_NAME") or "")
        table_name_suffix = f"【{t.get('TABLE_NAME', '')}】" if t.get("TABLE_NAME") else ""
        tp.add_run(f"{base_title} {table_name_suffix}".strip())

        # 字段
        field_tbl = _el_to_table(document, cur_field_tbl_el)
        _delete_table_body_rows_keep_header(field_tbl)
        # 读取表头，动态匹配列位置（兼容去掉“主键/备注”的情况）
        header_cells = field_tbl.rows[0].cells if field_tbl.rows else []
        headers = [c.text.strip() for c in header_cells]
        def idx_of(keyword: str):
            for i, h in enumerate(headers):
                if keyword in (h or ""):
                    return i
            return None
        idx_name = idx_of("字段名")
        idx_comment = idx_of("字段说明")
        idx_type = idx_of("类型")
        idx_len = idx_of("长度")
        idx_nullable = idx_of("可空")
        idx_pk = idx_of("主键")
        idx_remark = idx_of("备注")

        # 头部对齐：类型/长度/可空 居中
        for idx in [idx_type, idx_len, idx_nullable]:
            if idx is not None and idx < len(header_cells):
                for p in header_cells[idx].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        cols = fetch_columns(cursor, schema, t["TABLE_NAME"])
        for col in cols:
            row = field_tbl.add_row()
            cells = row.cells
            if idx_name is not None and idx_name < len(cells):
                cells[idx_name].text = str(col.get("COLUMN_NAME", ""))
            if idx_comment is not None and idx_comment < len(cells):
                cells[idx_comment].text = str(col.get("COLUMN_COMMENT", "") or "")
            if idx_type is not None and idx_type < len(cells):
                cells[idx_type].text = str(col.get("DATA_TYPE", "") or col.get("COLUMN_TYPE", ""))
                for p in cells[idx_type].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if idx_len is not None and idx_len < len(cells):
                cells[idx_len].text = _compute_length_text(col)
                for p in cells[idx_len].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if idx_nullable is not None and idx_nullable < len(cells):
                cells[idx_nullable].text = "是" if str(col.get("IS_NULLABLE", "")).upper() == "YES" else "否"
                for p in cells[idx_nullable].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if idx_pk is not None and idx_pk < len(cells):
                cells[idx_pk].text = "是" if str(col.get("COLUMN_KEY", "")).upper() == "PRI" else "否"
            if idx_remark is not None and idx_remark < len(cells):
                cells[idx_remark].text = ""

        # 根据新的示例表布局调整列宽（将“字段说明”移动到最后且更宽）
        try:
            # 预设各列宽度（厘米）；不存在的列将被忽略
            width_map = {}
            if idx_name is not None:
                width_map[idx_name] = 3.5
            if idx_type is not None:
                width_map[idx_type] = 3.0
            if idx_len is not None:
                width_map[idx_len] = 2.5
            if idx_nullable is not None:
                width_map[idx_nullable] = 2.0
            if idx_pk is not None:
                width_map[idx_pk] = 2.0
            if idx_remark is not None:
                width_map[idx_remark] = 3.0
            if idx_comment is not None:
                # “字段说明”列位于最后，给予更宽的空间
                width_map[idx_comment] = 8.0

            # 为表头和所有数据行设置列宽
            for col_idx, w_cm in width_map.items():
                for r in field_tbl.rows:
                    try:
                        r.cells[col_idx].width = Cm(w_cm)
                    except Exception:
                        pass
        except Exception:
            # 容错：不同模板可能不支持直接设置宽度
            pass

        # 索引
        indexes = fetch_indexes(cursor, schema, t["TABLE_NAME"])
        idx_map: Dict[str, Dict[str, any]] = {}
        for ix in indexes:
            name = ix["INDEX_NAME"]
            item = idx_map.setdefault(name, {"NON_UNIQUE": ix.get("NON_UNIQUE", "0"), "COLUMNS": []})
            item["COLUMNS"].append(ix["COLUMN_NAME"])
        idx_tbl = _el_to_table(document, cur_index_tbl_el)
        _delete_table_body_rows_keep_header(idx_tbl)
        if not idx_map:
            row = idx_tbl.add_row()
            row.cells[0].text = "无"
            row.cells[1].text = ""
            row.cells[2].text = ""
        else:
            # 将 PRIMARY 放在第一行，其余按名称排序
            ordered_names = sorted(idx_map.keys(), key=lambda n: (0 if n.upper() == "PRIMARY" else 1, n))
            for name in ordered_names:
                val = idx_map[name]
                row = idx_tbl.add_row()
                if name.upper() == "PRIMARY":
                    idx_type = "主键"
                else:
                    idx_type = "唯一" if str(val["NON_UNIQUE"]) in ("0", "False", "false") else "普通"
                row.cells[0].text = idx_type
                row.cells[1].text = name
                row.cells[2].text = ", ".join(val["COLUMNS"])

    # 在本章节最后一个元素后插入一个空段落，作为下一模块的锚点
    new_anchor = _insert_paragraph_after_element(document, anchor_in_chapter, "", style=None)
    return new_anchor


def export_to_word(template_path: str, output_path: str, db_cfg: Dict[str, str], schema: str):
    doc = Document(template_path)

    anchor = find_paragraph_by_text(doc, "物理结构设计")
    if anchor is None:
        # 若未找到，退化为文档末尾
        anchor = doc.add_paragraph("物理结构设计")
    # 在“物理结构设计”后创建一个锚点占位段落，所有模块都插到这里之后
    anchor = _insert_paragraph_after(anchor, "", style=None)

    conn = connect_mysql(
        host=db_cfg["host"],
        port=int(db_cfg["port"]),
        user=db_cfg["user"],
        password=db_cfg["password"],
        database=db_cfg["database"],
    )
    try:
        cursor = conn.cursor()
        tables = fetch_tables(cursor, schema)
        grouped = group_by_module(tables)
        for module_name, module_tables in grouped.items():
            anchor = render_module(doc, anchor, module_name, module_tables, schema, cursor)

        # 填充“4.1.数据字典设计”表格
        dic_para = find_paragraph_by_text(doc, "数据字典设计")
        if dic_para is not None:
            dic_tbl = _find_next_table_after_paragraph(doc, dic_para)
            if dic_tbl is not None and len(dic_tbl.rows) > 0:
                _delete_table_body_rows_keep_header(dic_tbl)
                # 识别表头列索引
                header_cells = dic_tbl.rows[0].cells
                headers = [c.text.strip() for c in header_cells]
                def idx_of(keyword: str):
                    for i, h in enumerate(headers):
                        if keyword in (h or ""):
                            return i
                    return None
                idx_code = idx_of("字典值")
                idx_name = idx_of("字典说明")
                idx_type_code = idx_of("字典类型")
                idx_type_name = idx_of("类型说明")

                # 兜底：按常规顺序 Code/Name/TypeCode/TypeName
                ncols = len(header_cells)
                if idx_code is None and ncols > 0:
                    idx_code = 0
                if idx_name is None and ncols > 1:
                    idx_name = 1
                if idx_type_code is None and ncols > 2:
                    idx_type_code = 2
                if idx_type_name is None and ncols > 3:
                    idx_type_name = 3

                # 查询并填充
                dics = fetch_dictionaries(cursor)
                for d in dics:
                    row = dic_tbl.add_row()
                    cells = row.cells
                    if idx_code is not None and idx_code < len(cells):
                        cells[idx_code].text = str(d.get("DIC_CODE", "") or "")
                    if idx_name is not None and idx_name < len(cells):
                        cells[idx_name].text = str(d.get("DIC_NAME", "") or "")
                    if idx_type_code is not None and idx_type_code < len(cells):
                        cells[idx_type_code].text = str(d.get("DIC_TYPE_CODE", "") or "")
                    if idx_type_name is not None and idx_type_name < len(cells):
                        cells[idx_type_name].text = str(d.get("DIC_TYPE_NAME", "") or "")
    finally:
        try:
            cursor.close()
        except Exception:
            pass
        conn.close()

    # 生成完毕后，删除模板中“xx业务”示例章节
    try:
        delete_chapter_xx_business(doc)
    except Exception:
        pass

    doc.save(output_path)


def main():
    template = "5-数据库设计说明书.docx"
    output = "导出_数据库设计说明书.docx"
    db_cfg = {
        "host": "192.168.10.147",
        "port": "3306",
        "user": "root",
        "password": "123456",
        "database": "medicare_test",
    }
    schema = "medicare_test"
    export_to_word(template, output, db_cfg, schema)
    print(f"已生成: {output}")


if __name__ == "__main__":
    main()


