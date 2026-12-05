"""SplitMenuDaily_A3_V4 のWeb版。元ブックのXML・画像を保持して日別シートを追加する。"""
from io import BytesIO
from datetime import date, datetime
import math
import posixpath
import re
import unicodedata
from xml.dom import minidom
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from openpyxl.formula.translate import Translator
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter, range_boundaries

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
PREFIX = "日別_"
MEALS = {"朝食", "昼食", "夕食"}
OUTPUT_LAYOUT_REVISION = "daily-menu-v7.1-20261205"
OUTPUT_TYPES = {
    "normal": {"label": "① 通常の献立編集（A3縦・1日1枚）", "filename": "献立編集_A3縦", "pages": 1, "orientation": "portrait", "remove_iwato": False, "stamps": False},
    "order": {"label": "② 献立発注用／厨房・切菜室（A3横・1日2枚）", "filename": "献立発注用_A2縦", "pages": 2, "orientation": "landscape", "remove_iwato": False, "stamps": False},
    "archive": {"label": "③ 保存用（A3横・1日2枚・いわと常食除外）", "filename": "保存用献立_A2縦", "pages": 2, "orientation": "landscape", "remove_iwato": True, "stamps": True},
}


def _children(node, name=None):
    if node is None:
        return []
    return [n for n in node.childNodes if n.nodeType == n.ELEMENT_NODE and (name is None or n.localName == name)]


def _first(node, name):
    return next(iter(_children(node, name)), None)


def _text(node):
    if node is None:
        return ""
    return "".join(n.data if n.nodeType in (n.TEXT_NODE, n.CDATA_SECTION_NODE) else _text(n) for n in node.childNodes)


def _element(doc, name, attrs=None):
    node = doc.createElementNS(MAIN, name)
    for key, value in (attrs or {}).items():
        node.setAttribute(key, str(value))
    return node


def _xml(node):
    return node.toxml(encoding="utf-8")


def _target(base, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), target)) if not target.startswith("/") else target.lstrip("/")


class _Package:
    def __init__(self, data):
        try:
            with ZipFile(BytesIO(data)) as archive:
                self.files = {n: archive.read(n) for n in archive.namelist()}
            self.workbook = minidom.parseString(self.files["xl/workbook.xml"])
            self.rels = minidom.parseString(self.files["xl/_rels/workbook.xml.rels"])
            self.types = minidom.parseString(self.files["[Content_Types].xml"])
        except (BadZipFile, KeyError, ValueError, TypeError, ExpatError) as exc:
            raise ValueError("Excelブック（xlsx）を読み込めません。ファイルを確認してください。") from exc
        self.sheets = _first(self.workbook.documentElement, "sheets")
        self.shared = []
        if "xl/sharedStrings.xml" in self.files:
            root = minidom.parseString(self.files["xl/sharedStrings.xml"]).documentElement
            self.shared = ["".join(_text(t) for t in si.getElementsByTagNameNS(MAIN, "t")) for si in _children(root, "si")]

    def sheet_path(self, sheet):
        rid = sheet.getAttributeNS(REL, "id")
        rel = next(r for r in _children(self.rels.documentElement) if r.getAttribute("Id") == rid)
        return _target("xl/workbook.xml", rel.getAttribute("Target"))

    def cell_text(self, cell):
        kind = cell.getAttribute("t")
        if kind == "e":
            return ""
        if kind == "inlineStr":
            return "".join(_text(t) for t in cell.getElementsByTagNameNS(MAIN, "t"))
        value = _text(_first(cell, "v"))
        return self.shared[int(value)] if kind == "s" and value else value

    def source(self, name):
        sheet = next((s for s in _children(self.sheets) if s.getAttribute("name") == name), None)
        if sheet is None or name.startswith(PREFIX):
            raise ValueError("日別_で始まらない元の献立シートを選んでください。")
        path = self.sheet_path(sheet)
        return path, minidom.parseString(self.files[path])

    def remove_daily(self):
        sheets = _children(self.sheets)
        remaining = [s for s in sheets if not s.getAttribute("name").startswith(PREFIX)]
        if not remaining:
            raise ValueError("元のシートがありません。日別シートだけのブックは処理できません。")
        removed = [s for s in sheets if s not in remaining]
        removed_ids = {s.getAttributeNS(REL, "id") for s in removed}
        for s in removed:
            path = self.sheet_path(s)
            self.files.pop(path, None)
            self.files.pop(posixpath.join(posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels"), None)
            self.sheets.removeChild(s)
            for override in list(_children(self.types.documentElement)):
                if override.getAttribute("PartName") == "/" + path:
                    self.types.documentElement.removeChild(override)
        for rel in list(_children(self.rels.documentElement)):
            if rel.getAttribute("Id") in removed_ids:
                self.rels.documentElement.removeChild(rel)
        names = _first(self.workbook.documentElement, "definedNames")
        if names is not None:
            for name in list(_children(names)):
                if name.hasAttribute("localSheetId"):
                    old = int(name.getAttribute("localSheetId"))
                    if old >= len(sheets) or sheets[old] not in remaining:
                        names.removeChild(name)
                    else:
                        name.setAttribute("localSheetId", str(remaining.index(sheets[old])))
        return len(removed)

    def finish(self, active_index=0):
        # 古い計算チェーンは日別シートの作り直し後には使わない。
        for rel in list(_children(self.rels.documentElement)):
            if rel.getAttribute("Type").endswith("/calcChain"):
                self.files.pop(_target("xl/workbook.xml", rel.getAttribute("Target")), None)
                self.rels.documentElement.removeChild(rel)
        for override in list(_children(self.types.documentElement)):
            if override.getAttribute("ContentType").endswith("calcChain+xml"):
                self.types.documentElement.removeChild(override)
        for view in self.workbook.getElementsByTagNameNS(MAIN, "workbookView"):
            view.setAttribute("activeTab", str(active_index))
            view.setAttribute("firstSheet", "0")
        for index, sheet in enumerate(_children(self.sheets)):
            path = self.sheet_path(sheet)
            if not sheet.getAttribute("name").startswith(PREFIX):
                continue
            doc = minidom.parseString(self.files[path])
            changed = False
            for view in doc.getElementsByTagNameNS(MAIN, "sheetView"):
                selected = "1" if index == active_index else "0"
                if view.getAttribute("tabSelected") != selected:
                    view.setAttribute("tabSelected", selected)
                    changed = True
            if changed:
                self.files[path] = _xml(doc)
            doc.unlink()
        calc = _first(self.workbook.documentElement, "calcPr")
        if calc is not None:
            calc.setAttribute("fullCalcOnLoad", "1")
        self.files["xl/workbook.xml"] = _xml(self.workbook)
        self.files["xl/_rels/workbook.xml.rels"] = _xml(self.rels)
        self.files["[Content_Types].xml"] = _xml(self.types)
        result = BytesIO()
        with ZipFile(result, "w", ZIP_DEFLATED) as archive:
            for name, data in self.files.items():
                archive.writestr(name, data)
        for document in (self.workbook, self.rels, self.types, getattr(self, "layout_styles", None)):
            if document is not None:
                document.unlink()
        return result.getvalue()


def list_menu_sheets(data):
    """画面で選べる元シートと、元ブックのアクティブシートを返す。"""
    book = _Package(data)
    sheets = _children(book.sheets)
    names = [s.getAttribute("name") for s in sheets if not s.getAttribute("name").startswith(PREFIX) and book.sheet_path(s).startswith("xl/worksheets/")]
    if not names:
        raise ValueError("処理できる元のワークシートがありません。")
    views = book.workbook.getElementsByTagNameNS(MAIN, "workbookView")
    active = int(views[0].getAttribute("activeTab") or 0) if views else 0
    selected = sheets[min(active, len(sheets) - 1)].getAttribute("name")
    return names, selected if selected in names else names[0]


def _find_stamps(book, source_path, source, date_rows, remove):
    count = 0
    groups = {row: [] for row in date_rows}
    rel_path = posixpath.join(posixpath.dirname(source_path), "_rels", posixpath.basename(source_path) + ".rels")
    if rel_path not in book.files:
        return count, groups
    rels = minidom.parseString(book.files[rel_path])
    for drawing in source.getElementsByTagNameNS(MAIN, "drawing"):
        rid = drawing.getAttributeNS(REL, "id")
        rel = next((r for r in _children(rels.documentElement) if r.getAttribute("Id") == rid), None)
        if rel is None:
            continue
        path = _target(source_path, rel.getAttribute("Target"))
        doc = minidom.parseString(book.files[path])
        changed = False
        for anchor in list(_children(doc.documentElement)):
            start = _first(anchor, "from")
            # VBAの実際の条件：TopLeftCell.Column >= 33（AG列以降）、日付行の3行上～当日。
            if start is None or _first(anchor, "pic") is None:
                continue
            col = int(_text(_first(start, "col")))
            row = int(_text(_first(start, "row"))) + 1
            if col >= 32 and any(d - 3 <= row <= d for d in date_rows):
                for date_row in date_rows:
                    if date_row - 3 <= row <= date_row:
                        stamp_doc = minidom.Document()
                        stamp_root = stamp_doc.importNode(doc.documentElement, False)
                        stamp_doc.appendChild(stamp_root)
                        stamp_root.appendChild(stamp_doc.importNode(anchor, True))
                        groups[date_row].append((path, _xml(stamp_doc)))
                        stamp_doc.unlink()
                if remove:
                    doc.documentElement.removeChild(anchor)
                    changed = True
                count += 1
        if changed:
            book.files[path] = _xml(doc)
        doc.unlink()
    return count, groups


def _add_stamps(book, sheet_path, sheet_id, date_row, stamps, right_align=False, source=None):
    """日付見出しのスタンプだけを、日別・Bシートの見出し位置にコピーする。"""
    if not stamps:
        return 0
    drawing_path = f"xl/drawings/daily{sheet_id}.xml"
    while drawing_path in book.files:
        drawing_path = drawing_path[:-4] + "x.xml"
    drawing_doc = None
    new_rels = minidom.Document()
    rel_root = new_rels.createElementNS(PKG, "Relationships")
    rel_root.setAttribute("xmlns", PKG)
    new_rels.appendChild(rel_root)
    rel_ids = {}
    offset = max(1, date_row - 2) - 1
    for stamp_index, (original_path, xml) in enumerate(stamps):
        stamp_doc = minidom.parseString(xml)
        if drawing_doc is None:
            drawing_doc = minidom.Document()
            drawing_doc.appendChild(drawing_doc.importNode(stamp_doc.documentElement, False))
        anchor = drawing_doc.importNode(_children(stamp_doc.documentElement)[0], True)
        start = _first(anchor, "from")
        source_row = int(_text(_first(start, "row")))
        delta = max(0, source_row - offset) - source_row
        for tag in ("from", "to"):
            position = _first(anchor, tag)
            if position is not None:
                row_node = _first(position, "row")
                row_node.firstChild.data = str(max(0, int(_text(row_node)) + delta))
        if right_align:
            anchor = _right_aligned_stamp(book, drawing_doc, anchor, sheet_path, source, stamp_doc,
                                          stamp_index, len(stamps))
        original_rel_path = posixpath.join(posixpath.dirname(original_path), "_rels", posixpath.basename(original_path) + ".rels")
        original_rels = minidom.parseString(book.files[original_rel_path])
        for node in anchor.getElementsByTagName("*"):
            for attribute in ("embed", "link"):
                old_id = node.getAttributeNS(REL, attribute)
                if not old_id:
                    continue
                key = (original_path, old_id)
                if key not in rel_ids:
                    original_rel = next(r for r in _children(original_rels.documentElement) if r.getAttribute("Id") == old_id)
                    copied_rel = new_rels.importNode(original_rel, True)
                    new_id = f"rId{len(rel_ids) + 1}"
                    copied_rel.setAttribute("Id", new_id)
                    if original_rel.getAttribute("TargetMode") != "External":
                        copied_rel.setAttribute("Target", posixpath.relpath(_target(original_path, original_rel.getAttribute("Target")), posixpath.dirname(drawing_path)))
                    rel_root.appendChild(copied_rel)
                    rel_ids[key] = new_id
                node.setAttributeNS(REL, "r:" + attribute, rel_ids[key])
                node.setAttribute("xmlns:r", REL)
        drawing_doc.documentElement.appendChild(anchor)
        original_rels.unlink()
        stamp_doc.unlink()
    book.files[drawing_path] = _xml(drawing_doc)
    drawing_rels_path = posixpath.join(posixpath.dirname(drawing_path), "_rels", posixpath.basename(drawing_path) + ".rels")
    book.files[drawing_rels_path] = _xml(new_rels)
    drawing_doc.unlink()
    new_rels.unlink()
    worksheet = minidom.parseString(book.files[sheet_path])
    drawing = _element(worksheet, "drawing")
    drawing.setAttribute("xmlns:r", REL)
    drawing.setAttributeNS(REL, "r:id", "rIdStamps")
    worksheet.documentElement.appendChild(drawing)
    book.files[sheet_path] = _xml(worksheet)
    worksheet.unlink()
    rel_doc = minidom.Document()
    rel_root = rel_doc.createElementNS(PKG, "Relationships")
    rel_root.setAttribute("xmlns", PKG)
    rel_doc.appendChild(rel_root)
    relation = rel_doc.createElementNS(PKG, "Relationship")
    for key, value in {"Id": "rIdStamps", "Type": REL + "/drawing", "Target": posixpath.relpath(drawing_path, posixpath.dirname(sheet_path))}.items():
        relation.setAttribute(key, value)
    rel_root.appendChild(relation)
    sheet_rel_path = posixpath.join(posixpath.dirname(sheet_path), "_rels", posixpath.basename(sheet_path) + ".rels")
    book.files[sheet_rel_path] = _xml(rel_doc)
    rel_doc.unlink()
    override = book.types.createElementNS(CT, "Override")
    override.setAttribute("PartName", "/" + drawing_path)
    override.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.drawing+xml")
    book.types.documentElement.appendChild(override)
    return len(stamps)


def _column_specs(root, count=36):
    props = _first(root, "sheetFormatPr")
    default = props.getAttribute("defaultColWidth") if props is not None else ""
    result = [{"width": default or "9.140625"} for _ in range(count)]
    cols = _first(root, "cols")
    if cols is not None:
        for col in _children(cols):
            for index in range(max(1, int(col.getAttribute("min"))), min(count, int(col.getAttribute("max"))) + 1):
                result[index - 1].update({key: col.getAttribute(key) for key in col.attributes.keys() if key not in ("min", "max")})
    return result


def _digit_points(book):
    """Normal書体の文字幅をポイントへ換算する（実献立のMS Pゴシック11で実機照合）。"""
    styles = minidom.parseString(book.files["xl/styles.xml"])
    font_id = 0
    cell_styles = _first(styles.documentElement, "cellStyles")
    style_xfs = _first(styles.documentElement, "cellStyleXfs")
    if cell_styles is not None and style_xfs is not None:
        normal = next((s for s in _children(cell_styles) if s.getAttribute("builtinId") == "0"), None)
        if normal is not None:
            xf = _children(style_xfs)[int(normal.getAttribute("xfId") or 0)]
            font_id = int(xf.getAttribute("fontId") or 0)
    font = _children(_first(styles.documentElement, "fonts"))[font_id]
    size = _first(font, "sz")
    points = 5.4 * float(size.getAttribute("val") if size is not None else 11) / 11
    styles.unlink()
    return points


def _column_points(spec, digit_points):
    return 0 if spec.get("hidden") == "1" else float(spec["width"]) * digit_points


def _row_points(root):
    props = _first(root, "sheetFormatPr")
    default = float(props.getAttribute("defaultRowHeight") or 15) if props is not None else 15
    rows = _children(_first(root, "sheetData"), "row")
    return {int(r.getAttribute("r")): 0 if r.getAttribute("hidden") == "1" else float(r.getAttribute("ht") or default) for r in rows}, default


def _right_aligned_stamp(book, doc, anchor, sheet_path, source, stamp_doc, slot_index=0, slot_count=1):
    original = _children(stamp_doc.documentElement)[0]
    extent = _first(original, "ext")
    if extent is None:
        extent = next((n for n in original.getElementsByTagName("*") if n.localName == "ext" and n.hasAttribute("cx") and n.hasAttribute("cy")), None)
    digit = _digit_points(book)
    if extent is not None:
        width, height = int(extent.getAttribute("cx")), int(extent.getAttribute("cy"))
    else:
        widths = [_column_points(s, digit) for s in _column_specs(source.documentElement)]
        heights, default = _row_points(source.documentElement)
        def position(tag):
            marker = _first(original, tag)
            col, row = int(_text(_first(marker, "col"))), int(_text(_first(marker, "row")))
            x = sum(widths[:col]) * 12700 + int(_text(_first(marker, "colOff")))
            y = sum(heights.get(r, default) for r in range(1, row + 1)) * 12700 + int(_text(_first(marker, "rowOff")))
            return x, y
        left, top = position("from")
        right, bottom = position("to")
        width, height = max(1, round(right - left)), max(1, round(bottom - top))
    worksheet = minidom.parseString(book.files[sheet_path])
    widths = [_column_points(s, digit) for s in _column_specs(worksheet.documentElement, 27)]
    first_row = _first(_first(worksheet.documentElement, "sheetData"), "row")
    label_row = any("上段 1/2" in book.cell_text(c) for c in _children(first_row, "c"))
    worksheet.unlink()
    # 保存用では専用の空白行（80pt）に収め、献立本文に重ねない。
    if hasattr(book, "print_style_cache"):
        factor = min(1, 72 * 12700 / height,
                     (sum(widths) / max(3, slot_count) - 6) * 12700 / width)
        width, height = max(1, round(width * factor)), max(1, round(height * factor))
    offset = slot_index * sum(widths) / max(3, slot_count) if hasattr(book, "print_style_cache") else 0
    left = max(0, sum(widths) - width / 12700 - offset)
    column, remainder = 0, left
    while column < 26 and remainder >= widths[column]:
        remainder -= widths[column]
        column += 1
    namespace = anchor.namespaceURI
    prefix = anchor.prefix + ":" if anchor.prefix else ""
    def node(name, attrs=None, text=None):
        element = doc.createElementNS(namespace, prefix + name)
        for key, value in (attrs or {}).items():
            element.setAttribute(key, str(value))
        if text is not None:
            element.appendChild(doc.createTextNode(str(text)))
        return element
    replacement = node("oneCellAnchor")
    marker = node("from")
    for name, value in (("col", column), ("colOff", round(remainder * 12700)), ("row", int(label_row)), ("rowOff", 0)):
        marker.appendChild(node(name, text=value))
    replacement.appendChild(marker)
    replacement.appendChild(node("ext", {"cx": width, "cy": height}))
    for name in ("pic", "clientData"):
        item = _first(anchor, name)
        if item is not None:
            replacement.appendChild(item.cloneNode(True))
    return replacement


def _delete_iwato_formula(expression):
    tokens = Tokenizer("=" + expression).items
    pattern = re.compile(r"(\$?)([A-Z]{1,3})(\$?\d*)$")
    for token in tokens:
        if token.subtype != "RANGE" or "!" in token.value:
            continue
        parts = token.value.split(":")
        matches = [pattern.fullmatch(part) for part in parts]
        if not all(matches) or (len(parts) == 1 and not re.search(r"\d", parts[0])):
            continue
        columns = [column_index_from_string(m[2]) for m in matches]
        if max(columns) <= 9:
            token.value = "#REF!"
        else:
            token.value = ":".join(m[1] + get_column_letter(max(10, col) - 9) + m[3] for m, col in zip(matches, columns))
    return "".join(t.value for t in tokens)


def _restore_label_style(book, source_style, destination_style):
    if source_style == destination_style:
        return source_style
    if not hasattr(book, "layout_styles"):
        book.layout_styles = minidom.parseString(book.files["xl/styles.xml"])
        book.label_styles = {}
    key = source_style, destination_style
    if key in book.label_styles:
        return book.label_styles[key]
    styles = book.layout_styles
    xfs = _first(styles.documentElement, "cellXfs")
    source, destination = _children(xfs)[source_style], _children(xfs)[destination_style]
    xf = destination.cloneNode(True)
    xf.setAttribute("fontId", source.getAttribute("fontId") or "0")
    xf.setAttribute("applyFont", "1")
    fill = _children(_first(styles.documentElement, "fills"))[int(source.getAttribute("fillId") or 0)]
    pattern = _first(fill, "patternFill")
    if pattern is not None and pattern.getAttribute("patternType") not in ("", "none"):
        xf.setAttribute("fillId", source.getAttribute("fillId"))
        xf.setAttribute("applyFill", "1")
    src_alignment, alignment = _first(source, "alignment"), _first(xf, "alignment")
    if alignment is None:
        alignment = _element(styles, "alignment")
        xf.appendChild(alignment)
    if src_alignment is not None and src_alignment.hasAttribute("horizontal"):
        alignment.setAttribute("horizontal", src_alignment.getAttribute("horizontal"))
    elif alignment.hasAttribute("horizontal"):
        alignment.removeAttribute("horizontal")
    xf.setAttribute("applyAlignment", "1")
    result = len(_children(xfs))
    xfs.appendChild(xf)
    xfs.setAttribute("count", str(result + 1))
    book.label_styles[key] = result
    book.files["xl/styles.xml"] = _xml(styles)
    return result


def _compact_layout(book, xml, equalize):
    doc = minidom.parseString(xml)
    root = doc.documentElement
    rows = _children(_first(root, "sheetData"), "row")
    for row in rows:
        saved = None
        for cell in _children(row, "c"):
            column, number = coordinate_from_string(cell.getAttribute("r"))
            index = column_index_from_string(column)
            if index == 1:
                text = book.cell_text(cell)
                if text.startswith(("現場", "年月日")) or text in MEALS:
                    saved = cell.cloneNode(True)
            if index <= 9:
                row.removeChild(cell)
            else:
                cell.setAttribute("r", f"{get_column_letter(index - 9)}{number}")
                formula = _first(cell, "f")
                if formula is not None:
                    expression = _delete_iwato_formula(_text(formula))
                    for child in list(formula.childNodes):
                        formula.removeChild(child)
                    formula.appendChild(doc.createTextNode(expression))
        if saved is not None:
            destination = next((c for c in _children(row, "c") if c.getAttribute("r") == saved.getAttribute("r")), None)
            if destination is not None and (_first(destination, "f") is not None or
                    (book.cell_text(destination) and book.cell_text(destination) != book.cell_text(saved))):
                raise ValueError(f"{row.getAttribute('r')}行目：いわと常食の見出しの移動先にデータがあります。元シートの見出し位置を確認してください。")
            old_style = int(destination.getAttribute("s") or 0) if destination is not None else 0
            saved.setAttribute("s", str(_restore_label_style(book, int(saved.getAttribute("s") or 0), old_style)))
            if destination is not None:
                row.replaceChild(saved, destination)
            else:
                row.insertBefore(saved, row.firstChild)
        if row.hasAttribute("spans"):
            row.setAttribute("spans", "1:27")
    merges = _first(root, "mergeCells")
    if merges is not None:
        for merge in list(_children(merges)):
            a, b, c, d = range_boundaries(merge.getAttribute("ref"))
            if c <= 9:
                merges.removeChild(merge)
            else:
                merge.setAttribute("ref", f"{get_column_letter(max(a, 10) - 9)}{b}:{get_column_letter(c - 9)}{d}")
        merges.setAttribute("count", str(len(_children(merges))))
    specs = _column_specs(root)[9:36]
    if equalize:
        margins = _first(root, "pageMargins")
        margin = lambda name, default: float(margins.getAttribute(name) or default) if margins is not None else default
        printable_width = 297 / 25.4 * 72 - 72 * (margin("left", 0.7) + margin("right", 0.7))
        printable_height = 420 / 25.4 * 72 - 72 * (margin("top", 0.75) + margin("bottom", 0.75))
        if min(printable_width, printable_height) <= 0:
            raise ValueError("印刷余白がA3用紙より大きいため、幅を調整できません。")
        heights, default = _row_points(root)
        content_height = sum(heights.values())
        target = printable_width * max(1, content_height / printable_height) / 3
        digit = _digit_points(book)
        for block in range(3):
            group = specs[block * 9:(block + 1) * 9]
            total = sum(_column_points(s, digit) for s in group)
            if total > 0:
                for spec in group:
                    width = float(spec["width"]) * target / total
                    if width > 255:
                        raise ValueError("行数が多く、A3幅に合わせる列幅がExcelの上限を超えます。日数や行数を確認してください。")
                    spec["width"] = str(round(width * 256) / 256)
                    spec["customWidth"] = "1"
    cols = _first(root, "cols")
    if cols is None:
        cols = _element(doc, "cols")
        root.insertBefore(cols, _first(root, "sheetData"))
    for child in list(cols.childNodes):
        cols.removeChild(child)
    for index, spec in enumerate(specs, 1):
        cols.appendChild(_element(doc, "col", {**spec, "min": index, "max": index}))
    dimension = _first(root, "dimension")
    if dimension is not None:
        dimension.setAttribute("ref", f"A1:AA{len(rows)}")
    result = _xml(doc)
    doc.unlink()
    return result


def _daily_xml(source, selected_rows, shared_formulas, stamp_band=False, translate_formulas=True):
    doc = minidom.Document()
    root = doc.importNode(source.documentElement, False)
    doc.appendChild(root)
    keep = {"sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "mergeCells", "printOptions", "pageMargins", "pageSetup", "headerFooter"}
    for node in _children(source.documentElement):
        if node.localName in keep:
            root.appendChild(doc.importNode(node, node.localName not in ("sheetData", "mergeCells")))
    mapping = {old: new for new, old in enumerate(selected_rows, 2 if stamp_band else 1)}
    original_data = _first(source.documentElement, "sheetData")
    rows = {int(r.getAttribute("r")): r for r in _children(original_data, "row")}
    data = _first(root, "sheetData")
    for node in list(data.childNodes):
        data.removeChild(node)
    if stamp_band:
        data.appendChild(_element(doc, "row", {"r": 1, "ht": 80, "customHeight": 1}))
    for old, new in mapping.items():
        row = doc.importNode(rows[old], True) if old in rows else _element(doc, "row")
        row.setAttribute("r", str(new))
        for cell in list(_children(row, "c")):
            origin = cell.getAttribute("r")
            column, _ = coordinate_from_string(origin)
            if column_index_from_string(column) > 36:
                row.removeChild(cell)
                continue
            dest = f"{column}{new}"
            cell.setAttribute("r", dest)
            formula = _first(cell, "f")
            if formula is not None:
                if formula.getAttribute("t") not in ("", "normal", "shared"):
                    raise ValueError("配列数式のある献立には対応していません。通常のセル数式に変更してください。")
                expression = _text(formula)
                if formula.getAttribute("t") == "shared" and not expression:
                    master, expression = shared_formulas[formula.getAttribute("si")]
                    expression = Translator("=" + expression, origin=master).translate_formula(origin)[1:]
                translated = (Translator("=" + expression, origin=origin).translate_formula(dest)[1:]
                              if translate_formulas else expression)
                for attr in list(formula.attributes.keys()):
                    formula.removeAttribute(attr)
                for node in list(formula.childNodes):
                    formula.removeChild(node)
                formula.appendChild(doc.createTextNode(translated))
        data.appendChild(row)
    dim = _first(root, "dimension")
    if dim is not None:
        dim.setAttribute("ref", f"A1:AJ{len(selected_rows) + int(stamp_band)}")
    merges = _first(root, "mergeCells")
    if merges is not None:
        for original_merge in _children(_first(source.documentElement, "mergeCells")):
            a, b, c, d = range_boundaries(original_merge.getAttribute("ref"))
            hits = [mapping[r] for r in range(b, d + 1) if r in mapping]
            if hits and c <= 36:
                top_cell = next((cell for cell in _children(rows.get(b), "c")
                                 if cell.getAttribute("r") == f"{get_column_letter(a)}{b}"), None)
                if b not in mapping and d > b and _text(top_cell):
                    raise ValueError(f"結合範囲 {original_merge.getAttribute('ref')} が日付またはセレクトBの区切りをまたいでいます。元シートの結合範囲を確認してください。")
                merge = doc.importNode(original_merge, True)
                left = re.match(r"[A-Z]+", merge.getAttribute("ref")).group()
                right = re.search(r":([A-Z]+)", merge.getAttribute("ref"))
                right = right.group(1) if right else left
                merge.setAttribute("ref", f"{left}{min(hits)}:{right}{max(hits)}")
                merges.appendChild(merge)
        merges.setAttribute("count", str(len(_children(merges))))
    for view in root.getElementsByTagNameNS(MAIN, "sheetView"):
        view.setAttribute("tabSelected", "0")
        view.setAttribute("topLeftCell", "A1")
        for child in list(_children(view)):
            view.removeChild(child)
    props = _first(root, "sheetPr")
    if props is None:
        props = _element(doc, "sheetPr")
        root.insertBefore(props, root.firstChild)
    if props.hasAttribute("codeName"):
        props.removeAttribute("codeName")
    fit = _first(props, "pageSetUpPr")
    if fit is None:
        fit = _element(doc, "pageSetUpPr")
        props.appendChild(fit)
    fit.setAttribute("fitToPage", "1")
    fit.setAttribute("autoPageBreaks", "0")
    setup = _first(root, "pageSetup")
    if setup is None:
        setup = _element(doc, "pageSetup")
        footer = _first(root, "headerFooter")
        root.insertBefore(setup, footer) if footer is not None else root.appendChild(setup)
    if setup.hasAttributeNS(REL, "id"):
        setup.removeAttributeNS(REL, "id")
    if setup.hasAttribute("scale"):
        setup.removeAttribute("scale")
    if setup.hasAttribute("usePrinterDefaults"):
        setup.removeAttribute("usePrinterDefaults")
    # usePrinterDefaults=Falseを明示するとExcel実機でA4へ戻るため、VBA出力同様に省略する。
    for key, value in {"paperSize": "8", "orientation": "portrait", "fitToWidth": "1", "fitToHeight": "1"}.items():
        setup.setAttribute(key, value)
    result = _xml(doc)
    doc.unlink()
    return result


def _layout_style(book, style_id, minimum, heading=False):
    if not hasattr(book, "layout_styles"):
        book.layout_styles = minidom.parseString(book.files["xl/styles.xml"])
        book.label_styles = {}
    if not hasattr(book, "print_style_cache"):
        book.print_style_cache = {}
    key = style_id, minimum, heading
    if key in book.print_style_cache:
        return book.print_style_cache[key]
    styles = book.layout_styles
    xfs = _first(styles.documentElement, "cellXfs")
    fonts = _first(styles.documentElement, "fonts")
    xf = _children(xfs)[style_id].cloneNode(True)
    font = _children(fonts)[int(xf.getAttribute("fontId") or 0)].cloneNode(True)
    size = _first(font, "sz")
    points = max(minimum, float(size.getAttribute("val")) if size is not None else 11)
    if size is None:
        size = _element(styles, "sz")
        font.appendChild(size)
    size.setAttribute("val", str(points))
    xf.setAttribute("fontId", str(len(_children(fonts))))
    fonts.appendChild(font)
    fonts.setAttribute("count", str(len(_children(fonts))))
    xf.setAttribute("applyFont", "1")
    alignment = _first(xf, "alignment")
    if alignment is None:
        alignment = _element(styles, "alignment")
        # alignment precedes protection in CT_Xf.
        protection = _first(xf, "protection")
        xf.insertBefore(alignment, protection) if protection is not None else xf.appendChild(alignment)
    alignment.setAttribute("wrapText", "1")
    alignment.setAttribute("shrinkToFit", "0")
    if heading:
        alignment.setAttribute("horizontal", "left")
        alignment.setAttribute("vertical", "center")
        alignment.setAttribute("textRotation", "0")
        alignment.setAttribute("indent", "0")
    xf.setAttribute("applyAlignment", "1")
    result = len(_children(xfs))
    xfs.appendChild(xf)
    xfs.setAttribute("count", str(result + 1))
    book.print_style_cache[key] = result, points
    return result, points


def _line_units(text):
    return sum(1.0 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 0.58 for ch in text)


def _page_labels(book, doc, split, count, day):
    """奇偶・先頭ヘッダーに依存せず、各ページの先頭行へ上下ラベルを追加する。"""
    root = doc.documentElement
    data = _first(root, "sheetData")
    rows = _children(data, "row")
    def moved(row):
        return row + 1 + int(row > split)
    pattern = re.compile(r"(\$?[A-Z]{1,3}\$?)([1-9]\d*)$")
    for row in rows:
        original = int(row.getAttribute("r"))
        row.setAttribute("r", str(moved(original)))
        for cell in _children(row, "c"):
            col, number = coordinate_from_string(cell.getAttribute("r"))
            cell.setAttribute("r", f"{col}{moved(number)}")
            formula = _first(cell, "f")
            if formula is not None:
                tokens = Tokenizer("=" + _text(formula)).items
                for token in tokens:
                    if token.subtype != "RANGE" or "!" in token.value:
                        continue
                    matches = [pattern.fullmatch(part) for part in token.value.split(":")]
                    if all(matches):
                        token.value = ":".join(m[1] + str(moved(int(m[2]))) for m in matches)
                for child in list(formula.childNodes):
                    formula.removeChild(child)
                formula.appendChild(doc.createTextNode("".join(t.value for t in tokens)))
    merges = _first(root, "mergeCells")
    for merge in _children(merges):
        a, b, c, d = range_boundaries(merge.getAttribute("ref"))
        merge.setAttribute("ref", f"{get_column_letter(a)}{moved(b)}:{get_column_letter(c)}{moved(d)}")
    style, _ = _layout_style(book, 0, 11)
    for number, label, before in ((1, "上段 1/2", rows[0]),
                                  (split + 2, "下段 2/2", rows[split])):
        row = _element(doc, "row", {"r": number, "ht": 20, "customHeight": 1})
        cell = _element(doc, "c", {"r": f"A{number}", "s": style, "t": "inlineStr"})
        inline = _element(doc, "is")
        text = _element(doc, "t")
        text.appendChild(doc.createTextNode(f"{day:%Y年%m月%d日}　{label}"))
        inline.appendChild(text)
        cell.appendChild(inline)
        row.appendChild(cell)
        data.insertBefore(row, before)
        merges.appendChild(_element(doc, "mergeCell", {"ref": f"A{number}:{get_column_letter(count)}{number}"}))
    merges.setAttribute("count", str(len(_children(merges))))
    dimension = _first(root, "dimension")
    if dimension is not None:
        dimension.setAttribute("ref", f"A1:{get_column_letter(count)}{len(rows) + 2}")
    return split + 1


def _split_position(root, texts, heights, column_count):
    """行高を基準に、結合・料理と食材の帯をまたがない候補を評価する。"""
    last = len(heights)
    if not hasattr(root, "_menu_break_candidates"):
        merges = [range_boundaries(m.getAttribute("ref")) for m in _children(_first(root, "mergeCells"))]
        meals = {r for r, values in texts.items() if any(v.strip() in MEALS for v in values.values())}
        blocked_merges = {r for _, top, _, bottom in merges for r in range(top, bottom)}
        blocked_dishes = set()
        for col in range(1, column_count + 1, 9):
            starts = {r for r, values in texts.items()
                      if values.get(col, "").lstrip().startswith(("■", "□", "◆", "●"))}
            starts.update(b for a, b, c, d in merges if a == col and c == col + 8 and b == d and b > 4
                          and texts.get(b, {}).get(col, "").strip() not in MEALS
                          and texts.get(b, {}).get(col, "").strip() not in ("<A>", "<B>"))
            starts = sorted(starts)
            for index, start in enumerate(starts):
                stops = [last + 1] + ([starts[index + 1]] if index + 1 < len(starts) else [])
                stops.extend(m for m in meals if m > start)
                end = min(stops) - 1
                while end > start and not any(texts.get(end, {}).values()):
                    end -= 1
                blocked_dishes.update(range(start, end))
        nonempty = [0]
        for r in range(1, last + 1):
            nonempty.append(nonempty[-1] + int(any(texts.get(r, {}).values())))
        candidates = [r for r in range(4, last) if nonempty[r] > 0 and nonempty[last] > nonempty[r]
                      and r not in meals and r not in blocked_merges]
        if not candidates:
            raise ValueError("結合セルをまたがずに上下2ページへ分割できません。元シートの結合範囲を確認してください。")
        safe = [r for r in candidates if r not in blocked_dishes]
        root._menu_break_candidates = safe or candidates, meals, not bool(safe)
    choices, meals, fallback = root._menu_break_candidates
    prefix = [0]
    for r in range(1, last + 1):
        prefix.append(prefix[-1] + heights[r])
    def score(r):
        # 行高の差を主に評価し、近い候補では食事区分の直前を優先する。
        return abs(prefix[r] - (prefix[last] - prefix[r])) + (0 if r + 1 in meals else prefix[last] * 0.01)
    split = min(choices, key=lambda r: (score(r), r))
    return split, [prefix[split], prefix[last] - prefix[split]], fallback


def _heading_layout(book, doc, count):
    """見出しの右側の空き範囲だけを結合し、別の値・縦結合を保持する。"""
    root = doc.documentElement
    rows = _children(_first(root, "sheetData"), "row")
    merge_node = _first(root, "mergeCells")
    if merge_node is None:
        merge_node = _element(doc, "mergeCells")
        before = next((n for n in _children(root) if n.localName in
                       ("printOptions", "pageMargins", "pageSetup", "headerFooter")), None)
        root.insertBefore(merge_node, before) if before is not None else root.appendChild(merge_node)
    headings = set()
    for row in rows:
        number = int(row.getAttribute("r"))
        values = {column_index_from_string(coordinate_from_string(c.getAttribute("r"))[0]): book.cell_text(c) or "="
                  for c in _children(row, "c") if book.cell_text(c) or _first(c, "f") is not None}
        label = values.get(1, "").strip()
        right = count if label.startswith(("現場", "年月日")) else (8 if label in MEALS else 0)
        if not right:
            continue
        if label.startswith(("現場", "年月日")):
            headings.add(number)
        # 空白文字だけのセルでも元の値を残し、数式も上書きしない。
        right = min([right] + [c - 1 for c in values if 1 < c <= right])
        overlapping = [(m, range_boundaries(m.getAttribute("ref"))) for m in _children(merge_node)
                       if range_boundaries(m.getAttribute("ref"))[1] <= number <= range_boundaries(m.getAttribute("ref"))[3]]
        # AJ1:AJ3のような右端の縦結合は、その手前までを見出し幅に使う。
        right = min([right] + [a - 1 for _, (a, b, c, d) in overlapping if a <= right and b != d])
        # 別範囲に続く横結合との重複も避ける。
        while True:
            limit = min([right] + [a - 1 for _, (a, b, c, d) in overlapping if a <= right < c])
            if limit == right:
                break
            right = limit
        if right > 1:
            for merge, (a, b, c, d) in overlapping:
                if b == d == number and c <= right:
                    merge_node.removeChild(merge)
            merge_node.appendChild(_element(doc, "mergeCell", {"ref": f"A{number}:{get_column_letter(right)}{number}"}))
    merge_node.setAttribute("count", str(len(_children(merge_node))))
    return headings


def _print_layout(book, xml, config, plan, stamp_band):
    doc = minidom.parseString(xml)
    root = doc.documentElement
    count = 27 if config["remove_iwato"] else 36
    rows = _children(_first(root, "sheetData"), "row")
    heading_rows = _heading_layout(book, doc, count)
    base_heights, default = _row_points(root)
    texts, records = {}, []
    merges = [range_boundaries(m.getAttribute("ref")) for m in _children(_first(root, "mergeCells"))]
    merged = {(a, b): (c, d) for a, b, c, d in merges}
    minimum = 14 if config["orientation"] == "landscape" else 11
    for row in rows:
        number = int(row.getAttribute("r"))
        texts[number] = {}
        for cell in _children(row, "c"):
            text = book.cell_text(cell)
            if not text and _first(cell, "f") is not None:
                text = "0.000"
            if not text:
                continue
            col = column_index_from_string(coordinate_from_string(cell.getAttribute("r"))[0])
            texts[number][col] = text
            style, size = _layout_style(book, int(cell.getAttribute("s") or 0), minimum,
                                        heading=number in heading_rows and col == 1)
            cell.setAttribute("s", str(style))
            end_col, end_row = merged.get((col, number), (col, number))
            records.append((col, number, min(count, end_col), end_row, text, size))
        # 元の折り畳み状態で文字が印刷から欠落しないよう、出力行は表示する。
        row.setAttribute("hidden", "0")
        if row.hasAttribute("collapsed"):
            row.removeAttribute("collapsed")
    specs = _column_specs(root, count)
    digit = _digit_points(book)
    # Excelの書体ヒンティング・画面DPIによる列幅の丸めを各列3ptまで見込む。
    # 固定倍率では、この差を無視すると右端だけが次ページへ送られる。
    column_allowance = 3.0
    source_width = sum(max(0.5, float(s["width"])) * digit + column_allowance for s in specs)
    proportions = []
    for start in range(0, count, 9):
        group = [max(0.5, float(s["width"])) for s in specs[start:start + 9]]
        total = sum(group)
        proportions.extend(w / total / (count / 9) for w in group)
    landscape = config["orientation"] == "landscape"
    paper_width, paper_height = (420, 297) if landscape else (297, 420)
    width = paper_width / 25.4 * 72 - 2 * 0.20 * 72
    height = paper_height / 25.4 * 72 - 2 * 0.28 * 72
    # 余白を小さくし、端数・プリンタの丸めに1.5%の余裕を残す。
    available_width, available_height = width * 0.985, height * 0.985
    pages = 1 if plan["is_b"] else config["pages"]
    result = None
    for percent in range(100, 9, -1):
        scale = percent / 100
        # 高さが原因で縮小する時だけ幅を補う。過度な列幅拡大は上限で抑える。
        target_width = min(available_width / scale, source_width * 2.5)
        widths = [max(1, math.floor((target_width * p - column_allowance) / digit * 256) / 256) for p in proportions]
        if max(widths) > 255:
            continue
        points = [w * digit + column_allowance for w in widths]
        heights = {r: max(base_heights.get(r, default), 1) for r in range(1, len(rows) + 1)}
        for r in heading_rows:
            # 旧出力で伸びた見出しの行高も、確保した幅で必要な高さへ計算し直す。
            heights[r] = min(heights[r], 24)
        for r in heights:
            if not any(texts.get(r, {}).values()) and not (stamp_band and r == 1):
                heights[r] = min(heights[r], 6)
        for col, row, end_col, end_row, text, size in records:
            cell_width = max(1, sum(points[col - 1:end_col]) - 6)
            lines = sum(max(1, math.ceil(_line_units(line) * size * 1.06 / cell_width))
                        for line in text.strip().split("\n"))
            required = lines * size * 1.28 + 3
            if row == end_row:
                heights[row] = max(heights[row], required)
            else:
                present = sum(heights[r] for r in range(row, end_row + 1))
                if present < required:
                    extra = (required - present) / (end_row - row + 1)
                    for r in range(row, end_row + 1):
                        heights[r] += extra
        split, half_heights, fallback = (None, [sum(heights.values())], False)
        if pages == 2:
            split, half_heights, fallback = _split_position(root, texts, heights, count)
            half_heights = [h + 20 for h in half_heights]
        if max(half_heights) * scale <= available_height and sum(points) * scale <= available_width + 0.1:
            result = percent, widths, heights, split, half_heights, fallback
            break
    if result is None:
        raise ValueError(f"{plan['date']}：Excelの最小印刷倍率10%でも指定ページ数に収まりません。行高や結合範囲を確認してください。")
    percent, widths, heights, split, half_heights, fallback = result
    for row in rows:
        row.setAttribute("ht", str(round(heights[int(row.getAttribute("r"))], 2)))
        row.setAttribute("customHeight", "1")
        if float(row.getAttribute("ht")) > 409:
            raise ValueError(f"{plan['date']}：長い文字を表示するための行高がExcelの上限を超えます。元シートの結合・改行を確認してください。")
    cols = _first(root, "cols")
    if cols is None:
        cols = _element(doc, "cols")
        root.insertBefore(cols, _first(root, "sheetData"))
    for child in list(cols.childNodes):
        cols.removeChild(child)
    for index, (spec, col_width) in enumerate(zip(specs, widths), 1):
        cols.appendChild(_element(doc, "col", {**spec, "min": index, "max": index,
                                               "width": col_width, "customWidth": 1, "hidden": 0}))
    margins = _first(root, "pageMargins")
    if margins is None:
        margins = _element(doc, "pageMargins")
        root.insertBefore(margins, _first(root, "pageSetup"))
    for key, val in {"left": .20, "right": .20, "top": .28, "bottom": .28, "header": .10, "footer": .10}.items():
        margins.setAttribute(key, str(val))
    setup = _first(root, "pageSetup")
    setup.setAttribute("orientation", config["orientation"])
    setup.setAttribute("pageOrder", "downThenOver")
    setup.setAttribute("firstPageNumber", "1")
    setup.setAttribute("useFirstPageNumber", "1")
    fit = _first(_first(root, "sheetPr"), "pageSetUpPr")
    if pages == 2:
        fit.setAttribute("fitToPage", "0")
        setup.setAttribute("scale", str(percent))
        for attr in ("fitToWidth", "fitToHeight"):
            if setup.hasAttribute(attr):
                setup.removeAttribute(attr)
    else:
        fit.setAttribute("fitToPage", "1")
        setup.setAttribute("fitToWidth", "1")
        setup.setAttribute("fitToHeight", "1")
    header = _first(root, "headerFooter")
    if header is None:
        header = _element(doc, "headerFooter")
        root.appendChild(header)
    for child in list(header.childNodes):
        header.removeChild(child)
    # 上下ラベルは本文行へ置く。Excelのグループ印刷で奇偶・先頭判定が変わっても維持できる。
    header.setAttribute("differentOddEven", "0")
    header.setAttribute("differentFirst", "0")
    header.setAttribute("scaleWithDoc", "0")
    for tag, label in (("oddHeader", "セレクトB 1/1" if plan["is_b"] else "1/1"),):
        node = _element(doc, tag)
        if pages != 2:
            node.appendChild(doc.createTextNode(f"&L&8 {plan['date']:%Y年%m月%d日}&R&8 {label}"))
        header.appendChild(node)
    if split is not None:
        split = _page_labels(book, doc, split, count, plan["date"])
        breaks = _element(doc, "rowBreaks", {"count": 1, "manualBreakCount": 1})
        breaks.appendChild(_element(doc, "brk", {"id": split, "min": 0, "max": 16383, "man": 1}))
        root.appendChild(breaks)
    book.files["xl/styles.xml"] = _xml(book.layout_styles)
    warnings = []
    smallest = min((size for _, _, _, _, _, size in records), default=minimum) * percent / 100
    if smallest < 7:
        warnings.append(f"{plan['date']}（{'セレクトB' if plan['is_b'] else '通常献立'}）：推定印刷文字が約{smallest:.1f}ptです。Excel印刷プレビューで読みやすさを確認してください。")
    if fallback:
        warnings.append(f"{plan['date']}：料理と食材をすべて同じページに収める分割位置がなく、結合セルを避けて分割しました。境界を確認してください。")
    result = _xml(doc)
    doc.unlink()
    return result, {"sheet": plan["name"], "date": plan["date"].isoformat(), "pages": pages,
                       "row_count": len(rows) + (2 if pages == 2 else 0),
                       "split_after_row": split, "scale_percent": percent, "estimated_min_font_pt": round(smallest, 1),
                       "width_points": round(sum(w * digit + column_allowance for w in widths), 2),
                       "page_heights_points": [round(h, 2) for h in half_heights],
                       "printable_width_points": width, "printable_height_points": height,
                       "warnings": warnings}


def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(str(value))
    except ValueError as exc:
        raise ValueError("対象期間は年月日で指定してください。") from exc


def _menu_plans(book, source):
    rows = _children(_first(source.documentElement, "sheetData"), "row")
    texts = {int(r.getAttribute("r")): {coordinate_from_string(c.getAttribute("r"))[0]: book.cell_text(c)
                                     for c in _children(r, "c")} for r in rows}
    dates = []
    for row, cols in sorted(texts.items()):
        label = unicodedata.normalize("NFKC", cols.get("A", "")).strip()
        if not re.match(r"年月日\s*:", label):
            continue
        match = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", label)
        try:
            day = date(*map(int, match.groups())) if match else None
        except ValueError as exc:
            raise ValueError(f"{row}行目の日付が正しくありません：{label}") from exc
        if day is None:
            raise ValueError(f"{row}行目の日付を読み取れません。例：年月日：2026年12月1日")
        dates.append((row, day))
    if not dates:
        raise ValueError("A列に「年月日：」で始まる日付行がありません。元の献立シートを選んでください。")
    if len({d for _, d in dates}) != len(dates):
        raise ValueError("同じ日付の行が複数あります。元シートの日付を確認してください。")
    last = max(r for r, cols in texts.items() if any(cols.values()))
    plans = []
    years = {day.year for _, day in dates}
    for index, (date_row, day) in enumerate(dates):
        start = max(1, date_row - 2)
        end = dates[index + 1][0] - 3 if index + 1 < len(dates) else last
        markers = [r for r in range(start, end + 1) if "<B>" in texts.get(r, {}).values()]
        if len(markers) > 1:
            raise ValueError(f"{day}に<B>が複数あります。1日1か所のセレクト献立に対応しています。")
        main_rows = list(range(start, end + 1))
        b_rows = None
        if markers:
            b_start = markers[0]
            next_meal = next((r for r in range(b_start + 1, end + 1)
                              if texts.get(r, {}).get("A") in MEALS), end + 1)
            meal = next((r for r in range(b_start - 1, start - 1, -1)
                         if texts.get(r, {}).get("A") in MEALS), None)
            b_rows = list(range(start, start + 4)) + ([meal] if meal else []) + list(range(b_start, next_meal))
            if len(b_rows) != len(set(b_rows)):
                raise ValueError(f"{day}のセレクト献立の位置を確認してください。先頭4行とBの帯が重複しています。")
            main_rows = [r for r in main_rows if not b_start <= r < next_meal]
        name = PREFIX + (f"{day.year}年" if len(years) > 1 else "") + f"{day.month}月{day.day}日"
        for is_b, selected in ((False, main_rows), (True, b_rows)):
            if selected:
                plans.append({"name": name + ("_B" if is_b else ""), "rows": selected,
                              "date": day, "date_row": date_row, "is_b": is_b})
    return plans, dates


def inspect_menu(data, sheet_name):
    """Excelに存在する日付とB追加枚数の計算材料を返す。空白日は作らない。"""
    book = _Package(data)
    _, source = book.source(sheet_name)
    plans, _ = _menu_plans(book, source)
    return {"dates": sorted(p["date"] for p in plans if not p["is_b"]),
            "select_dates": sorted(p["date"] for p in plans if p["is_b"])}


def output_filename(output_type, start_date, end_date):
    return f"{OUTPUT_TYPES[output_type]['filename']}_{_as_date(start_date):%Y%m%d}-{_as_date(end_date):%Y%m%d}.xlsx"


def _preserve_formulas(book, xml, source, source_name, selected_rows, shared, remove_iwato, stamp_band):
    """同日内参照を再配置し、出力範囲外・除外列への参照は保持した元シートへ向ける。"""
    doc = minidom.parseString(xml)
    mapping = {r: n for n, r in enumerate(selected_rows, 2 if stamp_band else 1)}
    cells = {c.getAttribute("r"): c for c in doc.getElementsByTagNameNS(MAIN, "c")}
    source_ref = "'" + source_name.replace("'", "''") + "'!"
    pattern = re.compile(r"(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)$")
    for cell in source.getElementsByTagNameNS(MAIN, "c"):
        col_name, row = coordinate_from_string(cell.getAttribute("r"))
        col = column_index_from_string(col_name)
        if row not in mapping or col > 36 or (remove_iwato and col <= 9):
            continue
        formula = _first(cell, "f")
        if formula is None:
            continue
        expression = _text(formula)
        if formula.getAttribute("t") == "shared" and not expression:
            master, expression = shared[formula.getAttribute("si")]
            expression = Translator("=" + expression, origin=master).translate_formula(cell.getAttribute("r"))[1:]
        tokens = Tokenizer("=" + expression).items
        for token in tokens:
            if token.subtype != "RANGE" or "!" in token.value or "[" in token.value:
                continue
            parts = token.value.split(":")
            matches = [pattern.fullmatch(part) for part in parts]
            if not all(matches):
                # 列全体・行全体の参照は元シートを使い、削除列とB帯の影響を避ける。
                if re.fullmatch(r"\$?[A-Z]+:\$?[A-Z]+|\$?\d+:\$?\d+", token.value):
                    token.value = source_ref + token.value
                continue
            cols = [column_index_from_string(m[2]) for m in matches]
            row_numbers = [int(m[4]) for m in matches]
            lo, hi = min(row_numbers), max(row_numbers)
            kept = sum(lo <= r <= hi for r in mapping)
            if (min(cols) <= (9 if remove_iwato else 0) or max(cols) > 36
                    or kept != hi - lo + 1):
                token.value = source_ref + token.value
            else:
                token.value = ":".join(m[1] + get_column_letter(c - (9 if remove_iwato else 0))
                                       + m[3] + str(mapping[r])
                                       for m, c, r in zip(matches, cols, row_numbers))
        dest = f"{get_column_letter(col - (9 if remove_iwato else 0))}{mapping[row]}"
        target = cells[dest]
        copied = _first(target, "f")
        for child in list(copied.childNodes):
            copied.removeChild(child)
        copied.appendChild(doc.createTextNode("".join(t.value for t in tokens)))
    result = _xml(doc)
    doc.unlink()
    return result


def split_menu_daily(data, sheet_name, include_stamps=False, remove_iwato=False, equalize_widths=False,
                     *, output_type=None, start_date=None, end_date=None):
    """元XMLを保持して出力を追加。旧呼び出しも受け付け、画面では用途を必須指定する。"""
    book = _Package(data)
    if output_type is not None:
        if output_type not in OUTPUT_TYPES:
            raise ValueError("出力する献立表の種類を選択してください。")
        config = OUTPUT_TYPES[output_type]
        include_stamps, remove_iwato = config["stamps"], config["remove_iwato"]
        equalize_widths = remove_iwato
    if equalize_widths and not remove_iwato:
        raise ValueError("3区分の幅を調整する場合は「いわと常食を除く」も選択してください。")
    source_path, source = book.source(sheet_name)
    plans, dates = _menu_plans(book, source)
    start = _as_date(start_date) if start_date is not None else min(d for _, d in dates)
    end = _as_date(end_date) if end_date is not None else max(d for _, d in dates)
    if start > end:
        raise ValueError("開始日は終了日以前にしてください。")
    plans = [p for p in plans if start <= p["date"] <= end]
    if not plans:
        raise ValueError("対象期間に献立がありません。開始日と終了日を確認してください。")
    shared = {}
    for cell in source.getElementsByTagNameNS(MAIN, "c"):
        formula = _first(cell, "f")
        if formula is not None and formula.getAttribute("t") == "shared" and _text(formula):
            shared[formula.getAttribute("si")] = (cell.getAttribute("r"), _text(formula))
    removed = book.remove_daily()
    # 元シートのXML・drawing・mediaには手を加えない。
    stamps, stamp_groups = _find_stamps(book, source_path, source, [r for r, _ in dates], remove=False)
    stamp_copies = 0
    warnings, layouts = [], []
    first_index = len(_children(book.sheets))
    sheet_id = max(int(s.getAttribute("sheetId")) for s in _children(book.sheets))
    names = _first(book.workbook.documentElement, "definedNames")
    if names is None:
        names = _element(book.workbook, "definedNames")
        calc = _first(book.workbook.documentElement, "calcPr")
        book.workbook.documentElement.insertBefore(names, calc) if calc is not None else book.workbook.documentElement.appendChild(names)
    for offset, plan in enumerate(plans):
        name, selected_rows = plan["name"], plan["rows"]
        sheet_id += 1
        path = f"xl/worksheets/daily{sheet_id}.xml"
        while path in book.files:
            sheet_id += 1
            path = f"xl/worksheets/daily{sheet_id}.xml"
        rid = f"rIdDaily{sheet_id}"
        while any(r.getAttribute("Id") == rid for r in _children(book.rels.documentElement)):
            rid += "x"
        sheet = _element(book.workbook, "sheet", {"name": name, "sheetId": sheet_id})
        sheet.setAttribute("xmlns:r", REL)
        sheet.setAttributeNS(REL, "r:id", rid)
        book.sheets.appendChild(sheet)
        rel = book.rels.createElementNS(PKG, "Relationship")
        for key, val in {"Id": rid, "Type": REL + "/worksheet", "Target": path[3:]}.items():
            rel.setAttribute(key, val)
        book.rels.documentElement.appendChild(rel)
        override = book.types.createElementNS(CT, "Override")
        override.setAttribute("PartName", "/" + path)
        override.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
        book.types.documentElement.appendChild(override)
        # 従来と同じくAG列以降・日付近傍の画像を承認欄として扱う。
        selected_stamps = stamp_groups[plan["date_row"]]
        if remove_iwato and output_type is None:
            selected_stamps = selected_stamps[:1]
        band = bool(output_type and include_stamps and selected_stamps)
        book.files[path] = _daily_xml(source, selected_rows, shared, stamp_band=band,
                                      translate_formulas=output_type is None)
        if remove_iwato:
            book.files[path] = _compact_layout(book, book.files[path], equalize_widths and output_type is None)
        if output_type:
            book.files[path] = _preserve_formulas(book, book.files[path], source, sheet_name, selected_rows,
                                                  shared, remove_iwato, band)
            book.files[path], layout = _print_layout(book, book.files[path], config, plan, band)
            layouts.append(layout)
            warnings.extend(layout["warnings"])
        area = _element(book.workbook, "definedName", {"name": "_xlnm.Print_Area", "localSheetId": first_index + offset})
        print_end = "AA" if remove_iwato else "AJ"
        row_count = layout["row_count"] if output_type else len(selected_rows) + int(band)
        area.appendChild(book.workbook.createTextNode(f"'{name}'!$A$1:${print_end}${row_count}"))
        names.appendChild(area)
        if include_stamps:
            if not selected_stamps:
                warnings.append(f"{plan['date']}（{'セレクトB' if plan['is_b'] else '通常献立'}）：元Excelに承認スタンプ画像が見つかりません。")
            stamp_copies += _add_stamps(book, path, sheet_id, plan["date_row"], selected_stamps,
                                       right_align=remove_iwato, source=source)
    days = sum(not p["is_b"] for p in plans)
    b_count = sum(p["is_b"] for p in plans)
    basic_pages = days * (OUTPUT_TYPES[output_type]["pages"] if output_type else 1)
    report = {"days": days, "select_days": b_count, "stamps_removed": 0, "stamps_kept": stamps,
              "stamp_copies": stamp_copies, "include_stamps": bool(include_stamps),
              "remove_iwato": bool(remove_iwato), "equalize_widths": bool(equalize_widths),
              "old_sheets_removed": removed, "sheets": [p["name"] for p in plans],
              "output_type": output_type, "start_date": start.isoformat(), "end_date": end.isoformat(),
              "basic_pages": basic_pages, "additional_pages": b_count, "total_pages": basic_pages + b_count,
              "warnings": list(dict.fromkeys(warnings)), "layouts": layouts}
    source.unlink()
    return book.finish(first_index), report


def cleanup_daily_sheets(data):
    """日別_で始まるシートだけを削除したダウンロード用ブックを返す。"""
    book = _Package(data)
    removed = book.remove_daily()
    return book.finish(), removed

