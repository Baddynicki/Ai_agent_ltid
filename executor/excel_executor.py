# modules/excel_executor.py
import logging
import os
import re
from copy import copy

logger = logging.getLogger("OfficeAgent")


def _xl_color(hex_color):
    from openpyxl.styles import Color
    return Color(rgb=hex_color.lstrip("#").upper().zfill(6))


class ExcelExecutor:
    def __init__(self, wb, ws):
        self.wb = wb
        self.ws = ws
        self._clipboard = None
        self._undo_stack = []
        self._redo_stack = []

    def _image_data(self, img):
        from io import BytesIO

        ref = getattr(img, "ref", None)

        if isinstance(ref, (str, bytes, bytearray)):
            path = ref.decode() if isinstance(ref, (bytes, bytearray)) else ref
            if isinstance(path, str) and os.path.exists(path):
                with open(path, "rb") as fh:
                    return fh.read()

        if hasattr(ref, "getvalue"):
            try:
                return ref.getvalue()
            except Exception:
                pass

        if hasattr(ref, "read"):
            try:
                pos = ref.tell() if hasattr(ref, "tell") else None
                if hasattr(ref, "seek"):
                    ref.seek(0)
                data = ref.read()
                if pos is not None and hasattr(ref, "seek"):
                    ref.seek(pos)
                return data
            except Exception:
                pass

        cached = getattr(img, "_cached_image_data", None)
        if isinstance(cached, (bytes, bytearray)):
            return bytes(cached)

        return None

    def _rehydrate_image_refs(self):
        from io import BytesIO

        for ws in getattr(self.wb, "worksheets", []):
            for img in getattr(ws, "_images", []):
                data = self._image_data(img)
                if not data:
                    continue
                img._cached_image_data = data
                img.ref = BytesIO(data)

    def _snapshot(self):
        from io import BytesIO
        from openpyxl import load_workbook

        self._rehydrate_image_refs()
        buffer = BytesIO()
        self.wb.save(buffer)
        buffer.seek(0)
        snapshot = load_workbook(buffer)
        self._rehydrate_image_refs()
        return snapshot

    def _restore_workbook(self, snapshot):
        active_title = snapshot.active.title
        self.wb = snapshot
        self.ws = self.wb[active_title]

    def _iter_cells(self, range_ref):
        ref = (range_ref or "").strip()
        if not ref:
            return []
        if ":" not in ref:
            return [self.ws[ref]]
        cells = []
        for row in self.ws[ref]:
            for cell in row:
                cells.append(cell)
        return cells

    def _resolve_sheet_name(self, name):
        target = (name or "").strip()
        if not target:
            return ""
        if target in self.wb.sheetnames:
            return target
        target_lower = target.lower()
        for sheet_name in self.wb.sheetnames:
            if sheet_name.lower() == target_lower:
                return sheet_name
        return ""

    def _parse_range_bounds(self, range_ref):
        from openpyxl.utils.cell import range_boundaries

        min_col, min_row, max_col, max_row = range_boundaries(range_ref)
        return min_col, min_row, max_col, max_row

    def _normalize_tables_after_row_delete(self, deleted_row, amount=1):
        from openpyxl.utils.cell import range_boundaries, get_column_letter

        for table_name in list(getattr(self.ws, "tables", {}).keys()):
            table = self.ws.tables[table_name]
            min_col, min_row, max_col, max_row = range_boundaries(table.ref)
            if deleted_row > max_row:
                continue
            if deleted_row < min_row:
                min_row -= amount
                max_row -= amount
            else:
                if max_row <= min_row:
                    del self.ws.tables[table_name]
                    continue
                max_row -= amount
                if deleted_row == min_row:
                    min_row = max(1, min_row - amount)
            if max_row < min_row:
                del self.ws.tables[table_name]
                continue
            new_ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
            table.ref = new_ref
            if getattr(table, "autoFilter", None):
                table.autoFilter.ref = new_ref

    def _normalize_tables_after_column_delete(self, deleted_col, amount=1):
        from openpyxl.utils.cell import range_boundaries, get_column_letter

        for table_name in list(getattr(self.ws, "tables", {}).keys()):
            table = self.ws.tables[table_name]
            min_col, min_row, max_col, max_row = range_boundaries(table.ref)
            if deleted_col > max_col:
                continue
            if deleted_col < min_col:
                min_col -= amount
                max_col -= amount
            else:
                # A deleted column inside a table can invalidate table metadata.
                # Remove the table rather than leaving Excel to repair it.
                del self.ws.tables[table_name]
                continue
            if max_col < min_col:
                del self.ws.tables[table_name]
                continue
            new_ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
            table.ref = new_ref
            if getattr(table, "autoFilter", None):
                table.autoFilter.ref = new_ref

    def _remove_tables_for_structural_edit(self):
        # openpyxl does not fully reconcile table XML after row/column deletes.
        # Removing the tables is safer than leaving behind refs that Excel may
        # repair on open.
        for table_name in list(getattr(self.ws, "tables", {}).keys()):
            del self.ws.tables[table_name]

    def run(self, action_dict):
        action  = action_dict.get("action")
        handler = getattr(self, f"_do_{action}", None)
        if not handler:
            logger.warning(f"Excel: Unknown action '{action}'")
            return False
        try:
            if action not in {"undo", "redo", "read_cell", "open_workbook", "save_workbook", "save_workbook_as", "close_workbook"}:
                self._undo_stack.append(self._snapshot())
                self._redo_stack.clear()
            handler(action_dict)
            return True
        except Exception as e:
            logger.error(f"Excel action '{action}' failed: {e}")
            return False

    # â”€â”€ Cell / Range Operations â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_write_cell(self, p):
        self.ws[p["cell"]] = p.get("value", "")

    def _do_write_formula(self, p):
        self.ws[p["cell"]] = p.get("formula", "")

    def _do_write_range(self, p):
        import openpyxl
        start = p.get("start_cell", "A1")
        values = p.get("values", [])
        if isinstance(values, list):
            for i, row_data in enumerate(values):
                if isinstance(row_data, list):
                    for j, val in enumerate(row_data):
                        cell = self.ws.cell(
                            row=openpyxl.utils.cell.coordinate_to_tuple(start)[0] + i,
                            column=openpyxl.utils.cell.coordinate_to_tuple(start)[1] + j
                        )
                        cell.value = val
                else:
                    self.ws.cell(
                        row=openpyxl.utils.cell.coordinate_to_tuple(start)[0] + i,
                        column=openpyxl.utils.cell.coordinate_to_tuple(start)[1]
                    ).value = row_data

    def _do_read_cell(self, p):
        val = self.ws[p["cell"]].value
        self.last_read_value = val
        logger.info(f"Cell {p['cell']} = {val}")
        return val

    def _do_clear_range(self, p):
        range_ref = p.get("range", "")
        if not range_ref:
            raise ValueError("Clear range requires a cell or range")
        if ":" not in range_ref:
            self.ws[range_ref].value = None
            return
        for row in self.ws[range_ref]:
            for cell in row:
                cell.value = None

    def _do_clear_all(self, p):
        for row in self.ws.iter_rows():
            for cell in row:
                cell.value = None

    def _do_clear_format(self, p):
        from openpyxl.styles import Font, PatternFill, Alignment, Border
        for cell in self._iter_cells(p["range"]):
            cell.font      = Font()
            cell.fill      = PatternFill()
            cell.alignment = Alignment()
            cell.border    = Border()

    def _do_copy_range(self, p):
        self._clipboard = {"cells": self._capture_range(p.get("range"))}

    def _do_cut_range(self, p):
        range_ref = p.get("range")
        self._clipboard = {"cells": self._capture_range(range_ref)}
        for cell in self._iter_cells(range_ref):
            cell.value = None

    def _do_paste_range(self, p):
        self._paste_clipboard(p.get("cell", "A1"), include_styles=True)

    def _do_paste_values_only(self, p):
        self._paste_clipboard(p.get("cell", "A1"), include_styles=False)

    def _do_undo(self, p):
        if not self._undo_stack:
            logger.info("Undo stack is empty")
            return
        self._redo_stack.append(self._snapshot())
        self._restore_workbook(self._undo_stack.pop())

    def _do_redo(self, p):
        if not self._redo_stack:
            logger.info("Redo stack is empty")
            return
        self._undo_stack.append(self._snapshot())
        self._restore_workbook(self._redo_stack.pop())

    # â”€â”€ Font & Style â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_set_bold(self, p):
        from openpyxl.styles import Font
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                bold=p.get("bold", True),
                italic=cell.font.italic,
                size=cell.font.size,
                name=cell.font.name,
                color=cell.font.color
            )

    def _do_set_italic(self, p):
        from openpyxl.styles import Font
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                italic=p.get("italic", True),
                bold=cell.font.bold,
                size=cell.font.size,
                name=cell.font.name
            )

    def _do_set_underline(self, p):
        from openpyxl.styles import Font
        val = "single" if p.get("underline", True) else None
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                underline=val,
                bold=cell.font.bold,
                italic=cell.font.italic,
                size=cell.font.size
            )

    def _do_set_strikethrough(self, p):
        from openpyxl.styles import Font
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                strike=True,
                bold=cell.font.bold,
                italic=cell.font.italic,
                size=cell.font.size
            )

    def _do_set_font_size(self, p):
        from openpyxl.styles import Font
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                size=int(p["size"]),
                bold=cell.font.bold,
                italic=cell.font.italic,
                name=cell.font.name
            )

    def _do_set_font_name(self, p):
        from openpyxl.styles import Font
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                name=p["name"],
                bold=cell.font.bold,
                italic=cell.font.italic,
                size=cell.font.size
            )

    def _do_set_font_color(self, p):
        from openpyxl.styles import Font
        color = _xl_color(p["color"])
        for cell in self._iter_cells(p["range"]):
            cell.font = Font(
                color=color,
                bold=cell.font.bold,
                italic=cell.font.italic,
                size=cell.font.size,
                name=cell.font.name
            )

    def _do_set_bg_color(self, p):
        from openpyxl.styles import PatternFill
        fill = PatternFill(
            start_color=p["color"],
            end_color=p["color"],
            fill_type="solid"
        )
        for cell in self._iter_cells(p["range"]):
            cell.fill = fill

    def _do_set_border(self, p):
        from openpyxl.styles import Border, Side
        side   = Side(style=p.get("style", "thin"))
        border = Border(left=side, right=side, top=side, bottom=side)
        for cell in self._iter_cells(p["range"]):
            cell.border = border

    def _do_remove_border(self, p):
        from openpyxl.styles import Border
        for cell in self._iter_cells(p["range"]):
            cell.border = Border()

    def _do_set_alignment(self, p):
        from openpyxl.styles import Alignment
        horiz = p.get("alignment", "left")
        for cell in self._iter_cells(p["range"]):
            cell.alignment = Alignment(
                horizontal=horiz,
                vertical=cell.alignment.vertical,
                wrap_text=cell.alignment.wrap_text
            )

    def _do_set_vertical_alignment(self, p):
        from openpyxl.styles import Alignment
        for cell in self._iter_cells(p["range"]):
            cell.alignment = Alignment(
                vertical=p.get("alignment", "center"),
                horizontal=cell.alignment.horizontal
            )

    def _do_set_wrap_text(self, p):
        from openpyxl.styles import Alignment
        for cell in self._iter_cells(p["range"]):
            cell.alignment = Alignment(
                wrap_text=p.get("wrap", True),
                horizontal=cell.alignment.horizontal
            )

    def _do_set_number_format(self, p):
        for cell in self._iter_cells(p["range"]):
            cell.number_format = p.get("format", "General")

    # â”€â”€ Merge / Unmerge â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_merge_cells(self, p):
        self.ws.merge_cells(p["range"])

    def _do_unmerge_cells(self, p):
        range_ref = p["range"]
        if range_ref in [str(rng) for rng in self.ws.merged_cells.ranges]:
            self.ws.unmerge_cells(range_ref)

    # â”€â”€ Rows / Columns â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_insert_row(self, p):
        self.ws.insert_rows(int(p["row"]))

    def _do_insert_column(self, p):
        from openpyxl.utils.cell import column_index_from_string

        self.ws.insert_cols(column_index_from_string(p["column"].upper()))

    def _do_delete_row(self, p):
        row_idx = int(p["row"])
        self._remove_tables_for_structural_edit()
        self.ws.delete_rows(row_idx)

    def _do_delete_column(self, p):
        from openpyxl.utils.cell import column_index_from_string

        col_idx = column_index_from_string(p["column"].upper())
        self._remove_tables_for_structural_edit()
        self.ws.delete_cols(col_idx)

    def _do_set_row_height(self, p):
        self.ws.row_dimensions[int(p["row"])].height = float(p["height"])

    def _do_set_column_width(self, p):
        self.ws.column_dimensions[p["column"].upper()].width = float(p["width"])

    def _do_autofit_columns(self, p):
        from openpyxl.utils.cell import column_index_from_string

        range_ref = p.get("range", "") or ""
        if range_ref and ":" in range_ref:
            min_col, min_row, max_col, max_row = self._parse_range_bounds(range_ref)
        elif range_ref and re.fullmatch(r"[A-Z]{1,3}:[A-Z]{1,3}", range_ref.upper()):
            start_col, end_col = range_ref.upper().split(":")
            min_col = column_index_from_string(start_col)
            max_col = column_index_from_string(end_col)
            min_row, max_row = 1, self.ws.max_row
        else:
            min_col, max_col = 1, self.ws.max_column
            min_row, max_row = 1, self.ws.max_row

        for col_idx in range(min_col, max_col + 1):
            max_len = 0
            for row_idx in range(min_row, max_row + 1):
                value = self.ws.cell(row=row_idx, column=col_idx).value
                if value is None:
                    continue
                max_len = max(max_len, len(str(value)))
            col_letter = self.ws.cell(row=1, column=col_idx).column_letter
            self.ws.column_dimensions[col_letter].width = min(max_len + 4, 60)

    def _do_autofit_rows(self, p):
        range_ref = p.get("range", "") or ""
        if range_ref and ":" in range_ref:
            min_col, min_row, max_col, max_row = self._parse_range_bounds(range_ref)
        elif range_ref and re.fullmatch(r"[A-Z]{1,3}:[A-Z]{1,3}", range_ref.upper()):
            min_col, max_col = 1, self.ws.max_column
            min_row, max_row = 1, self.ws.max_row
        else:
            min_col, min_row, max_col, max_row = 1, 1, self.ws.max_column, self.ws.max_row

        for row_idx in range(min_row, max_row + 1):
            max_lines = 1
            for col_idx in range(min_col, max_col + 1):
                cell = self.ws.cell(row=row_idx, column=col_idx)
                if cell.value is None:
                    continue
                max_lines = max(max_lines, str(cell.value).count("\n") + 1)
            self.ws.row_dimensions[row_idx].height = max(15, max_lines * 15)

    def _do_hide_row(self, p):
        self.ws.row_dimensions[int(p["row"])].hidden = True

    def _do_unhide_row(self, p):
        self.ws.row_dimensions[int(p["row"])].hidden = False

    def _do_hide_column(self, p):
        self.ws.column_dimensions[p["column"].upper()].hidden = True

    def _do_unhide_column(self, p):
        self.ws.column_dimensions[p["column"].upper()].hidden = False

    # â”€â”€ Sheet Operations â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_add_sheet(self, p):
        self.wb.create_sheet(title=p.get("name", "Sheet"))

    def _do_delete_sheet(self, p):
        name = self._resolve_sheet_name(p.get("name"))
        if name in self.wb.sheetnames:
            del self.wb[name]

    def _do_rename_sheet(self, p):
        old_name = self._resolve_sheet_name(p.get("old_name"))
        new_name = p.get("new_name", "Sheet")
        if old_name and old_name in self.wb.sheetnames:
            self.wb[old_name].title = new_name
            return
        # If old name is not provided, rename the active sheet.
        self.ws.title = new_name

    def _do_duplicate_sheet(self, p):
        src_name = self._resolve_sheet_name(p.get("name")) or self.ws.title
        src = self.wb[src_name]
        self.wb.copy_worksheet(src)

    def _do_hide_sheet(self, p):
        name = self._resolve_sheet_name(p["name"])
        if name:
            self.wb[name].sheet_state = "hidden"

    def _do_unhide_sheet(self, p):
        name = self._resolve_sheet_name(p["name"])
        if name:
            self.wb[name].sheet_state = "visible"

    def _do_set_active_sheet(self, p):
        name = self._resolve_sheet_name(p["name"])
        if name:
            self.wb.active = self.wb[name]

    def _do_move_sheet(self, p):
        name = self._resolve_sheet_name(p.get("name"))
        if not name or name not in self.wb.sheetnames:
            return

        current_index = self.wb.sheetnames.index(name)
        raw_position = int(p.get("position", 1) or 1)
        if raw_position >= 9999:
            target_index = len(self.wb.sheetnames) - 1
        else:
            target_index = max(0, raw_position - 1)
        offset = target_index - current_index
        if offset:
            self.wb.move_sheet(name, offset=offset)

    def _do_protect_sheet(self, p):
        self.ws.protection.sheet    = True
        self.ws.protection.password = p.get("password", "")

    def _do_unprotect_sheet(self, p):
        from openpyxl.worksheet.protection import SheetProtection

        self.ws.protection = SheetProtection(sheet=False)

    def _do_protect_workbook(self, p):
        from openpyxl.workbook.protection import WorkbookProtection

        self.wb.security = WorkbookProtection(
            lockStructure=True,
            workbookPassword=p.get("password", ""),
        )

    def _do_unprotect_workbook(self, p):
        from openpyxl.workbook.protection import WorkbookProtection

        self.wb.security = WorkbookProtection(
            lockStructure=False,
            workbookPassword="",
        )

    # â”€â”€ Data Tools â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_freeze_panes(self, p):
        self.ws.freeze_panes = p["cell"]

    def _do_unfreeze_panes(self, p):
        self.ws.freeze_panes = None

    def _do_sort_range(self, p):
        reverse = p.get("order", "ascending") == "descending"
        region = list(self.ws[p["range"]])

        def text_key(row):
            return str(row[0].value).casefold()

        number_rows = [row for row in region if isinstance(row[0].value, (int, float))]
        text_rows = [
            row for row in region
            if row[0].value is not None and not isinstance(row[0].value, (int, float))
        ]
        blank_rows = [row for row in region if row[0].value is None]
        sorted_rows = (
            sorted(number_rows, key=lambda row: row[0].value, reverse=reverse)
            + sorted(text_rows, key=text_key, reverse=reverse)
            + blank_rows
        )
        sorted_values = [
            [cell.value for cell in row]
            for row in sorted_rows
        ]

        for row, values in zip(region, sorted_values):
            for cell, value in zip(row, values):
                cell.value = value

    def _do_filter_range(self, p):
        self.ws.auto_filter.ref = p["range"]

    def _do_remove_filter(self, p):
        self.ws.auto_filter.ref = None

    def _do_find_replace(self, p):
        find = str(p.get("find_text", ""))
        replace = str(p.get("replace_text", ""))
        if not find:
            logger.warning("Find/replace skipped: empty find text")
            return

        replacements = 0
        for row in self.ws.iter_rows():
            for cell in row:
                if cell.value is None or cell.data_type == "f":
                    continue
                text = str(cell.value)
                updated = re.sub(re.escape(find), replace, text, flags=re.IGNORECASE)
                if updated != text:
                    cell.value = updated
                    replacements += 1
        logger.info(f"Find/replace updated {replacements} cell(s)")

    def _do_remove_duplicates(self, p):
        from openpyxl.utils.cell import range_boundaries

        range_ref = p.get("range", "")
        if not range_ref or ":" not in range_ref:
            raise ValueError("Remove duplicates requires a range like A1:D100")

        min_col, min_row, max_col, max_row = range_boundaries(range_ref)
        rows = [
            [
                self.ws.cell(row=row_idx, column=col_idx).value
                for col_idx in range(min_col, max_col + 1)
            ]
            for row_idx in range(min_row, max_row + 1)
        ]

        seen = set()
        unique_rows = []
        for row in rows:
            key = tuple(row)
            if key in seen:
                continue
            seen.add(key)
            unique_rows.append(row)

        for offset, row in enumerate(unique_rows):
            for col_offset, value in enumerate(row):
                self.ws.cell(
                    row=min_row + offset,
                    column=min_col + col_offset,
                ).value = value

        for row_idx in range(min_row + len(unique_rows), max_row + 1):
            for col_idx in range(min_col, max_col + 1):
                self.ws.cell(row=row_idx, column=col_idx).value = None

        logger.info(
            f"Removed {len(rows) - len(unique_rows)} duplicate row(s) from {range_ref}"
        )

    def _do_text_to_columns(self, p):
        delimiter = p.get("delimiter", ",")
        range_ref = p.get("range", "")
        if not range_ref:
            raise ValueError("Text to columns requires a range")

        if ":" in range_ref:
            cells = list(self.ws[range_ref])
        else:
            cells = [(self.ws[range_ref],)]
        values = [
            [cell.value for cell in row]
            for row in cells
        ]

        def split_count(delim):
            if not delim:
                return 0
            return sum(
                1
                for row in values
                for value in row
                if value is not None and delim in str(value)
            )

        if split_count(delimiter) == 0:
            candidates = [",", "\t", ";", "|", "/", "-", " "]
            detected = max(candidates, key=split_count)
            if split_count(detected) > 0:
                delimiter = detected

        converted = 0
        for row_idx, row in enumerate(cells):
            for col_idx, cell in enumerate(row):
                value = values[row_idx][col_idx]
                if value is None:
                    continue
                parts = str(value).split(delimiter)
                if len(parts) <= 1:
                    continue
                for offset, part in enumerate(parts):
                    self.ws.cell(
                        row=cell.row,
                        column=cell.column + offset,
                    ).value = part.strip()
                converted += 1
        logger.info(
            f"Text to columns split {converted} cell(s) in {range_ref} "
            f"using delimiter {delimiter!r}"
        )
        if converted == 0:
            raise ValueError(
                f"No cells in {range_ref} contain delimiter {delimiter!r}"
            )

    def _do_create_named_range(self, p):
        from openpyxl.workbook.defined_name import DefinedName

        self.wb.defined_names.add(
            DefinedName(p["name"], attr_text=f"'{self.ws.title}'!{p['range']}")
        )

    def _do_add_conditional_formatting(self, p):
        from openpyxl.formatting.rule import ColorScaleRule
        rule = ColorScaleRule(
            start_type="min", start_color="FF0000",
            end_type="max",   end_color="00FF00"
        )
        self.ws.conditional_formatting.add(p["range"], rule)

    def _do_add_data_validation(self, p):
        from openpyxl.worksheet.datavalidation import DataValidation
        vals = p.get("values", [])
        if isinstance(vals, list):
            vals = ",".join(str(v) for v in vals)
        dv = DataValidation(type="list", formula1=f'"{vals}"')
        self.ws.add_data_validation(dv)
        dv.add(p["range"])

    def _do_insert_comment(self, p):
        from openpyxl.comments import Comment
        self.ws[p["cell"]].comment = Comment(p.get("text", ""), "Agent")

    def _do_delete_comment(self, p):
        self.ws[p["cell"]].comment = None

    def _do_insert_hyperlink(self, p):
        cell           = self.ws[p["cell"]]
        url            = p.get("url", "")
        cell.value     = p.get("text") or url or p["cell"]
        cell.hyperlink = url

    def _do_create_table(self, p):
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.utils.cell import coordinate_to_tuple

        start = p.get("start_cell", "A1")
        rows = max(2, int(p.get("rows", 5)))
        cols = max(1, int(p.get("cols", 3)))

        # Excel tables require a header row; generate defaults when missing.
        start_row, start_col = coordinate_to_tuple(start)
        for i in range(cols):
            header_cell = self.ws.cell(row=start_row, column=start_col + i)
            if header_cell.value is None or str(header_cell.value).strip() == "":
                header_cell.value = f"Column{i + 1}"

        end     = self._offset_cell(start, rows - 1, cols - 1)
        ref     = f"{start}:{end}"
        tbl     = Table(displayName=f"Table{len(self.ws.tables) + 1}", ref=ref)
        tbl.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9", showRowStripes=True
        )
        self.ws.add_table(tbl)

    def _do_insert_chart(self, p):
        from openpyxl.chart import BarChart, LineChart, PieChart, Reference
        from openpyxl.utils.cell import get_column_letter, range_boundaries

        chart_map = {
            "bar":  BarChart,
            "line": LineChart,
            "pie":  PieChart,
        }
        ChartClass = chart_map.get(p.get("chart_type", "bar"), BarChart)
        range_ref = p.get("range", "")
        if not range_ref or ":" not in range_ref:
            raise ValueError("Chart requires a data range like A1:B10")

        min_col, min_row, max_col, max_row = range_boundaries(range_ref)
        if min_row == max_row and min_col == max_col:
            raise ValueError("Chart range must include more than one cell")

        chart = ChartClass()
        chart.title = "Chart"

        if min_col < max_col:
            data = Reference(
                self.ws,
                min_col=min_col + 1,
                max_col=max_col,
                min_row=min_row,
                max_row=max_row,
            )
            chart.add_data(data, titles_from_data=True)
            categories = Reference(
                self.ws,
                min_col=min_col,
                min_row=min_row + 1,
                max_row=max_row,
            )
            chart.set_categories(categories)
        else:
            data = Reference(
                self.ws,
                min_col=min_col,
                max_col=max_col,
                min_row=min_row,
                max_row=max_row,
            )
            chart.add_data(data, titles_from_data=False)

        anchor = p.get("cell") or p.get("start_cell")
        if not anchor:
            anchor = f"{get_column_letter(max_col + 2)}{min_row}"
        self.ws.add_chart(chart, anchor)

    def _do_create_pivot_table(self, p):
        from collections import OrderedDict
        from openpyxl.styles import Font
        from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

        source_range = p.get("source_range", "")
        dest_cell = p.get("dest_cell", "A1")
        if not source_range or ":" not in source_range:
            raise ValueError("Pivot table requires a source range like A1:E100")

        min_col, min_row, max_col, max_row = range_boundaries(source_range)
        if min_row >= max_row:
            raise ValueError("Pivot table source range must include a header row and data rows")

        headers = [
            self.ws.cell(row=min_row, column=col).value or f"Column{col - min_col + 1}"
            for col in range(min_col, max_col + 1)
        ]
        data_rows = []
        for row_idx in range(min_row + 1, max_row + 1):
            values = [
                self.ws.cell(row=row_idx, column=col).value
                for col in range(min_col, max_col + 1)
            ]
            if any(value is not None for value in values):
                data_rows.append(values)

        if not data_rows:
            raise ValueError("Pivot table source range has no data rows")

        numeric_indexes = []
        for idx in range(1, len(headers)):
            if any(isinstance(row[idx], (int, float)) for row in data_rows):
                numeric_indexes.append(idx)

        groups = OrderedDict()
        for row in data_rows:
            key = row[0] if row[0] is not None else "(blank)"
            if key not in groups:
                groups[key] = {
                    "count": 0,
                    "sums": {idx: 0 for idx in numeric_indexes},
                }
            groups[key]["count"] += 1
            for idx in numeric_indexes:
                value = row[idx]
                if isinstance(value, (int, float)):
                    groups[key]["sums"][idx] += value

        dest_row, dest_col = coordinate_to_tuple(dest_cell)
        output_headers = [str(headers[0])]
        if numeric_indexes:
            output_headers.extend(f"Sum of {headers[idx]}" for idx in numeric_indexes)
        else:
            output_headers.append("Count")

        for offset, header in enumerate(output_headers):
            cell = self.ws.cell(row=dest_row, column=dest_col + offset)
            cell.value = header
            cell.font = Font(bold=True)

        for row_offset, (key, summary) in enumerate(groups.items(), start=1):
            self.ws.cell(row=dest_row + row_offset, column=dest_col).value = key
            if numeric_indexes:
                for col_offset, idx in enumerate(numeric_indexes, start=1):
                    self.ws.cell(
                        row=dest_row + row_offset,
                        column=dest_col + col_offset,
                    ).value = summary["sums"][idx]
            else:
                self.ws.cell(row=dest_row + row_offset, column=dest_col + 1).value = summary["count"]

        logger.info(
            f"Created pivot summary from {source_range} at {dest_cell} "
            f"with {len(groups)} row group(s)"
        )

    def _do_group_rows(self, p):
        start_row = int(p["start_row"])
        end_row = int(p["end_row"])
        if start_row > end_row:
            start_row, end_row = end_row, start_row
        self.ws.row_dimensions.group(start_row, end_row, hidden=False)

    def _do_ungroup_rows(self, p):
        start_row = int(p["start_row"])
        end_row = int(p["end_row"])
        if start_row > end_row:
            start_row, end_row = end_row, start_row
        for row_idx in range(start_row, end_row + 1):
            dimension = self.ws.row_dimensions[row_idx]
            dimension.outlineLevel = 0
            dimension.hidden = False
            dimension.collapsed = False

    def _do_insert_image(self, p):
        from openpyxl.drawing.image import Image
        import os
        path = p.get("path", "")
        if path and os.path.exists(path):
            img = Image(path)
            with open(path, "rb") as fh:
                img._cached_image_data = fh.read()
            self.ws.add_image(img, p.get("cell", "A1"))

    # â”€â”€ View / Print â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _do_set_zoom(self, p):
        level = max(10, min(400, int(p.get("level", 100))))
        self.ws.sheet_view.zoomScale = level

    def _do_set_print_area(self, p):
        range_ref = p.get("range", "")
        if not range_ref:
            raise ValueError("Print area requires a range")
        self.ws.print_area = range_ref

    def _do_set_print_setup(self, p):
        orientation = str(p.get("orientation", "portrait")).lower()
        if orientation not in ("portrait", "landscape"):
            orientation = "portrait"
        self.ws.page_setup.orientation = orientation

    def _do_spell_check(self, p):
        from openpyxl.styles import Font

        corrections = {
            "helo": "hello",
            "teh": "the",
            "recieve": "receive",
            "adress": "address",
            "occured": "occurred",
            "seperate": "separate",
            "definately": "definitely",
            "untill": "until",
            "becuase": "because",
            "langauge": "language",
            "comittee": "committee",
            "goverment": "government",
            "arguement": "argument",
        }
        report_name = "_SpellCheck"
        if report_name in self.wb.sheetnames:
            del self.wb[report_name]

        issues = []
        for row in self.ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                for word in re.findall(r"[A-Za-z']+", cell.value):
                    suggestion = corrections.get(word.lower())
                    if suggestion:
                        issues.append((cell.coordinate, word, suggestion))

        if not issues:
            logger.info("Spell check found no known spelling issues")
            return []

        report = self.wb.create_sheet(report_name)
        for col, header in enumerate(("Cell", "Word", "Suggestion"), start=1):
            cell = report.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)
        for row_idx, (cell_ref, word, suggestion) in enumerate(issues, start=2):
            report.cell(row=row_idx, column=1, value=cell_ref)
            report.cell(row=row_idx, column=2, value=word)
            report.cell(row=row_idx, column=3, value=suggestion)
        logger.info(f"Spell check wrote {len(issues)} issue(s) to {report_name}")
        return issues

    # â”€â”€ Save / Workbook â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€


    def _do_create_workbook(self, p):
        from openpyxl import Workbook
        current_path = getattr(self.wb, "_path", None)
        self.wb = Workbook()
        self.ws = self.wb.active
        if current_path:
            setattr(self.wb, "_path", current_path)

    def _do_open_workbook(self, p):
        # Open/load is handled by server-level lifecycle.
        return

    def _do_save_workbook(self, p):
        path = getattr(self.wb, "_path", "output.xlsx")
        self._rehydrate_image_refs()
        self.wb.save(path)
        setattr(self.wb, "_path", path)
        self._rehydrate_image_refs()

    def _do_save_workbook_as(self, p):
        filename = p.get("filename", "output")
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"
        self._rehydrate_image_refs()
        self.wb.save(filename)
        setattr(self.wb, "_path", filename)
        self._rehydrate_image_refs()

    def _do_close_workbook(self, p):
        logger.info("Workbook closed (session ended)")

    # â”€â”€ Helpers â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

    def _capture_range(self, range_ref):
        if not range_ref:
            raise ValueError("Clipboard operation requires a source range")
        rows = self.ws[range_ref] if ":" in range_ref else ((self.ws[range_ref],),)
        captured = []
        for row in rows:
            captured_row = []
            for cell in row:
                captured_row.append({
                    "value": cell.value,
                    "font": copy(cell.font),
                    "fill": copy(cell.fill),
                    "border": copy(cell.border),
                    "alignment": copy(cell.alignment),
                    "number_format": cell.number_format,
                    "protection": copy(cell.protection),
                })
            captured.append(captured_row)
        return captured

    def _paste_clipboard(self, target_cell, include_styles=True):
        if not self._clipboard:
            raise ValueError("Clipboard is empty")
        from openpyxl.utils.cell import coordinate_to_tuple

        start_row, start_col = coordinate_to_tuple(target_cell)
        for row_offset, row in enumerate(self._clipboard["cells"]):
            for col_offset, src in enumerate(row):
                cell = self.ws.cell(
                    row=start_row + row_offset,
                    column=start_col + col_offset,
                )
                cell.value = src["value"]
                if include_styles:
                    cell.font = copy(src["font"])
                    cell.fill = copy(src["fill"])
                    cell.border = copy(src["border"])
                    cell.alignment = copy(src["alignment"])
                    cell.number_format = src["number_format"]
                    cell.protection = copy(src["protection"])

    def _offset_cell(self, cell_ref, row_offset, col_offset):
        m = re.match(r'([A-Z]+)(\d+)', cell_ref.upper())
        if not m:
            return cell_ref
        col     = m.group(1)
        row     = int(m.group(2))
        col_num = sum(
            (ord(c) - 64) * (26 ** i)
            for i, c in enumerate(reversed(col))
        )
        new_col_num = col_num + col_offset
        new_col     = ""
        while new_col_num > 0:
            new_col     = chr((new_col_num - 1) % 26 + 65) + new_col
            new_col_num = (new_col_num - 1) // 26
        return f"{new_col}{row + row_offset}"
