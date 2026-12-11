"""Flash 指令压力测试报告：把明细 CSV 的统计结果填入 Flash 报告模板。"""

from __future__ import annotations

import os
import re
import shutil
from copy import copy
from datetime import datetime
from typing import Optional

from openpyxl import load_workbook
from openpyxl.styles import Border, Side

from src.util.const import LocalPath
from src.util.logger import logger

# 模板中 Test Item 表头行（B 列为 "Test Item"）由 _find_item_header_row 动态定位
DEFAULT_SHEET_NAME = "Flash_指令压力"
DEFAULT_NAME_PATTERN = "Flash_Command stress_Test Report_{timestamp}.xlsx"


def safe_name(text: str) -> str:
    """把端口/测试项名转换成可用于文件名和报告单元格的安全字符串"""
    safe = "".join(
        ch if ch.isalnum() or ch in ("-", "_", "(", ")") else "_" for ch in str(text)
    )
    while "__" in safe:
        safe = safe.replace("__", "_")
    return safe.strip("_")


class FlashPressReport:
    """Flash 压力测试 Excel 报告生成器（目录内明细全量重扫，一次性生成总报告）"""

    def __init__(
        self,
        folder_path: str,
        case_params: Optional[dict] = None,
        notify=None,
    ):
        self.folder_path = folder_path
        self.case_params = case_params if isinstance(case_params, dict) else {}
        self._notify = notify or (lambda message: None)

    # ==================== 报告：路径 ====================
    def _report_template_path(self) -> str:
        default_path = str(LocalPath.FLASH_PRESS_TEMPLATE)
        template_path = self.case_params.get("report_template_path", default_path)
        if not os.path.isabs(template_path):
            template_path = os.path.abspath(template_path)
        return template_path

    def _report_sheet_name(self) -> str:
        return self.case_params.get("report_sheet_name") or DEFAULT_SHEET_NAME

    def _report_name_pattern(self) -> str:
        return self.case_params.get("report_name_pattern") or DEFAULT_NAME_PATTERN

    def _task_timestamp(self) -> str:
        """报告名里的时间戳：优先取目录名开头的 14 位时间，否则用当前时间"""
        folder_name = os.path.basename(os.path.normpath(self.folder_path))
        timestamp = folder_name.split("_", 1)[0] if folder_name else ""
        if len(timestamp) == 14 and timestamp.isdigit():
            return timestamp
        return datetime.now().strftime("%Y%m%d%H%M%S")

    def report_path(self) -> str:
        report_name = self._report_name_pattern().format(
            version=self.case_params.get("version_info", "UNKNOWN"),
            port=safe_name(self.case_params.get("port", "ALL")),
            timestamp=self._task_timestamp(),
        )
        return os.path.join(self.folder_path, report_name)

    # ==================== 报告：样式与定位 ====================
    @staticmethod
    def _copy_row_style(ws, src_row: int, dst_row: int) -> None:
        if src_row <= 0 or dst_row <= 0:
            return
        src_dim = ws.row_dimensions[src_row]
        dst_dim = ws.row_dimensions[dst_row]
        dst_dim.height = src_dim.height
        dst_dim.hidden = src_dim.hidden
        dst_dim.outlineLevel = src_dim.outlineLevel
        for col in range(1, ws.max_column + 1):
            src_cell = ws.cell(row=src_row, column=col)
            dst_cell = ws.cell(row=dst_row, column=col)
            dst_cell._style = copy(src_cell._style)
            if src_cell.number_format:
                dst_cell.number_format = src_cell.number_format
            if src_cell.font:
                dst_cell.font = copy(src_cell.font)
            if src_cell.fill:
                dst_cell.fill = copy(src_cell.fill)
            if src_cell.border:
                dst_cell.border = copy(src_cell.border)
            if src_cell.alignment:
                dst_cell.alignment = copy(src_cell.alignment)
            if src_cell.protection:
                dst_cell.protection = copy(src_cell.protection)

    @staticmethod
    def _find_item_header_row(ws) -> Optional[int]:
        """定位报告表头行（B 列为 "Test Item"），其下即为各测试项占用的行块"""
        for row in range(1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            if b_val is not None and str(b_val).strip() == "Test Item":
                return row
        return None

    @staticmethod
    def _find_report_write_row(ws, item_name: str) -> Optional[int]:
        """按报告 B 列 Test Item 名称定位行"""
        target = (item_name or "").strip()
        if not target:
            return None
        for row in range(1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            if b_val is None:
                continue
            if target in str(b_val).strip():
                return row
        return None

    @staticmethod
    def _item_block_rows(ws, base_row: int) -> list:
        """返回某个 Test Item 占用的模板行区间（B 列为空且未到下一个 Item 的行，即多设备行）"""
        rows = [base_row]
        cursor = base_row + 1
        while cursor <= ws.max_row:
            b_val = ws.cell(row=cursor, column=2).value
            if b_val is not None and str(b_val).strip():
                break
            rows.append(cursor)
            cursor += 1
        return rows

    def _remove_untested_item_rows(self, ws, tested_items: set) -> list:
        """删除模板中本次未测试的 Test Item 行块，只保留实际跑过的测试项"""
        header_row = self._find_item_header_row(ws)
        if header_row is None:
            return []

        blocks = []
        for row in range(header_row + 1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            name = str(b_val).strip() if b_val is not None else ""
            if name:
                blocks.append([name, [row]])
            elif blocks:
                blocks[-1][1].append(row)

        removed = [name for name, _ in blocks if name not in tested_items]
        if not removed:
            return []
        kept_spans = {name: len(rows) for name, rows in blocks if name in tested_items}

        # delete_rows 不会同步合并且区间，先解除 item 区域的合并再删除
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row > header_row:
                ws.unmerge_cells(str(merged))

        for name, rows in reversed(blocks):
            if name not in tested_items:
                ws.delete_rows(rows[0], len(rows))

        # 保留项恢复 B/C/E 列的竖向合并
        for row in range(header_row + 1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            name = str(b_val).strip() if b_val is not None else ""
            span = kept_spans.get(name, 0)
            if span <= 1 or row + span - 1 > ws.max_row:
                continue
            for col in (2, 3, 5):
                ws.merge_cells(
                    start_row=row,
                    start_column=col,
                    end_row=row + span - 1,
                    end_column=col,
                )

        logger.info(f"Flash 压力报告删除未测试 Test Item: {removed}")
        return removed

    @staticmethod
    def _retarget_formula(formula: str, row: int) -> str:
        """把公式里的行号统一改写为目标行（如 =F9/(F9+G9) -> =F8/(F8+G8)）"""
        return re.sub(r"([A-Za-z]{1,3})\$?\d+", lambda m: f"{m.group(1)}{row}", formula)

    def _normalize_item_formulas(self, ws) -> None:
        """修正删除/插入行后逐行公式（Success% 等）的行号引用，并为插入的设备行补齐公式"""
        header_row = self._find_item_header_row(ws)
        if header_row is None:
            return

        block_start = None
        for row in range(header_row + 1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            if b_val is not None and str(b_val).strip():
                block_start = row
            if block_start is None:
                continue
            if all(ws.cell(row=row, column=col).value in (None, "") for col in (4, 6, 7)):
                continue
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                source = cell.value
                if not (isinstance(source, str) and source.startswith("=")):
                    source = ws.cell(row=block_start, column=col).value
                if not (isinstance(source, str) and source.startswith("=")):
                    continue
                new_value = self._retarget_formula(source, row)
                if cell.value != new_value:
                    cell.value = new_value

    def _apply_item_borders(self, ws) -> None:
        """为 item 区每行补齐细线网格，保证最后一行也有边框"""
        header_row = self._find_item_header_row(ws)
        if header_row is None:
            return

        border_cols = [
            col
            for col in range(2, ws.max_column + 1)
            if any(
                side.style
                for side in (
                    ws.cell(row=header_row, column=col).border.left,
                    ws.cell(row=header_row, column=col).border.right,
                    ws.cell(row=header_row, column=col).border.top,
                    ws.cell(row=header_row, column=col).border.bottom,
                )
            )
        ]
        if not border_cols:
            border_cols = list(range(2, 11))

        thin = Side(style="thin")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for row in range(header_row + 1, ws.max_row + 1):
            if all(ws.cell(row=row, column=col).value in (None, "") for col in (2, 4, 6, 7)):
                continue
            for col in border_cols:
                ws.cell(row=row, column=col).border = border

    def _merge_item_blocks(self, ws) -> None:
        """多串口时把同一 Test Item 的 B 列（Test Item）竖向合并，Setup 每行各填各的"""
        header_row = self._find_item_header_row(ws)
        if header_row is None:
            return

        blocks = []
        for row in range(header_row + 1, ws.max_row + 1):
            b_val = ws.cell(row=row, column=2).value
            name = str(b_val).strip() if b_val is not None else ""
            if name:
                blocks.append([row])
            elif blocks:
                blocks[-1].append(row)

        for rows in blocks:
            if len(rows) < 2:
                continue
            for row in rows[1:]:
                ws.cell(row=row, column=2, value=None)
            ws.merge_cells(
                start_row=rows[0], start_column=2, end_row=rows[-1], end_column=2
            )

    def _append_report_item_row(self, ws, item_name: str) -> int:
        """模板中不存在该 Test Item 时，在末尾追加一行"""
        style_row = ws.max_row
        new_row = style_row + 1
        self._copy_row_style(ws, style_row, new_row)
        ws.cell(row=new_row, column=2, value=item_name)
        self._notify(f"报告模板缺少 Test Item '{item_name}'，已在第 {new_row} 行追加")
        return new_row

    @staticmethod
    def _write_device_row(ws, row: int, row_entry: dict) -> None:
        ws.cell(row=row, column=3, value=row_entry.get("setup", ""))
        ws.cell(row=row, column=4, value=row_entry.get("module", ""))
        ws.cell(row=row, column=6, value=row_entry.get("passed", 0))
        ws.cell(row=row, column=7, value=row_entry.get("failed", 0))
        # Remark 列（J）：失败原因去重摘要，无失败时留空
        ws.cell(row=row, column=10, value=row_entry.get("fail_comments", ""))

        # Time/Count 列（E）：按时间跑记时长（小时），按次数跑记次数
        duration = row_entry.get("duration")
        count = row_entry.get("count")
        if duration is not None:
            ws.cell(row=row, column=5, value=f"{duration}H")
        elif count is not None:
            ws.cell(row=row, column=5, value=f"{count}次")

    # ==================== 对外接口 ====================
    def gen_report(self, rows: list) -> Optional[str]:
        """把明细统计结果一次性写入报告（目录内全量重扫，重复执行结果一致）"""
        if not rows:
            logger.warning(f"没有可写入的 Flash 压力测试结果: {self.folder_path}")
            return None

        template_path = self._report_template_path()
        if not os.path.isfile(template_path):
            raise FileNotFoundError(f"Report template not found: {template_path}")

        rows_by_item: dict = {}
        for row_entry in rows:
            item_name = row_entry.get("item_name")
            if not item_name:
                continue
            rows_by_item.setdefault(item_name, []).append(row_entry)

        report_path = self.report_path()
        tmp_report_path = f"{report_path}.tmp.xlsx"
        shutil.copyfile(template_path, tmp_report_path)
        wb = None
        try:
            wb = load_workbook(tmp_report_path)
            sheet_name = self._report_sheet_name()
            ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
            if ws is None:
                raise RuntimeError(f"report worksheet not found: {sheet_name}")

            self._remove_untested_item_rows(ws, set(rows_by_item))

            for item_name, row_entries in rows_by_item.items():
                base_row = self._find_report_write_row(ws, item_name)
                if base_row is None:
                    base_row = self._append_report_item_row(ws, item_name)

                block_rows = self._item_block_rows(ws, base_row)
                while len(block_rows) < len(row_entries):
                    insert_at = block_rows[-1] + 1
                    ws.insert_rows(insert_at, 1)
                    self._copy_row_style(ws, block_rows[-1], insert_at)
                    block_rows.append(insert_at)

                for idx, row_entry in enumerate(row_entries):
                    self._write_device_row(ws, block_rows[idx], row_entry)

            self._apply_item_borders(ws)
            self._merge_item_blocks(ws)
            self._normalize_item_formulas(ws)
            wb.save(tmp_report_path)
        finally:
            if wb is not None:
                wb.close()

        os.replace(tmp_report_path, report_path)
        logger.info(f"Flash 压力报告已生成: {report_path}")
        self._notify(f"Flash 压力报告已生成: {report_path}")
        return report_path
