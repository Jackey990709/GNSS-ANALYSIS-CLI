"""Flash AGNSS 注入测试报告：把明细 CSV 统计结果填入 Flash_AGNSS Input 模板。"""

from __future__ import annotations

import os
import re
import shutil
from copy import copy
from datetime import datetime
from typing import Optional

from openpyxl import load_workbook
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter

from src.util.const import LocalPath
from src.util.logger import logger

# 模板区块 "Setup: " 前缀关键词（B 列）
SECTION_AGNSS = "ANGSS"  # 温启动+AGNSS注入（TTFF 统计）
SECTION_FREQUENT = "频繁"  # 频繁 AGNSS 注入
SECTION_INCOMPLETE = "不完整"  # 不完整 AGNSS 注入

DEFAULT_NAME_PATTERN = "Flash_AGNSS Input_Test Report_{timestamp}.xlsx"
# Restart mode 模板固定 Warm Start
RESTART_WARM = "Warm Start"


def safe_name(text: str) -> str:
    """把端口/模块名转换成可用于文件名的安全字符串"""
    safe = "".join(
        ch if ch.isalnum() or ch in ("-", "_", "(", ")") else "_" for ch in str(text)
    )
    while "__" in safe:
        safe = safe.replace("__", "_")
    return safe.strip("_")


class FlashAgnssReport:
    """Flash AGNSS Excel 报告生成器：一次把三类区块数据写入模板"""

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
        default_path = str(LocalPath.FLASH_AGNSS_TEMPLATE)
        template_path = self.case_params.get("report_template_path", default_path)
        if not os.path.isabs(template_path):
            template_path = os.path.abspath(template_path)
        return template_path

    def _report_name_pattern(self) -> str:
        return self.case_params.get("report_name_pattern") or DEFAULT_NAME_PATTERN

    def report_path(self) -> str:
        # 实时时间戳：旧报告被 Excel 打开占用时，新报告也不会写入失败
        name = self._report_name_pattern().format(
            timestamp=datetime.now().strftime("%Y%m%d%H%M%S"),
            version=self.case_params.get("version_info", "UNKNOWN"),
            port=safe_name(self.case_params.get("port", "ALL")),
        )
        return os.path.join(self.folder_path, name)

    # ==================== 模板定位 ====================
    @staticmethod
    def _find_section_rows(ws) -> dict:
        """定位三个 Setup 区块的 {key: (setup_row, header_row, data_start_row)}"""
        sections: dict = {}
        for row in range(1, ws.max_row + 1):
            value = ws.cell(row=row, column=2).value
            if not isinstance(value, str) or not value.strip().startswith("Setup:"):
                continue
            text = value.strip()
            if SECTION_AGNSS in text:
                key = "agnss"
            elif SECTION_FREQUENT in text:
                key = "frequent"
            elif SECTION_INCOMPLETE in text:
                key = "incomplete"
            else:
                continue
            # 表头行：setup 行下方 B 列为 "Module" 的行
            header_row = None
            for cursor in range(row + 1, min(row + 5, ws.max_row + 1)):
                if str(ws.cell(row=cursor, column=2).value or "").strip() == "Module":
                    header_row = cursor
                    break
            if header_row is None:
                continue
            # agnss 区块表头占两行（F~J 子表头在 header_row+1），数据行从 header_row+2 开始
            data_start = header_row + (2 if key == "agnss" else 1)
            sections[key] = (row, header_row, data_start)
        return sections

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
    def _unmerge_from_row(ws, start_row: int) -> list:
        """解除 start_row 及之后的合并并返回其范围，供插行后平移重建"""
        removed = []
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row >= start_row:
                removed.append(
                    (merged.min_row, merged.min_col, merged.max_row, merged.max_col)
                )
                ws.unmerge_cells(str(merged))
        return removed

    @staticmethod
    def _apply_border(ws, row: int, min_col: int, max_col: int) -> None:
        thin = Side(style="thin")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col in range(min_col, max_col + 1):
            ws.cell(row=row, column=col).border = border

    @staticmethod
    def _merge_vertical(ws, start_row: int, end_row: int, columns: tuple) -> None:
        """同一区块多设备行时，把指定列竖向合并（值保留在首行）"""
        if end_row <= start_row:
            return
        for col in columns:
            ws.merge_cells(
                start_row=start_row, start_column=col, end_row=end_row, end_column=col
            )

    @staticmethod
    def _extend_result_cond_format(
        ws, column: int, start_row: int, end_row: int
    ) -> None:
        """把 Result 列首行的条件格式（PASS 蓝/FAIL 红）覆盖到本节所有数据行"""
        if column <= 0:
            return
        letter = get_column_letter(column)
        cf_list = ws.conditional_formatting
        rules = None
        for merged in list(cf_list._cf_rules.keys()):
            if str(merged) == f"{letter}{start_row}":
                if end_row <= start_row:
                    return
                rules = cf_list._cf_rules[merged]
                break
        if not rules:
            # 前面的区块插入行后本区块整体下移，单格范围未随之移动，按列回退匹配
            for merged in list(cf_list._cf_rules.keys()):
                if any(
                    one.min_col == column and one.max_col == column
                    for one in merged.sqref.ranges
                ):
                    rules = cf_list._cf_rules[merged]
                    break
        if not rules or end_row <= start_row:
            return
        cell_ref = re.compile(rf"(?<![A-Za-z]){letter}\d+")
        # add() 会向同一个列表追加，必须遍历副本
        for rule in list(rules):
            new_rule = copy(rule)
            # 公式按范围左上角相对引用，区块位置变动后必须改写
            new_rule.formula = [
                cell_ref.sub(f"{letter}{start_row}", f) for f in rule.formula
            ]
            cf_list.add(f"{letter}{start_row}:{letter}{end_row}", new_rule)

    def _remove_empty_sections(self, ws, rows_by_key: dict) -> None:
        """删除没有数据的区块（Setup 行到下一区块前），保留顶部表头"""
        sections = self._find_section_rows(ws)
        ordered = sorted(sections.items(), key=lambda item: item[1][0])
        for idx in range(len(ordered) - 1, -1, -1):
            key, (setup_row, _, _) = ordered[idx]
            if rows_by_key.get(key):
                continue
            end_row = (
                ordered[idx + 1][1][0] - 1 if idx + 1 < len(ordered) else ws.max_row
            )
            count = end_row - setup_row + 1
            merged_below = self._unmerge_from_row(ws, setup_row)
            heights = {
                row: (
                    ws.row_dimensions[row].height,
                    ws.row_dimensions[row].hidden,
                )
                for row in range(end_row + 1, ws.max_row + 1)
            }
            ws.delete_rows(setup_row, count)
            # delete_rows 不会平移行高，需手动对齐
            for row, (height, hidden) in heights.items():
                ws.row_dimensions[row - count].height = height
                ws.row_dimensions[row - count].hidden = hidden
            for r1, c1, r2, c2 in merged_below:
                if r1 > end_row:
                    ws.merge_cells(
                        start_row=r1 - count,
                        start_column=c1,
                        end_row=r2 - count,
                        end_column=c2,
                    )

        # 残留的空白分隔行会被误当作样板数据行，插入行因此丢失格式
        while ws.max_row > 1 and all(cell.value is None for cell in ws[ws.max_row]):
            ws.delete_rows(ws.max_row)

    # ==================== 区块写入 ====================
    def _write_section(
        self,
        ws,
        key: str,
        rows: list,
        write_row_func,
        merge_columns: tuple,
        max_col: int,
        seed_columns: tuple = (),
        result_column: int = 0,
    ) -> int:
        """把 rows 写入指定区块的数据区；模板行不足时插入并复制样式"""
        if not rows:
            return 0
        sections = self._find_section_rows(ws)
        info = sections.get(key)
        if info is None:
            logger.warning(f"报告模板缺少区块: {key}")
            self._notify(f"报告模板缺少区块: {key}，跳过")
            return 0

        _, header_row, data_start = info
        if not rows:
            return data_start

        # 样板行的固定取值（如 Criterion(s)），插入的行需要沿用
        seeds = {col: ws.cell(row=data_start, column=col).value for col in seed_columns}

        # 模板数据行数：到下一个区块前保留一行空行作为分隔，末区块算到表尾
        next_starts = [
            other[0]
            for name, other in sections.items()
            if name != key and other[0] > data_start
        ]
        if next_starts:
            available = max(min(next_starts) - data_start - 1, 1)
        else:
            available = max(ws.max_row - data_start + 1, 1)

        # 后续区块的合并区域不会随 insert_rows 下移，必须在插行前解除
        merged_below = self._unmerge_from_row(ws, data_start)
        extra = max(len(rows) - available, 0)
        insert_at = data_start + available

        if extra:
            ws.insert_rows(insert_at, extra)
            for idx in range(extra):
                self._copy_row_style(ws, data_start + available - 1, insert_at + idx)

        for r1, c1, r2, c2 in merged_below:
            if r1 >= insert_at:
                ws.merge_cells(
                    start_row=r1 + extra,
                    start_column=c1,
                    end_row=r2 + extra,
                    end_column=c2,
                )

        for idx, row_entry in enumerate(rows):
            row = data_start + idx
            write_row_func(ws, row, row_entry)
            for col, value in seeds.items():
                cell = ws.cell(row=row, column=col)
                if cell.value in (None, ""):
                    cell.value = value
            self._apply_border(ws, row, 2, max_col)

        self._merge_vertical(ws, data_start, data_start + len(rows) - 1, merge_columns)
        self._extend_result_cond_format(
            ws, result_column, data_start, data_start + len(rows) - 1
        )
        return data_start + len(rows)

    # ==================== 三个区块行写入 ====================
    @staticmethod
    def _write_agnss_row(ws, row: int, entry: dict) -> None:
        ws.cell(row=row, column=2, value=entry.get("module", ""))
        ws.cell(row=row, column=4, value=RESTART_WARM)
        ws.cell(row=row, column=5, value=entry.get("count", 0))
        ws.cell(row=row, column=6, value=entry.get("ttff_avg", ""))
        ws.cell(row=row, column=7, value=entry.get("ttff_max", ""))
        ws.cell(row=row, column=8, value=entry.get("ttff_min", ""))
        # I 列 Criterion(s) 保留模板值
        ws.cell(row=row, column=10, value=entry.get("timeout_rate", ""))
        ws.cell(row=row, column=11, value=entry.get("output_rate", ""))
        # L 列 Result 由测试工程师手填
        ws.cell(row=row, column=13, value=entry.get("fail_comments", ""))

    @staticmethod
    def _write_frequent_row(ws, row: int, entry: dict) -> None:
        ws.cell(row=row, column=2, value=entry.get("module", ""))
        ws.cell(row=row, column=4, value=RESTART_WARM)
        ws.cell(row=row, column=5, value=entry.get("count", 0))
        ws.cell(row=row, column=6, value=entry.get("output_rate", ""))
        ws.cell(row=row, column=7, value=entry.get("result", ""))
        ws.cell(row=row, column=8, value=entry.get("fail_comments", ""))

    @staticmethod
    def _write_incomplete_row(ws, row: int, entry: dict) -> None:
        ws.cell(row=row, column=2, value=entry.get("module", ""))
        ws.cell(row=row, column=4, value=RESTART_WARM)
        ws.cell(row=row, column=5, value=entry.get("count", 0))
        ws.cell(row=row, column=6, value=entry.get("output_rate", ""))
        ws.cell(row=row, column=7, value=entry.get("version_rate", ""))
        ws.cell(row=row, column=8, value=entry.get("content_rate", ""))
        ws.cell(row=row, column=9, value=entry.get("result", ""))
        ws.cell(row=row, column=10, value=entry.get("fail_comments", ""))

    # ==================== 对外接口 ====================
    def gen_report(
        self,
        agnss_rows: Optional[list] = None,
        frequent_rows: Optional[list] = None,
        incomplete_rows: Optional[list] = None,
    ) -> Optional[str]:
        if not (agnss_rows or frequent_rows or incomplete_rows):
            logger.warning(f"没有可写入的 Flash AGNSS 测试结果: {self.folder_path}")
            return None

        template_path = self._report_template_path()
        if not os.path.isfile(template_path):
            raise FileNotFoundError(f"Report template not found: {template_path}")

        report_path = self.report_path()
        tmp_report_path = f"{report_path}.tmp.xlsx"
        shutil.copyfile(template_path, tmp_report_path)
        wb = None
        try:
            wb = load_workbook(tmp_report_path)
            ws = wb.active
            if ws is None:
                raise RuntimeError("report worksheet not found")

            self._remove_empty_sections(
                ws,
                {
                    "agnss": agnss_rows,
                    "frequent": frequent_rows,
                    "incomplete": incomplete_rows,
                },
            )
            self._write_section(
                ws,
                "agnss",
                agnss_rows or [],
                self._write_agnss_row,
                merge_columns=(),
                max_col=13,
                seed_columns=(9,),
                result_column=12,
            )
            self._write_section(
                ws,
                "frequent",
                frequent_rows or [],
                self._write_frequent_row,
                merge_columns=(),
                max_col=8,
                result_column=7,
            )
            self._write_section(
                ws,
                "incomplete",
                incomplete_rows or [],
                self._write_incomplete_row,
                merge_columns=(),
                max_col=10,
                result_column=9,
            )
            wb.save(tmp_report_path)
        finally:
            if wb is not None:
                wb.close()

        os.replace(tmp_report_path, report_path)
        logger.info(f"Flash AGNSS 报告已生成: {report_path}")
        self._notify(f"Flash AGNSS 报告已生成: {report_path}")
        return report_path
