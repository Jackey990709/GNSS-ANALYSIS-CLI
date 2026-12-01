"""波特率切换测试报告：把各波特率分析结果填入 BaudRate_Switch_Test Report 模板。"""

from __future__ import annotations

import os
import shutil
from copy import copy, deepcopy
from datetime import datetime
from typing import Optional

from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange

from src.util.const import LocalPath
from src.util.logger import logger

DEFAULT_NAME_PATTERN = "BaudRate_Switch_Test Report_{timestamp}.xlsx"

# 模板结构：B8 记录测试前配置指令，第 11 行为数据行模板（B~J 列），后续行按其样式复制
SETUP_ROW = 8
SETUP_COLUMN = 2
DATA_START_ROW = 11
FIRST_COLUMN = 2
LAST_COLUMN = 10  # J 列 备注
TEST_COUNT_COLUMN = 4  # D 列 Test count
DEFAULT_TEST_COUNT = "2h"  # 模板 D11 为空时的兜底值


class BaudRateSwitchReport:
    """波特率切换 Excel 报告生成器：一次写入所有波特率记录"""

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
        default_path = str(LocalPath.BAUD_RATE_SWITCH_TEMPLATE)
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
            port=self.case_params.get("port", "ALL"),
        )
        path = os.path.join(self.folder_path, name)

        # 同一秒内重复运行时不覆盖已有报告，追加序号
        if os.path.exists(path):
            stem, ext = os.path.splitext(path)
            index = 1
            while os.path.exists(f"{stem}_{index}{ext}"):
                index += 1
            path = f"{stem}_{index}{ext}"
        return path

    # ==================== Setup 文案 ====================
    def setup_text(self) -> str:
        """B8 记录测试前的配置指令（按用户输入的波特率命令列表生成）"""
        baud_list = self.case_params.get("dev_BaudSwitich_BaudList")
        if not isinstance(baud_list, (list, tuple)) or not baud_list:
            return "参数配置"

        lines = []
        for entry in baud_list:
            if not isinstance(entry, (list, tuple)) or not entry:
                continue
            commands = []
            for sub in entry[1:]:
                if isinstance(sub, (list, tuple)):
                    commands.extend(str(cmd) for cmd in sub if str(cmd).strip())
                elif str(sub).strip():
                    commands.append(str(sub))
            lines.append(f"{entry[0]}: {', '.join(commands)}")

        return "\n".join(lines) if lines else "参数配置"

    # ==================== 行写入 ====================
    @staticmethod
    def _write_row(ws, row: int, entry: dict, test_count: str) -> None:
        ws.cell(row=row, column=2, value=entry.get("baud", ""))
        ws.cell(row=row, column=3, value=entry.get("module", ""))
        ws.cell(row=row, column=4, value=test_count)
        ws.cell(row=row, column=5, value=entry.get("checksum", ""))
        ws.cell(row=row, column=6, value=entry.get("miss_package", ""))
        ws.cell(row=row, column=7, value=entry.get("miss_sentence", ""))
        ws.cell(row=row, column=8, value=entry.get("gsv_order", ""))
        ws.cell(row=row, column=9, value=entry.get("result", ""))
        ws.cell(row=row, column=10, value=entry.get("remark", ""))

    # ==================== 模板样式复制 ====================
    @staticmethod
    def _clone_data_row_style(ws, last_row: int) -> None:
        """模板只有一行数据区，按第 11 行复制行高与单元格样式到后续数据行"""
        source_row = DATA_START_ROW
        source_height = ws.row_dimensions[source_row].height
        for row in range(source_row + 1, last_row + 1):
            if source_height:
                ws.row_dimensions[row].height = source_height
            for column in range(FIRST_COLUMN, LAST_COLUMN + 1):
                source = ws.cell(row=source_row, column=column)
                if source.has_style:
                    ws.cell(row=row, column=column)._style = copy(source._style)

    @staticmethod
    def _extend_result_validation(ws, last_row: int) -> None:
        """Result 列的下拉验证随数据行一起扩展（模板只覆盖 I11）"""
        validations = ws.data_validations.dataValidation
        if not validations:
            return
        target = MultiCellRange(f"I{DATA_START_ROW}:I{last_row}")
        for validation in validations:
            validation.sqref = target

    @staticmethod
    def _extend_conditional_formatting(ws, last_row: int) -> None:
        """Pass/Fail 配色来自条件格式，需把模板的行范围扩展到末条记录"""
        if last_row <= DATA_START_ROW:
            return

        sources = [(cf.sqref, cf.rules) for cf in ws.conditional_formatting]
        if not sources:
            return

        # 重建条件格式列表：按原列区间把行范围扩到 last_row，规则逐块深拷贝
        ws.conditional_formatting = ConditionalFormattingList()
        for sqref, rules in sources:
            for cell_range in sqref.ranges:
                if cell_range.min_row < DATA_START_ROW:
                    target = str(cell_range)
                else:
                    target = (
                        f"{get_column_letter(cell_range.min_col)}{DATA_START_ROW}:"
                        f"{get_column_letter(cell_range.max_col)}{last_row}"
                    )
                for rule in rules:
                    ws.conditional_formatting.add(target, deepcopy(rule))

    # ==================== 对外接口 ====================
    def gen_report(self, rows: Optional[list] = None) -> Optional[str]:
        if not rows:
            logger.warning(f"没有可写入的波特率切换测试结果: {self.folder_path}")
            self._notify(f"没有可写入的波特率切换测试结果: {self.folder_path}")
            return None

        template_path = self._report_template_path()
        if not os.path.isfile(template_path):
            raise FileNotFoundError(f"Report template not found: {template_path}")

        os.makedirs(self.folder_path, exist_ok=True)
        report_path = self.report_path()
        tmp_report_path = f"{report_path}.tmp.xlsx"
        shutil.copyfile(template_path, tmp_report_path)

        wb = None
        try:
            wb = load_workbook(tmp_report_path)
            ws = wb.active
            if ws is None:
                raise RuntimeError("report worksheet not found")

            ws.cell(row=SETUP_ROW, column=SETUP_COLUMN, value=self.setup_text())

            # Test count 取模板 D11 的默认值，模板改了就跟着变
            test_count = (
                ws.cell(row=DATA_START_ROW, column=TEST_COUNT_COLUMN).value
                or DEFAULT_TEST_COUNT
            )
            for idx, entry in enumerate(rows):
                self._write_row(ws, DATA_START_ROW + idx, entry, test_count)

            last_row = DATA_START_ROW + len(rows) - 1
            self._clone_data_row_style(ws, last_row)
            self._extend_result_validation(ws, last_row)
            self._extend_conditional_formatting(ws, last_row)

            wb.save(tmp_report_path)
        finally:
            if wb is not None:
                wb.close()

        os.replace(tmp_report_path, report_path)
        logger.info(f"波特率切换报告已生成: {report_path}")
        self._notify(f"波特率切换报告已生成: {report_path}")
        return report_path
