"""低功耗启动压力测试报告：将 startup_result_dict 填入 LowPower_Test Report.xlsx。"""

from copy import copy
from datetime import datetime
from pathlib import Path

import openpyxl

from src.util.const import LocalPath
from src.util.logger import logger

# 模板中数据起始行（第 10、11 行为表头，第 12 行带边框样式，作为填充样板行）
START_ROW = 12
# 数据列范围 C~AH，与 startup_result_dict 中每行的 32 个取值一一对应
START_COLUMN = 3  # C
END_COLUMN = 34  # AH
# 样式列范围 B~AJ，额外覆盖模块名列（B）与 Result/备注列（AI、AJ）
STYLE_END_COLUMN = 36  # AJ
# 模块名所在列（B）
MODULE_COLUMN = 2


class StartupReport:
    """低功耗启动压力测试 Excel 报告生成器。"""

    def __init__(self, startup_result_dict: dict[str, list], folder_path: str):
        self.startup_result_dict = startup_result_dict
        self.folder_path = folder_path

    def gen_report(self):
        if not self.startup_result_dict:
            return

        template = Path(LocalPath.LOW_POWER_TEMPLATE)
        if not template.exists():
            logger.warning(f"低功耗报告模板不存在: {template}")
            return

        wb = openpyxl.load_workbook(template)
        try:
            ws = wb.active
            if ws is None:
                return

            # 第 12 行为样式样板行，写入的数据行复制其样式（含 B 列与 AI/AJ 列）
            template_styles = {
                column: copy(ws.cell(row=START_ROW, column=column)._style)
                for column in range(MODULE_COLUMN, STYLE_END_COLUMN + 1)
            }

            row_index = START_ROW
            for file, rows in self.startup_result_dict.items():
                if not rows:
                    continue

                block_start = row_index
                for values in rows:
                    # 先整体套用样板行样式，保证模块名/Result/备注列也有网格线
                    if row_index != START_ROW:
                        for column in range(MODULE_COLUMN, STYLE_END_COLUMN + 1):
                            ws.cell(row=row_index, column=column)._style = copy(
                                template_styles[column]
                            )

                    for offset, value in enumerate(values):
                        column = START_COLUMN + offset
                        if column > END_COLUMN:
                            break
                        ws.cell(row=row_index, column=column, value=value)
                    row_index += 1

                # 同一文件写在一起：块首行写模块名，多行时合并 B 列
                ws.cell(row=block_start, column=MODULE_COLUMN, value=file)
                if row_index - block_start > 1:
                    ws.merge_cells(
                        start_row=block_start,
                        start_column=MODULE_COLUMN,
                        end_row=row_index - 1,
                        end_column=MODULE_COLUMN,
                    )

            out_path = self._save(wb)
            logger.info(f"低功耗报告已生成: {out_path}")
        finally:
            wb.close()

    def _save(self, wb) -> Path:
        out_dir = Path(self.folder_path)
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / f"{datetime.now():%Y%m%d%H%M%S}_LowPower_Test Report.xlsx"
        wb.save(out_path)

        return out_path
