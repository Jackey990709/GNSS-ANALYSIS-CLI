"""初始定位精度报告：把统计结果填入
"Initial Position accuracy_Test Report" 模板（只做填表，统计逻辑在
src/handler/initial_position.py）。

模板结构：
  - Hot  Start：第 10~19 行（第 1~10 次）
  - Warm Start：第 30~39 行
  - Cold Start：第 50~59 行
  - E 列 TTFF，F~L 第 1/5/10/15/30/60/120s 水平精度，M~Q 水平 CEP，
    R~V 垂直 CEP，W 列 RTK 收敛时间，X~AA 定位类型占比，
    AB~AM 固定解状态（第 1 个固定解历元精度 + CEP），AN 列 Result 由人工填写
"""

from __future__ import annotations

import os
import shutil
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook

from src.util.logger import logger

# ==================== 模板结构 ====================
TEMPLATE_NAME = "Initial Position accuracy_Test Report_yyyymmdd-hhmmss.xlsx"
REPORT_NAME_PATTERN = "Initial Position accuracy_Test Report_{timestamp}.xlsx"

START_TYPES = ("Hot", "Warm", "Cold")
# 每种启动类型的首个数据行（模板每个 Module 预留 10 行）
START_ROWS = {"Hot": 10, "Warm": 30, "Cold": 50}
MAX_TEST_COUNT = 10

# 列索引（A=1）
COL_MODULE = 3  # C（每 10 行合并）
COL_TEST_COUNT = 4  # D
COL_TTFF = 5  # E
COL_ACC_FIRST = 6  # F~L
COL_HCEP = 13  # M~Q
COL_VCEP = 18  # R~V
COL_RTK_TIME = 23  # W
COL_FIX_RATE = 24  # X~AA
COL_FIX_FIRST_H = 28  # AB
COL_FIX_HCEP = 29  # AC~AG
COL_FIX_FIRST_V = 34  # AH
COL_FIX_VCEP = 35  # AI~AM


@dataclass
class LogResult:
    """单次启动的统计结果（handler 产出，report 消费）"""

    name: str
    start_type: str
    ttff: Optional[float] = None  # E 列
    acc: Optional[list] = None  # F~L：第 1/5/10/15/30/60/120s 水平精度
    hcep: Optional[list] = None  # M~Q：CEP50/68/95/99/100
    vcep: Optional[list] = None  # R~V
    rtk_time: Optional[float] = None  # W 列
    fix_rate: Optional[list] = None  # X~AA：1-GPS/2-DGPS/5-Float/4-Fix 占比
    fix_first_h: Optional[float] = None  # AB：固定解首个历元水平精度
    fix_hcep: Optional[list] = None  # AC~AG
    fix_first_v: Optional[float] = None  # AH：固定解首个历元高度精度
    fix_vcep: Optional[list] = None  # AI~AM
    valid_count: int = 0
    total_count: int = 0


class InitialPositionReport:
    """初始定位精度 Excel 报告生成器"""

    def __init__(
        self,
        results: dict[str, list[LogResult]],
        folder: str,
        template: Optional[str] = None,
        notify=None,
    ):
        self.results = results
        self.folder = folder
        self.template = template
        self._notify = notify or (lambda message: None)

    # ==================== 路径 ====================
    def template_path(self) -> str:
        if self.template:
            return os.path.abspath(self.template)
        return str(Path(__file__).parents[2] / "res" / "templates" / TEMPLATE_NAME)

    def report_path(self) -> str:
        name = REPORT_NAME_PATTERN.format(
            timestamp=datetime.now().strftime("%Y%m%d-%H%M%S")
        )
        path = os.path.join(self.folder, name)
        if os.path.exists(path):
            stem, ext = os.path.splitext(path)
            index = 1
            while os.path.exists(f"{stem}_{index}{ext}"):
                index += 1
            path = f"{stem}_{index}{ext}"
        return path

    # ==================== 行写入 ====================
    @staticmethod
    def _write(ws, row: int, column: int, value) -> None:
        if value is None:
            return
        ws.cell(row=row, column=column, value=value)

    @classmethod
    def _write_result(cls, ws, row: int, test_count: int, item: LogResult) -> None:
        ws.cell(row=row, column=COL_TEST_COUNT, value=test_count)
        cls._write(ws, row, COL_TTFF, item.ttff)

        for idx, value in enumerate(item.acc or []):
            cls._write(ws, row, COL_ACC_FIRST + idx, value)

        for idx, value in enumerate(item.hcep or []):
            cls._write(ws, row, COL_HCEP + idx, value)

        for idx, value in enumerate(item.vcep or []):
            cls._write(ws, row, COL_VCEP + idx, value)

        cls._write(ws, row, COL_RTK_TIME, item.rtk_time)

        for idx, value in enumerate(item.fix_rate or []):
            cls._write(ws, row, COL_FIX_RATE + idx, value)

        cls._write(ws, row, COL_FIX_FIRST_H, item.fix_first_h)
        for idx, value in enumerate(item.fix_hcep or []):
            cls._write(ws, row, COL_FIX_HCEP + idx, value)

        cls._write(ws, row, COL_FIX_FIRST_V, item.fix_first_v)
        for idx, value in enumerate(item.fix_vcep or []):
            cls._write(ws, row, COL_FIX_VCEP + idx, value)

    # ==================== 对外接口 ====================
    def gen_report(self) -> Optional[str]:
        if not any(self.results.values()):
            logger.warning(f"没有可写入的初始定位精度结果: {self.folder}")
            self._notify(f"没有可写入的初始定位精度结果: {self.folder}")
            return None

        template_path = self.template_path()
        if not os.path.isfile(template_path):
            raise FileNotFoundError(f"Report template not found: {template_path}")

        os.makedirs(self.folder, exist_ok=True)
        report_path = self.report_path()
        tmp_report_path = f"{report_path}.tmp.xlsx"
        shutil.copyfile(template_path, tmp_report_path)

        wb = None
        try:
            wb = load_workbook(tmp_report_path)
            ws = wb.active
            if ws is None:
                raise RuntimeError("report worksheet not found")

            for start_type, items in self.results.items():
                start_row = START_ROWS.get(start_type)
                if start_row is None:
                    continue
                if items:
                    ws.cell(row=start_row, column=COL_MODULE, value=items[0].name)
                for idx, item in enumerate(items[:MAX_TEST_COUNT]):
                    self._write_result(ws, start_row + idx, idx + 1, item)

            wb.save(tmp_report_path)
        finally:
            if wb is not None:
                wb.close()

        os.replace(tmp_report_path, report_path)
        logger.info(f"初始定位精度报告已生成: {report_path}")
        self._notify(f"初始定位精度报告已生成: {report_path}")
        return report_path
