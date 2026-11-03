"""Flash 指令压力测试数据分析：解析明细 CSV 并生成 Excel 总报告。"""

from __future__ import annotations

import csv
import json
import logging
import os
from datetime import datetime
from threading import Event
from typing import Any, Optional, TYPE_CHECKING, Union

if TYPE_CHECKING:
    from PySide6.QtWidgets import QCheckBox

from src.libs.flash_press_report import FlashPressReport

logger = logging.getLogger(__name__)

# 明细 CSV 表头（FlashPressTester 生成）：Test Item,Count,UTC,Fail Comments
CSV_TEST_ITEM = "Test Item"
CSV_COUNT = "Count"
CSV_FAIL_COMMENTS = "Fail Comments"
CSV_FILE_PREFIX = "flash_press_"

# Remark 列去重明细：最多列出的不同错误条数 / 每条截断长度
DETAIL_MAX_ITEMS = 10
DETAIL_MAX_CHARS = 90


class FlashPressAttr:
    def __init__(self):
        self.result_path: str = ""
        self.filepath: str = ""
        self.std_mode: bool = False
        self.is_ttff: bool = False
        self.check_list: list[Union[str, QCheckBox]] = []
        self.stop_event: Optional[Event] = None

        # 后处理从 project remark 注入的 case 参数（模板路径/表名/duration 等）
        self.case_params: dict = {}

    def create(self):
        if not self.filepath:
            return

        # Flash 压力报告直接写在数据目录（与 Low Power 模版处理一致）
        self.result_path = os.path.join(self.filepath, "..")


class FlashPressProcessor(FlashPressAttr):
    def __init__(self):
        self.callback: Any = None
        super().__init__()

    def process_static_data(self, std_mode=False, is_ttff=False):
        rows: list[dict] = []
        self.check_list: list[str] = self._normalize_check_list()

        for file in self.check_list:
            if self.stop_event and self.stop_event.is_set():
                return

            self.print_msg(f"开始处理文件: {file}")

            row_entry = self._gen_result(file)
            if row_entry is None:
                continue

            rows.append(row_entry)
            self.print_msg(
                f"{file} 完成: total={row_entry['passed'] + row_entry['failed']}, "
                f"passed={row_entry['passed']}, failed={row_entry['failed']}, "
                f"count={row_entry['count']}, duration={row_entry['duration']}"
            )

        self.print_msg(f"生成报告中...")

        FlashPressReport(
            self.result_path or self.filepath,
            self.case_params,
            notify=self.callback,
        ).gen_report(rows)

        self.print_msg(f"报告生成完成")

    def _gen_result(self, file: str) -> Optional[dict]:
        """把单份明细 CSV 汇总成报告行（Fail Comments 非空即判失败）"""
        path = os.path.join(self.filepath, file)
        total = failed = 0
        count = 0
        item_name = ""
        fail_counter: dict[str, int] = {}

        try:
            with open(path, "r", encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    total += 1
                    if not item_name:
                        item_name = (row.get(CSV_TEST_ITEM) or "").strip()
                    raw_count = (row.get(CSV_COUNT) or "").strip()
                    if raw_count.isdigit():
                        count = max(count, int(raw_count))
                    comment = (row.get(CSV_FAIL_COMMENTS) or "").strip()
                    if comment:
                        failed += 1
                        fail_counter[comment] = fail_counter.get(comment, 0) + 1
        except OSError:
            logger.error(f"明细 CSV 读取失败: {path}")
            self.print_msg(f"明细 CSV 读取失败: {file}")
            return None

        if total == 0:
            self.print_msg(f"{file} 无测试记录，跳过")
            return None

        port = self._port_from_file(file)
        return {
            "item_name": item_name or self._item_name_from_file(file),
            "module": self._module_name(port),
            "setup": json.dumps(self.case_params, ensure_ascii=False),
            "passed": total - failed,
            "failed": failed,
            "count": count or total,
            "duration": self._duration(),
            "fail_comments": self._format_fail_comments(fail_counter),
        }

    def _format_fail_comments(self, fail_counter: dict[str, int]) -> str:
        """去重明细：按出现次数降序，最多 10 条，超出注明省略种类数"""
        if not fail_counter:
            return ""

        items = sorted(fail_counter.items(), key=lambda item: item[1], reverse=True)
        parts = []
        for comment, times in items[:DETAIL_MAX_ITEMS]:
            short = (
                comment
                if len(comment) <= DETAIL_MAX_CHARS
                else comment[:DETAIL_MAX_CHARS] + "..."
            )
            parts.append(f"{short} ×{times}" if times > 1 else short)

        omitted = len(items) - DETAIL_MAX_ITEMS
        if omitted > 0:
            parts.append(f"...另有 {omitted} 种错误")
        return " | ".join(parts)

    def _duration(self) -> Optional[float]:
        """按时间跑记时长（小时），按次数跑（dev_flashReset_num 非 0）返回 None"""
        if str(self.case_params.get("dev_flashReset_num", 0)).strip() not in ("0", ""):
            return None

        duration = self.case_params.get("dev_flashPress_duration")
        if isinstance(duration, bool):
            return None
        if isinstance(duration, (int, float)):
            return duration
        if isinstance(duration, str):
            try:
                return float(duration)
            except ValueError:
                return None
        return None

    def _module_name(self, port: str) -> str:
        oc_name = str(self.case_params.get("oc_name", "")).strip()
        return f"{oc_name}_{port}".strip("_")

    @staticmethod
    def _port_from_file(file: str) -> str:
        """明细 CSV 命名：flash_press_<port>_<yyyymmdd>_<hhmmss>.csv"""
        name = os.path.splitext(os.path.basename(file))[0]
        if name.startswith(CSV_FILE_PREFIX):
            name = name[len(CSV_FILE_PREFIX) :]
        parts = name.rsplit("_", 2)
        return parts[0] if len(parts) == 3 else name

    @staticmethod
    def _item_name_from_file(file: str) -> str:
        """CSV 里没有 Test Item 时，退回用文件名兜底"""
        return os.path.splitext(os.path.basename(file))[0]

    def print_msg(self, msg: str):
        if self.callback == print:
            msg = f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')} {msg}"
        self.callback(msg)

    def _normalize_check_list(self) -> list[str]:
        """标准化检查列表, 处理QCheckBox对象"""
        return [
            (
                check_file.text()  # type: ignore[union-attr]
                if callable(getattr(check_file, "text", None))
                else check_file
            )
            for check_file in self.check_list
        ]


try:
    from PySide6.QtCore import QThread, Signal

    class FlashPressUIProcessor(QThread):
        log_signal = Signal(str)
        end_signal = Signal()

        def __init__(self):
            QThread.__init__(self)
            self.processor = FlashPressProcessor()

        def check_file(self):
            check_list = [
                (
                    check_file.text()  # type: ignore[union-attr]
                    if callable(getattr(check_file, "text", None))
                    else check_file
                )
                for check_file in self.processor.check_list
            ]

            for file in check_list:
                if not os.path.exists(os.path.join(self.processor.filepath, file)):
                    self.log_signal.emit(f"<font color='red'>{file}文件不存在</font>")
                    return False

            return True

        def run(self):
            if not self.check_file():
                self.end_signal.emit()
                return

            self.processor.create()
            self.processor.callback = self.log_signal.emit

            self.processor.process_static_data(
                std_mode=self.processor.std_mode,
                is_ttff=self.processor.is_ttff,
            )
            self.end_signal.emit()

except ImportError:
    pass


class FlashPressWebProcessor:
    def __init__(self):
        self.processor = FlashPressProcessor()
        self.processor.callback = print

    def run(self):
        self.processor.create()
        self.processor.process_static_data(
            std_mode=self.processor.std_mode,
            is_ttff=self.processor.is_ttff,
        )
