"""Flash AGNSS 注入测试数据分析：解析明细 CSV 并生成 Excel 总报告。

模板区块：
- Setup: ANGSS注入        <- FlashAgnssInputTester 明细（TTFF 统计）
- Setup: 频繁AGNSS注入     <- FlashFrequentAgnssTester 明细（模块正常输出率）
- Setup: 不完整AGNSS注入   <- FlashIncompleteAgnssTester 明细（输出/版本/结果率）
"""

from __future__ import annotations

import csv
import logging
import os
import statistics
from datetime import datetime
from threading import Event
from typing import Any, Optional, TYPE_CHECKING, Union

if TYPE_CHECKING:
    from PySide6.QtWidgets import QCheckBox

from src.libs.flash_agnss_report import FlashAgnssReport

logger = logging.getLogger(__name__)

# 明细 CSV 表头（三种 AGNSS 用例共用部分列名）
CSV_TEST_CONDITIONS = "Test conditions"
CSV_RESTART_MODE = "Restart mode"
CSV_COUNT = "Count"
CSV_UTC = "UTC"
CSV_NMEA_UTC = "NMEA-UTC"
CSV_TTFF = "TTFF(s)"
CSV_FIX_RESULT = "定位结果"
CSV_OUTPUT_OK = "模块正常输出"
CSV_CUT_POS = "断电位置(%)"
CSV_VERSION = "版本号"
CSV_RESULT = "结果"
CSV_FAIL_COMMENTS = "Fail Comments"

# Remark 列去重明细：最多列出的不同错误条数 / 每条截断长度
DETAIL_MAX_ITEMS = 10
DETAIL_MAX_CHARS = 90


class FlashAgnssAttr:
    def __init__(self):
        self.result_path: str = ""
        self.filepath: str = ""
        self.std_mode: bool = False
        self.is_ttff: bool = False
        self.check_list: list[Union[str, QCheckBox]] = []
        self.stop_event: Optional[Event] = None

        # 后处理从 project remark 注入的 case 参数（模板路径/时长/fix_timeout 等）
        self.case_params: dict = {}

    def create(self):
        if not self.filepath:
            return

        # Flash AGNSS 报告直接写在数据目录（与 Flash 压力处理一致）
        self.result_path = self.filepath


class FlashAgnssProcessor(FlashAgnssAttr):
    def __init__(self):
        self.callback: Any = None
        super().__init__()

    def process_static_data(self, std_mode=False, is_ttff=False):
        agnss_rows: list[dict] = []
        frequent_rows: list[dict] = []
        incomplete_rows: list[dict] = []
        self.check_list = self._normalize_check_list()  # type: ignore

        for file in self._dedup_latest(self.check_list):
            if self.stop_event and self.stop_event.is_set():
                return

            self.print_msg(f"开始处理文件: {file}")

            kind, row_entry = self._gen_result(file)  # type: ignore
            if row_entry is None:
                continue

            if kind == "agnss":
                agnss_rows.append(row_entry)
            elif kind == "frequent":
                frequent_rows.append(row_entry)
            else:
                incomplete_rows.append(row_entry)

            self.print_msg(
                f"{file} 完成: kind={kind}, total={row_entry.get('total', 0)}, "
                f"passed={row_entry.get('passed', 0)}, failed={row_entry.get('failed', 0)}, "
                f"count={row_entry.get('count', 0)}"
            )

        self.print_msg(f"生成报告中...")

        FlashAgnssReport(
            self.result_path or self.filepath,
            self.case_params,
            notify=self.callback,
        ).gen_report(agnss_rows, frequent_rows, incomplete_rows)

        self.print_msg(f"报告生成完成")

    # ==================== 明细 CSV 汇总 ====================
    def _gen_result(self, file: str) -> tuple[Optional[str], Optional[dict]]:
        """把单份明细 CSV 汇总成报告行；返回 (区块类型, 汇总行)"""
        path = os.path.join(self.filepath, file)
        try:
            with open(path, "r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f)
                fields = reader.fieldnames or []
                rows = list(reader)
        except OSError:
            logger.error(f"明细 CSV 读取失败: {path}")
            self.print_msg(f"明细 CSV 读取失败: {file}")
            return None, None

        if not rows:
            self.print_msg(f"{file} 无测试记录，跳过")
            return None, None

        if CSV_OUTPUT_OK in fields:
            kind = "frequent"
        elif CSV_CUT_POS in fields:
            kind = "incomplete"
        else:
            kind = "agnss"

        base = {
            "module": self._module_from_file(file),
            "total": len(rows),
            "fail_comments": self._fail_comments(rows),
        }

        if kind == "frequent":
            return kind, self._summarize_frequent(rows, base)
        if kind == "incomplete":
            return kind, self._summarize_incomplete(rows, base)
        return kind, self._summarize_agnss(rows, base)

    def _summarize_agnss(self, rows: list[dict], base: dict) -> dict:
        ttff_values = []
        timeout = 0
        failed = 0
        for row in rows:
            raw_ttff = (row.get(CSV_TTFF) or "").strip()
            comment = (row.get(CSV_FAIL_COMMENTS) or "").strip()
            fix_ok = (row.get(CSV_FIX_RESULT) or "").strip() == "Y"
            if raw_ttff:
                try:
                    ttff_values.append(float(raw_ttff))
                except ValueError:
                    pass
            if not fix_ok:
                timeout += 1
            if comment:
                failed += 1

        base.update(
            passed=len(rows) - failed,
            failed=failed,
            count=len(rows),
            ttff_avg=round(statistics.mean(ttff_values), 3) if ttff_values else "",
            ttff_max=round(max(ttff_values), 3) if ttff_values else "",
            ttff_min=round(min(ttff_values), 3) if ttff_values else "",
            timeout_rate=f"{timeout / len(rows) * 100:.1f}%" if rows else "",
            output_rate="100%",
            result="PASS" if failed == 0 else "FAIL",
        )
        return base

    def _summarize_frequent(self, rows: list[dict], base: dict) -> dict:
        output_ok = 0
        failed = 0
        for row in rows:
            if (row.get(CSV_OUTPUT_OK) or "").strip() == "Y":
                output_ok += 1
            if (row.get(CSV_FAIL_COMMENTS) or "").strip():
                failed += 1

        base.update(
            passed=len(rows) - failed,
            failed=failed,
            count=len(rows),
            output_rate=f"{output_ok / len(rows) * 100:.1f}%" if rows else "",
            result="PASS" if failed == 0 else "FAIL",
        )
        return base

    def _summarize_incomplete(self, rows: list[dict], base: dict) -> dict:
        output_ok = 0
        version_ok = 0
        version_checked = 0
        result_ok = 0
        failed = 0
        for row in rows:
            if (row.get("输出检查") or "").strip() == "Y":
                output_ok += 1
            version = (row.get(CSV_VERSION) or "").strip()
            if version:
                version_checked += 1
                if version == "Y":
                    version_ok += 1
            if (row.get(CSV_RESULT) or "").strip() == "Y":
                result_ok += 1
            if (row.get(CSV_FAIL_COMMENTS) or "").strip():
                failed += 1

        base.update(
            passed=len(rows) - failed,
            failed=failed,
            count=len(rows),
            output_rate=f"{output_ok / len(rows) * 100:.1f}%" if rows else "",
            version_rate=(
                f"{version_ok / version_checked * 100:.1f}%" if version_checked else "-"
            ),
            content_rate=f"{result_ok / len(rows) * 100:.1f}%" if rows else "",
            result="PASS" if failed == 0 else "FAIL",
        )
        return base

    def _fail_comments(self, rows: list[dict]) -> str:
        """Fail Comments 去重摘要：按出现次数降序，最多 10 条"""
        counter: dict[str, int] = {}
        for row in rows:
            comment = (row.get(CSV_FAIL_COMMENTS) or "").strip()
            if comment:
                counter[comment] = counter.get(comment, 0) + 1

        if not counter:
            return ""

        items = sorted(counter.items(), key=lambda item: item[1], reverse=True)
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

    # ==================== 命名/参数 ====================
    @staticmethod
    def _module_from_file(file: str) -> str:
        """去掉 case 前缀（首个下划线之前）和 .csv 后缀，如 LC29HCA_DSA4_COM5_20261119115452"""
        name = os.path.splitext(os.path.basename(file))[0]
        return name.split("_", 1)[1] if "_" in name else name

    def print_msg(self, msg: str):
        if self.callback == print:
            msg = f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')} {msg}"
        self.callback(msg)

    @staticmethod
    def _dedup_latest(check_list: list[str]) -> list[str]:
        """相同 module_port 的文件只保留时间戳最新的一份"""
        latest: dict[str, tuple[str, str]] = {}
        for file in check_list:
            name = os.path.splitext(os.path.basename(file))[0]
            parts = name.split("_")
            if len(parts) >= 3 and parts[-1].isdigit() and len(parts[-1]) == 14:
                key, timestamp = "_".join(parts[1:-1]), parts[-1]
            else:
                key, timestamp = name, ""
            if key not in latest or timestamp > latest[key][1]:
                latest[key] = (file, timestamp)
        return [item[0] for item in latest.values()]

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

    class FlashAgnssUIProcessor(QThread):
        log_signal = Signal(str)
        end_signal = Signal()

        def __init__(self):
            QThread.__init__(self)
            self.processor = FlashAgnssProcessor()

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


class FlashAgnssWebProcessor:
    def __init__(self):
        self.processor = FlashAgnssProcessor()
        self.processor.callback = print

    def run(self):
        self.processor.create()
        self.processor.process_static_data(
            std_mode=self.processor.std_mode,
            is_ttff=self.processor.is_ttff,
        )
