from datetime import datetime
import logging
import os
from pathlib import Path
from typing import Any, Optional, Union
from PySide6.QtCore import QThread, Signal
from PySide6.QtWidgets import QCheckBox

from src.libs import GET_CN0

logger = logging.getLogger(__name__)


class CN0Attr:
    def __init__(self):
        self.result_path: str = ""
        self.filepath: str = ""
        self.check_list: list[Union[str, QCheckBox]] = []

        self.dt_start: Optional[datetime] = None
        self.dt_end: Optional[datetime] = None
        self.time_window: int = 0
        self.utc_date: Optional[str] = None
        self.probe_results: list[dict] = []

    def create(self):
        if not self.filepath:
            return

        self.result_path = os.path.join(self.filepath, "cn0_result")
        os.makedirs(self.result_path, exist_ok=True)


class CN0Processor(CN0Attr):
    def __init__(self):
        super().__init__()
        self.callback: Any = None

    def process_data(self):
        self.check_list: list[str] = [
            check_file.text() if isinstance(check_file, QCheckBox) else check_file
            for check_file in self.check_list
        ]

        reports = []
        for file in self.check_list:
            self.print_msg(f"开始处理文件: {file}")
            report = GET_CN0.build_report_from_log(
                Path(self.filepath, file),
                self.dt_start,
                self.dt_end,
                self.time_window,
                self.utc_date,
            )
            if report:
                reports.append(report)

            self.print_msg(f"文件处理完成: {file}")

        self.print_msg(f"生成报告中...")
        html = GET_CN0.generate_html(reports, "cn")
        out_path = Path(self.result_path) / "GNSS_CN0.html"
        out_path.write_text(html, encoding="utf-8")
        self.print_msg(f"报告生成完成")

    def probe_times(self) -> list[dict]:
        """时间探测：只扫描勾选日志的 RMC/GGA 时间，不解析 GSV"""
        self.check_list: list[str] = [
            check_file.text() if isinstance(check_file, QCheckBox) else check_file
            for check_file in self.check_list
        ]

        self.probe_results = []
        for file in self.check_list:
            result = GET_CN0.probe_log_time(Path(self.filepath, file), self.utc_date)
            self.probe_results.append(result)
            if result["first"] and result["last"]:
                time_info = GET_CN0.format_time_info(result["first"], result["last"])
            else:
                time_info = "无有效时间"
            self.print_msg(f"时间探测 {file}: {time_info}")

        return self.probe_results

    def print_msg(self, msg: str):
        if self.callback == print:
            msg = f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')} {msg}"
        self.callback(msg)


class CN0UIProcessor(QThread):
    log_signal = Signal(str)
    end_signal = Signal()
    probe_signal = Signal(object)

    def __init__(self):
        QThread.__init__(self)
        self.processor = CN0Processor()
        self.mode: str = "report"

    def run(self):
        self.processor.create()
        self.processor.callback = self.log_signal.emit

        if self.mode == "probe":
            self.probe_signal.emit(self.processor.probe_times())
        else:
            self.processor.process_data()
        self.end_signal.emit()


class CN0WebProcessor:
    def __init__(self):
        self.processor = CN0Processor()
        self.mode: str = "report"

    def run(self):
        self.processor.create()
        self.processor.callback = print

        if self.mode == "probe":
            self.processor.probe_times()
        else:
            self.processor.process_data()
