"""波特率切换测试数据分析：解析汇总 CSV，逐条分析日志并生成 Excel 报告。

分层约定：
- 本模块负责从用例汇总 CSV 取参数、逐条统计日志异常并写 _err_info.csv；
- src/libs/baud_rate_switch_report.py 负责把统计结果写入 Excel 模板。

统计口径取自历史脚本 test_baud_rate_switch_analysis.py：
校验和错误、RMC 时间间隔异常（丢包）、包内语句缺失（丢语句）、GSV MsgNo 乱序。
"""

from __future__ import annotations

import ast
import csv
import os
import re
import traceback
from datetime import datetime
from pathlib import Path
from threading import Event
from typing import Any, Optional, Union

from src.libs.baud_rate_switch_report import BaudRateSwitchReport
from src.util.logger import logger

# 汇总 CSV 表头（gnss_auto_test 的 test_baud_rate_switch 生成）
CSV_BAUD = "Baud"
CSV_LOG_FILE = "log_file"
CSV_RMC_STS = "rmc_sts"
CSV_RMC_INTERVAL = "rmc_interval"
CSV_STS_LIST = "sts_list"
CSV_FIXED_STS_NUM = "fixed_sts_num"
CSV_PORT = "Port"
CSV_REQUIRED = (CSV_BAUD, CSV_LOG_FILE, CSV_RMC_STS, CSV_STS_LIST)

# 逐行匹配：GSV 取 (头部, NoMsg, MsgNo)，GSA 只取头部
GSV_PATTERN = re.compile(r"(\$[A-Z]{2}GSV),(\d+),(\d+),")
GSA_PATTERN = re.compile(r"(\$[A-Z]{2}GSA),")

# 从行内抠出一条语句：$ 句头起，有 *XX 则截到校验和止，无则取到行尾（保留截断语句）
SENTENCE_PATTERN = re.compile(r"\$[A-Z]{2}[A-Z]{3},[^\r\n*]*(?:\*[0-9A-Fa-f]{2})?")

# CSV 里的 sts_list 是单帧原始序列，需归一化 GSV/GSA 头部才能与逐帧统计比对
GSV_HEADER_PATTERN = re.compile(r"^\$[A-Z]{2}GSV$")
GSA_HEADER_PATTERN = re.compile(r"^\$[A-Z]{2}GSA$")


class BaudRateSwitchAttr:
    def __init__(self):
        self.result_path: str = ""
        self.filepath: str = ""
        self.check_list: list[Union[str, Any]] = []
        self.stop_event: Optional[Event] = None

        # 后处理从 project remark 注入的 case 参数（配置指令等）
        self.case_params: dict = {}

    def create(self):
        if not self.filepath:
            return

        # 报告直接写在数据目录（与 Flash 系列、Low Power 模板处理一致）
        self.result_path = self.filepath


class BaudRateSwitchProcessor(BaudRateSwitchAttr):
    def __init__(self):
        self.callback: Any = None
        super().__init__()

    def process_static_data(self):
        rows: list[dict] = []

        for csv_file in self._normalize_check_list():
            if self.stop_event and self.stop_event.is_set():
                return

            self.print_msg(f"开始处理文件: {csv_file}")
            rows.extend(self._gen_rows(self._abs_path(csv_file)))

        self.print_msg("生成报告中...")

        report_path = BaudRateSwitchReport(
            self.result_path or self.filepath,
            self.case_params,
            notify=self.print_msg,
        ).gen_report(rows)

        if report_path:
            self.print_msg(f"报告生成完成: {report_path}（共 {len(rows)} 条记录）")

    # ── 输入解析 ──────────────────────────────────────────────
    def _gen_rows(self, csv_path: str) -> list[dict]:
        """把单份汇总 CSV 的每一行转成一条报告结果"""
        if not os.path.isfile(csv_path):
            self.print_msg(f"汇总 CSV 不存在: {csv_path}")
            return []

        try:
            with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f)
                if not reader.fieldnames or any(
                    name not in reader.fieldnames for name in CSV_REQUIRED
                ):
                    self.print_msg(f"汇总 CSV 表头不符合预期，跳过: {csv_path}")
                    return []
                records = list(reader)
        except OSError:
            logger.exception(f"汇总 CSV 读取失败: {csv_path}")
            self.print_msg(f"汇总 CSV 读取失败: {csv_path}")
            return []

        module_info = self._module_from_name(csv_path)
        rows: list[dict] = []
        for record in records:
            if self.stop_event and self.stop_event.is_set():
                return rows

            baud = (record.get(CSV_BAUD) or "").strip()
            baud_value: Union[int, str] = int(baud) if baud.isdigit() else (baud or "None")
            log_path = self._resolve_log(csv_path, record, module_info, baud)
            if not log_path:
                self.print_msg(f"波特率 {baud} 未找到对应日志，记为 Fail")
                rows.append(self._fail_row(baud_value, module_info, "日志缺失"))
                continue

            rmc_sts = (record.get(CSV_RMC_STS) or "").strip()
            if not rmc_sts:
                self.print_msg(f"波特率 {baud} 的 rmc_sts 为空，无法判定，记为 Fail")
                rows.append(self._fail_row(baud_value, module_info, "rmc_sts 缺失"))
                continue

            self.print_msg(f"开始分析日志: {os.path.basename(log_path)}")
            result = self._analyze_log(
                log_path=log_path,
                rmc_sts=rmc_sts,
                rmc_interval=self._parse_rmc_interval(record.get(CSV_RMC_INTERVAL)),
                fixed_sts_num=self._parse_fixed_sts_num(record.get(CSV_FIXED_STS_NUM)),
                sts_list=self._parse_sts_list(record.get(CSV_STS_LIST)),
            )
            if result is None:
                self.print_msg(f"{os.path.basename(log_path)} 分析失败，记为 Fail")
                rows.append(self._fail_row(baud_value, module_info, "分析失败"))
                continue

            result["baud"] = baud_value
            rows.append(result)
            self.print_msg(
                f"{os.path.basename(log_path)} 分析完成: "
                f"checksum={result['checksum']}, miss_package={result['miss_package']}, "
                f"miss_sentence={result['miss_sentence']}, gsv_order={result['gsv_order']}, "
                f"result={result['result']}"
            )

        return rows

    @staticmethod
    def _fail_row(baud: Union[int, str], module_info: str, remark: str) -> dict:
        """无法分析的记录仍要占一行，避免报告行数少于用例记录数"""
        return {
            "baud": baud,
            "module": module_info,
            "checksum": "-",
            "miss_package": "-",
            "miss_sentence": "-",
            "gsv_order": "-",
            "result": "Fail",
            "remark": remark,
        }

    # ── 日志统计 ──────────────────────────────────────────────
    def _analyze_log(
        self,
        log_path: str,
        rmc_sts: str,
        rmc_interval: Optional[float],
        fixed_sts_num: int,
        sts_list: list[str],
    ) -> Optional[dict]:
        """逐行统计一份日志，返回 {module, checksum, miss_package, miss_sentence, gsv_order, result}"""
        try:
            file_name = Path(log_path).name
            module_info = f"{file_name.split('_')[0]}_{file_name.split('_')[1]}"
            if rmc_interval is None:
                logger.warning(f"rmc_interval 缺失，丢包列记为 '-': {file_name}")

            line_num = 0
            start_flag = False  # 首条校验和正确的语句之前的数据不统计
            lt_time, nt_time = None, None
            one_packet_sts: list[str] = []
            err_info = {
                "checksum_error": [],
                "unexpected_rmc_interval": [],
                "unexpected_sts": [],
                "gsv_order_error": [],
            }

            expected_msg_no: dict[str, int] = {}  # 每个系统(如GP, BD)当前期望的 GSV 序号
            with open(log_path, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    line_num += 1
                    line_strip = line.strip()
                    if not line_strip or len(line_strip) < 5:
                        continue

                    # 从行内抠出语句（兼容乱码前缀与截断语句），抠不到则跳过
                    match = SENTENCE_PATTERN.search(line_strip)
                    if match is None:
                        continue
                    line_strip = match.group(0)

                    if self._calculate_checksum(line_strip):
                        start_flag = True
                    elif start_flag:
                        err_info["checksum_error"].append(
                            {
                                "line_num": line_num,
                                "values": lt_time,
                                "line": line_strip[-50:],
                            }
                        )

                    if not start_flag:
                        continue

                    if rmc_sts in line_strip:
                        self._check_packet_sts(
                            one_packet_sts, sts_list, fixed_sts_num, lt_time, line_num, err_info
                        )
                        one_packet_sts = [rmc_sts]

                        nt_time = self._extract_time_from_rmc(line_strip)
                        if not nt_time:
                            err_info["unexpected_rmc_interval"].append(
                                {
                                    "line_num": line_num,
                                    "values": "None",
                                    "line": line_strip[-50:],
                                }
                            )
                            lt_time = None
                            continue
                        if not lt_time:
                            lt_time = nt_time
                            continue

                        # RMC 时间间隔应为 rmc_interval，偏差即记为丢包
                        if rmc_interval is not None:
                            diff_seconds = (nt_time - lt_time).total_seconds() - rmc_interval
                            if diff_seconds:
                                err_info["unexpected_rmc_interval"].append(
                                    {
                                        "line_num": line_num,
                                        "values": "None",
                                        "line": line_strip[-50:],
                                    }
                                )
                        lt_time = nt_time

                    elif GSV_PATTERN.match(line_strip):
                        self._check_gsv_order(
                            line_strip, expected_msg_no, one_packet_sts, line_num, err_info
                        )

                    elif GSA_PATTERN.match(line_strip):
                        if one_packet_sts and "$XXGSA" not in one_packet_sts:
                            one_packet_sts.append("$XXGSA")

                    else:
                        # 其它语句只取头部，用于帧内语句比对
                        header = line_strip.split(",")[0] if "," in line_strip else line_strip
                        if one_packet_sts:
                            one_packet_sts.append(header)

            checksum_num = self._fail_or_pass(len(err_info["checksum_error"]))
            # rmc_interval 缺失时丢包无法判定，写 "-" 而不是误判为 Pass
            miss_package_num = (
                "-"
                if rmc_interval is None
                else self._fail_or_pass(len(err_info["unexpected_rmc_interval"]))
            )
            miss_sentence_num = self._fail_or_pass(len(err_info["unexpected_sts"]))
            gsv_order_num = self._fail_or_pass(len(err_info["gsv_order_error"]))
            metrics = [checksum_num, miss_package_num, miss_sentence_num, gsv_order_num]
            results = "Fail" if any(v.startswith("Fail") for v in metrics) else "Pass"

            self._write_err_info(log_path, err_info)

            return {
                "module": module_info,
                "checksum": checksum_num,
                "miss_package": miss_package_num,
                "miss_sentence": miss_sentence_num,
                "gsv_order": gsv_order_num,
                "result": results,
                "remark": "",
            }

        except Exception:
            logger.error(f"Error reading log file: {traceback.format_exc()}")
            return None

    def _check_packet_sts(
        self,
        one_packet_sts: list[str],
        sts_list: list[str],
        fixed_sts_num: int,
        lt_time,
        line_num: int,
        err_info: dict,
    ):
        """下一帧 RMC 到来前，校验上一帧包内语句"""
        if not one_packet_sts:
            return

        if fixed_sts_num == 1:
            # 语句完全固定：元素与顺序都必须与用例统计结果一致
            if one_packet_sts != sts_list:
                err_info["unexpected_sts"].append(
                    {
                        "line_num": line_num,
                        "values": lt_time,
                        "line": f"{one_packet_sts}-{sts_list}",
                    }
                )
            return

        # 语句数量固定但内容可变：仅允许 $XXGSV / $XXGSA 数量不同
        for sts in sts_list:
            if sts in one_packet_sts or sts in ("$XXGSV", "$XXGSA"):
                continue
            err_info["unexpected_sts"].append(
                {
                    "line_num": line_num,
                    "values": lt_time,
                    "line": f"{one_packet_sts}-{sts_list}",
                }
            )

    def _check_gsv_order(
        self,
        line: str,
        expected_msg_no: dict[str, int],
        one_packet_sts: list[str],
        line_num: int,
        err_info: dict,
    ):
        """按系统校验 GSV 的 MsgNo 连续性（1..NoMsg 循环）"""
        match = GSV_PATTERN.match(line)
        if match is None:
            return

        system_id = match.group(1)  # 例如: GPGSV, BDGSV
        total_msgs = int(match.group(2))  # NoMsg
        current_msg = int(match.group(3))  # MsgNo

        if one_packet_sts and "$XXGSV" not in one_packet_sts:
            one_packet_sts.append("$XXGSV")

        # MsgNo 回到 1 属于新一轮数据，不算乱序
        expected_no = expected_msg_no.get(system_id, 1)
        if current_msg != expected_no and current_msg != 1:
            err_info["gsv_order_error"].append(
                {
                    "line_num": line_num,
                    "values": f"{current_msg}/{total_msgs}",
                    "line": line.strip()[-50:],
                }
            )
            # 逐条只记 debug，异常条数由报告体现，避免低波特率日志刷屏
            logger.debug(
                f"GSV 顺序异常 line_num={line_num} system={system_id} "
                f"expected={expected_no} actual={current_msg}"
            )

        expected_msg_no[system_id] = 1 if current_msg == total_msgs else current_msg + 1

    def _write_err_info(self, log_path: str, err_info: dict):
        """异常明细写到日志旁，便于定位具体行；无异常则不生成文件"""
        if not any(err_info.values()):
            return

        out_path = f"{log_path[:-4]}_err_info.csv"
        try:
            with open(out_path, "w", encoding="utf-8-sig", newline="") as fw:
                writer = csv.writer(fw)
                writer.writerow(["Type", "Line Num", "Values", "Content"])
                for key, items in err_info.items():
                    for item in items:
                        writer.writerow([key, item["line_num"], item["values"], item["line"]])
        except OSError:
            logger.exception(f"异常明细写入失败: {out_path}")
            self.print_msg(f"异常明细写入失败: {os.path.basename(out_path)}")

    @staticmethod
    def _calculate_checksum(sentence: str) -> bool:
        try:
            checksum_status = sentence[-2:]
            data = sentence[1:-3]
            checksum = 0
            for char in data:
                checksum ^= ord(char)
            return checksum_status == hex(checksum)[2:].upper().zfill(2)
        except Exception:
            return False

    @staticmethod
    def _extract_time_from_rmc(line: str):
        """RMC 的 UTC 时间 + 日期拼成 datetime，用于间隔统计"""
        try:
            parts = line.split(",")
            time_str = parts[1] if len(parts) > 1 else None
            date_str = parts[9] if len(parts) > 9 else None
            if time_str and date_str:
                return datetime.strptime(date_str + time_str, "%d%m%y%H%M%S.%f")
        except Exception as e:
            logger.warning(f"Error extracting time from RMC: {e}")
        return None

    @staticmethod
    def _fail_or_pass(count: int) -> str:
        return f"Fail_{count}" if count else "Pass"

    # ── 输入定位 ──────────────────────────────────────────────
    def _resolve_log(
        self, csv_path: str, record: dict, module_info: str, baud: str
    ) -> Optional[str]:
        """优先用 CSV 里的 log_file，缺失时按 <version>_<port>_<baud>_*.log 兜底"""
        raw = (record.get(CSV_LOG_FILE) or "").strip()
        if raw and raw.lower() != "none":
            candidate = raw if os.path.isabs(raw) else os.path.join(self.filepath, raw)
            if os.path.isfile(candidate):
                return candidate

        folder = Path(csv_path).parent
        port = str(record.get(CSV_PORT) or "").strip()
        version = module_info.split("_")[0] if module_info else ""
        if not (port and baud):
            return None

        patterns = []
        if version:
            patterns.append(f"{version}_{port}_{baud}_*.log")
        patterns.append(f"*_{port}_{baud}_*.log")
        for pattern in patterns:
            matches = sorted(folder.glob(pattern))
            if matches:
                return str(matches[-1])
        return None

    @staticmethod
    def _module_from_name(path: str) -> str:
        """<version>_<port>_<yyyymmddhhmmss> -> <version>_<port>"""
        parts = Path(path).stem.split("_")
        return f"{parts[0]}_{parts[1]}" if len(parts) > 1 else Path(path).stem

    @staticmethod
    def _parse_sts_list(raw: Optional[str]) -> list[str]:
        """归一化单帧语句序列：GSV/GSA 只保留一个 $XXGSV / $XXGSA"""
        if not raw:
            return []
        try:
            value = ast.literal_eval(raw)
        except (ValueError, SyntaxError):
            logger.warning(f"sts_list 解析失败: {raw[:80]}")
            return []
        if not isinstance(value, (list, tuple)):
            return []

        normalized: list[str] = []
        for item in value:
            header = str(item).strip()
            if GSV_HEADER_PATTERN.match(header):
                if "$XXGSV" not in normalized:
                    normalized.append("$XXGSV")
                continue
            if GSA_HEADER_PATTERN.match(header):
                if "$XXGSA" not in normalized:
                    normalized.append("$XXGSA")
                continue
            normalized.append(header)
        return normalized

    @staticmethod
    def _parse_fixed_sts_num(raw: Optional[str]) -> int:
        try:
            return int(str(raw).strip())
        except (TypeError, ValueError):
            return 1

    @staticmethod
    def _parse_rmc_interval(raw: Optional[str]) -> Optional[float]:
        try:
            return float(str(raw).strip())
        except (TypeError, ValueError):
            return None

    # ── 工具方法 ──────────────────────────────────────────────
    def _abs_path(self, file: str) -> str:
        return file if os.path.isabs(file) else os.path.join(self.filepath, file)

    def _normalize_check_list(self) -> list[str]:
        """标准化检查列表，处理 QCheckBox 对象；为空时扫描目录内汇总 CSV"""
        if not self.check_list:
            return sorted(
                p.name
                for p in Path(self.filepath).glob("*.csv")
                if not p.name.endswith("_err_info.csv")
            )

        return [
            (
                check_file.text()  # type: ignore[union-attr]
                if callable(getattr(check_file, "text", None))
                else check_file
            )
            for check_file in self.check_list
        ]

    def print_msg(self, msg: str):
        if self.callback == print:
            msg = f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')} {msg}"
        if self.callback:
            self.callback(msg)


class BaudRateSwitchWebProcessor:
    def __init__(self):
        self.processor = BaudRateSwitchProcessor()
        self.processor.callback = print

    def run(self):
        self.processor.create()
        self.processor.process_static_data()
