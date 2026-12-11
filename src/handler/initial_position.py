"""初始定位精度（Hot/Warm/Cold Start）数据处理。

复用 src/handler/position.py 的 NMEA 解析链路：
  _generate_dateframe() -> _handle_nmea() + _handle_dataframe()（含 format_pd）
  _calc_static_data()   -> E/N/U、distance（水平误差）、U（垂直误差）

数据格式：
  每种启动一份 log，内含多次启动；API_*.csv 每行带「文件名称」，
  按 [t0, 当前循环结束时间] 切窗口统计

统计口径（对应 "Initial Position accuracy_Test Report" 模板）：
  - t0：起始时刻 = csv 指令发送时间（UTC）；csv 缺失时退化为日志首条历元。
        复位前的残留历元会被剔除
  - TTFF / RTK 收敛时间：取 csv 实测值（OutTime 视为未收敛）
  - 参考坐标：外部提供的 Point（processor.point）
  - 第 Ns 水平精度：t0 + N 秒处最近有效历元的水平误差（超窗或无解留空）
  - 水平/垂直 CEP：有效历元 CEP50/68/95/99/100（CEP100 取 Max）
  - RTK Fix Rate：各定位类型历元占窗口内全部历元比例（1/2/5/4）
  - Fixed solution state：固定解后首个历元精度 + 固定解历元 CEP

用法：
  .venv\\Scripts\\python.exe -m src.handler.initial_position "<数据目录>"
"""

from __future__ import annotations

import csv
import logging
import os
from dataclasses import dataclass
from datetime import datetime
from typing import Optional

import numpy as np
import pandas as pd
from pandas._libs.tslibs.nattype import NaTType

from src.handler import EXPORT_COLUMNS
from src.handler.func import write_to_file
from src.handler.position import PositionProcessor
from src.libs.initial_position_report import (
    START_TYPES,
    InitialPositionReport,
    LogResult,
)
from src.util.const import File

logger = logging.getLogger(__name__)

# 精度采样时间点（模板 F~L 列）
ACC_SECONDS = (1, 5, 10, 15, 30, 60, 120)
# CEP 百分位（CEP50/68/95/99 + CEP100 取 Max）
CEP_PERCENTILES = (50, 68, 95, 99)
# X~AA 列：1-GPS / 2-DGPS / 5-Float / 4-Fix
FIX_RATE_LABELS = ("1", "2", "5", "4")
# 固定解窗口起点容差（秒）
FIX_WINDOW_TOLERANCE = 0.6


@dataclass
class TTFFRow:
    """测试工具输出的单次启动记录（API_*.csv 一行）"""

    start_type: str
    count: int
    cmd_time: pd.Timestamp | NaTType  # 指令发送时间（UTC），缺失为 NaT
    ttff: float
    end_time: pd.Timestamp | NaTType  # 当前循环结束时间（UTC），缺失为 NaT
    rtk_time: Optional[float]
    file_name: str = ""  # 新格式的「文件名称」列

    @property
    def no_fix(self) -> bool:
        """csv 记为 OutTime，视为窗口内未收敛"""
        return self.ttff >= 0 and self.rtk_time is None


# ==================== 工具函数 ====================
def _local_to_utc(value: str) -> pd.Timestamp | NaTType:
    """csv 本地时间字符串转为无时区的 UTC 时间（与 log 的 df.index 一致）"""
    ts = pd.to_datetime(value.strip(), errors="coerce")
    if pd.isna(ts):
        return pd.NaT
    local_tz = datetime.now().astimezone().tzinfo
    return ts.tz_localize(local_tz).tz_convert("UTC").tz_localize(None)


def _percentile_cep(values: pd.Series) -> Optional[list]:
    """返回 CEP50/68/95/99/100（100 取 Max）"""
    data = values.replace([np.inf, -np.inf], np.nan).dropna()
    if data.empty:
        return None
    result = [round(float(np.percentile(data, p)), 3) for p in CEP_PERCENTILES]
    result.append(round(float(data.max()), 3))
    return result


def _accuracy_at(
    df: pd.DataFrame, seconds: float, column: str, tolerance: float
) -> Optional[float]:
    """取时间轴上 seconds 处最近有效历元的误差值"""
    if df.empty:
        return None
    diff = (df["elapsed"] - seconds).abs().to_numpy()
    position = int(np.argmin(diff))
    if diff[position] > tolerance:
        return None
    value = df[column].iloc[position]
    return None if pd.isna(value) else round(float(value), 3)


class InitialPositionProcessor(PositionProcessor):
    """初始定位精度处理器：解析启动 log 并统计模板所需指标"""

    def __init__(self):
        super().__init__()
        # 只解析数据，不生成 ori/cal csv 和 report 目录
        self.action = 0

    def create(self):
        if not self.filepath:
            return
        
        self.result_path = os.path.join(self.filepath, "init_report")
        os.makedirs(self.result_path, exist_ok=True)

    # ==================== csv ====================
    def parse_ttff_csv(self) -> dict[str, list[TTFFRow]]:
        """读取 TTFF 记录（API_*.csv），按启动类型分组并按次数排序"""
        groups: dict[str, list[TTFFRow]] = {}

        for name in sorted(os.listdir(self.filepath)):
            if not name.lower().endswith(".csv"):
                continue

            try:
                with open(
                    os.path.join(self.filepath, name),
                    "r",
                    encoding="utf-8",
                    errors="ignore",
                    newline="",
                ) as f:
                    reader = csv.reader(f)
                    header = next(reader, None)
                    if not header or not any("TTFF" in cell for cell in header):
                        continue

                    for raw in reader:
                        if len(raw) < 5:
                            continue

                        start_type = raw[0].strip().replace(" Start", "").strip()
                        if start_type not in START_TYPES:
                            continue

                        try:
                            ttff = float(raw[4])
                        except ValueError:
                            continue

                        try:
                            rtk_time: Optional[float] = float(raw[6])
                        except (IndexError, ValueError):
                            rtk_time = None  # OutTime 等异常值视为未收敛

                        try:
                            count = int(float(raw[1]))
                        except ValueError:
                            count = len(groups.get(start_type, [])) + 1

                        groups.setdefault(start_type, []).append(
                            TTFFRow(
                                start_type=start_type,
                                count=count,
                                cmd_time=_local_to_utc(raw[2]),
                                ttff=ttff,
                                end_time=(
                                    _local_to_utc(raw[5]) if len(raw) > 5 else pd.NaT
                                ),
                                rtk_time=rtk_time,
                                file_name=(
                                    raw[7].strip() if len(raw) > 7 else ""
                                ),
                            )
                        )
            except OSError:
                continue

        return groups

    # ==================== 统计 ====================
    def _analyze_window(
        self, df: Optional[pd.DataFrame], start_type: str, item: TTFFRow, freq: float
    ) -> LogResult:
        """统计一份 log 中某次启动窗口的初始定位精度指标"""
        result = LogResult(name=item.file_name, start_type=start_type)
        if df is None or df.empty:
            return result

        # 按启动窗口切分，丢弃窗口外（复位前残留 / 上一次启动）的历元
        keep = (df.index >= item.cmd_time) & (df.index <= item.end_time)
        df = df[keep].copy()
        if df.empty:
            return result

        result.total_count = int(df.shape[0])
        mask = (
            (df["label"] != "0")
            & df["lat"].notna()
            & df["lng"].notna()
            & df["hgt"].notna()
        )
        if not mask.any():
            return result

        # elapsed 以窗口内首个定位历元为 0 点
        first_fix_time = df.index[mask.to_numpy()][0]
        df["elapsed"] = (pd.DatetimeIndex(df.index) - first_fix_time).total_seconds()

        valid = df[mask].copy()
        valid["horizontal"] = valid["distance"]
        valid["vertical"] = valid["U"].abs()
        result.valid_count = int(valid.shape[0])
        if valid.empty:
            return result

        # TTFF：优先取 csv 实测值
        if not np.isnan(item.ttff):
            result.ttff = round(float(item.ttff), 2)
        else:
            result.ttff = round(float(valid["elapsed"].min()), 2)

        # 第 1s/5s/.../120s 水平精度（相对首个定位历元），容差取一个采样间隔
        tolerance = 1.0 / freq if freq else 0.6
        result.acc = [
            _accuracy_at(valid, s, "horizontal", tolerance) for s in ACC_SECONDS
        ]

        # 水平 / 垂直 CEP
        result.hcep = _percentile_cep(valid["horizontal"])
        result.vcep = _percentile_cep(valid["vertical"])

        # 定位类型占比
        total = result.total_count
        result.fix_rate = [
            (
                round(float((df["label"] == label).sum()) / total * 100, 1)
                if total
                else None
            )
            for label in FIX_RATE_LABELS
        ]

        # 固定解窗口：csv 记为 OutTime 视为未收敛，整块留空
        if item.no_fix:
            fixed = valid.iloc[0:0]
            rtk_time: Optional[float] = None
        else:
            rtk_time = item.rtk_time
            if rtk_time is not None:
                # csv 的 rtk_time 从指令发送起算，换算到首个定位历元轴
                fixed = valid[
                    (valid["label"] == "4")
                    & (
                        valid["elapsed"]
                        >= rtk_time - item.ttff - FIX_WINDOW_TOLERANCE
                    )
                ]
            else:
                fixed = valid[valid["label"] == "4"]
                rtk_time = (
                    None if fixed.empty else round(float(fixed["elapsed"].min()), 1)
                )

        if not fixed.empty:
            first = fixed.iloc[0].to_dict()
            result.rtk_time = round(
                float(rtk_time if rtk_time is not None else first["elapsed"]), 1
            )
            result.fix_first_h = round(float(first["horizontal"]), 3)
            result.fix_first_v = round(float(first["vertical"]), 3)
            result.fix_hcep = _percentile_cep(fixed["horizontal"])
            result.fix_vcep = _percentile_cep(fixed["vertical"])

        return result

    # ==================== 流程 ====================
    def process_data(self, template: Optional[str] = None) -> Optional[str]:
        """解析目录内全部 log 并生成初始定位精度报告"""
        self.create()
        if not self.filepath:
            return None
        if isinstance(self.point, str):
            self.print_msg('<font color="red">未提供参考坐标 Point</font>')
            return None

        ttff_rows = self.parse_ttff_csv()

        results: dict[str, list[LogResult]] = {}
        for start_type in START_TYPES:
            items_rows = ttff_rows.get(start_type) or []
            items: list[LogResult] = []
            results[start_type] = items
            if not items_rows:
                continue

            # 同一启动类型的所有记录对应同一个 log
            file = items_rows[0].file_name
            if not os.path.isfile(os.path.join(self.filepath, file)):
                self.print_msg(f'<font color="red">{file} 不存在，跳过</font>')
                continue

            self.print_msg(f"开始解析文件: {file}")
            df, _, _, _, freq, _ = self._generate_dateframe(
                file, callback=self.callback
            )
            if df is None or df.empty:
                self.print_msg(f'<font color="red">{file} 无有效数据，跳过</font>')
                continue

            # 参考点为外部提供的 self.point，整份 log 统一计算 ENU / distance
            self._calc_static_data(df, float(freq))
            write_to_file(
                df[EXPORT_COLUMNS], self.result_path, f"{file[:-4]}{File.CALC_FILE_EXT}"
            )
            for index, item in enumerate(items_rows):
                item_result = self._analyze_window(df, start_type, item, float(freq))
                self.print_msg(
                    f"处理完成: {file} 第 {index + 1} 次"
                    f"（有效历元 {item_result.valid_count}/{item_result.total_count}）"
                )
                items.append(item_result)

        self.print_msg("生成报告中...")
        report_path = InitialPositionReport(
            results,
            self.filepath,
            template=template,
            notify=self.callback,
        ).gen_report()

        self._print_summary(results)
        self.print_msg("报告生成完成")
        return report_path

    def _print_summary(self, results: dict[str, list[LogResult]]) -> None:
        for start_type in START_TYPES:
            items = results.get(start_type) or []
            if not items:
                continue
            ttff_values = [item.ttff for item in items if item.ttff is not None]
            self.print_msg(
                f"{start_type} Start 共 {len(items)} 次"
                + (
                    f"，TTFF 平均 {np.mean(ttff_values):.2f}s" if ttff_values else ""
                )
            )
            for index, item in enumerate(items, start=1):
                cep50 = item.hcep[0] if item.hcep else None
                self.print_msg(
                    f"  {index:>2}. {item.name} TTFF={item.ttff} "
                    f"RTK={item.rtk_time} H-CEP50={cep50} "
                    f"valid={item.valid_count}/{item.total_count}"
                )


class InitialPositionWebProcessor:
    """命令行/脚本入口封装，与 PositionWebProcessor / BaudRateSwitchWebProcessor 一致"""

    def __init__(self, template: Optional[str] = None):
        self.processor = InitialPositionProcessor()
        self.processor.callback = print
        self.template = template

    def run(self) -> Optional[str]:
        return self.processor.process_data(template=self.template)
