from collections import defaultdict
from datetime import datetime, timedelta
from functools import reduce
from operator import xor
from pathlib import Path
import re
from typing import Any, Optional

__version__ = "1.0.0"  # CN0 版本号

# ====================== 绘图配置 ======================
OUTPUT_HTML = "./GNSS_CN0.html"  # 双语报告（右上角按钮切换中英文）
TIME_WINDOW_MIN = 0
TINY_BAR_MARK_PCT = 2.0
CHART_HEIGHT_PX = 256
USE_FIXED_Y_AXIS_0_45 = False
COLUMN_WIDTH_PX = 24
META_LABEL_WIDTH_PX = 72
FREQ_ROW_HEIGHT_PX = 14
FREQ_STACK_BOTTOM_PX = 4
# ==================================================

SERIES_COLOR_POOL = ["#1232BEB3", "#2ECC71", "#3498DB", "#F39C12", "#9B59B6", "#16A085"]

TALKER_TO_CONSTELLATION = {
    "GP": "G",  # GPS
    "GL": "R",  # GLONASS
    "GA": "E",  # Galileo
    "GB": "C",  # BeiDou（部分设备）
    "BD": "C",  # BeiDou（部分设备）
    "GQ": "J",  # QZSS
    "GI": "I",  # NavIC/IRNSS
    "GN": "N",  # 混合GNSS
}

CONSTELLATION_SIGNAL_MAP = {
    "G": {"0": "L1 C/A", "1": "L1 C/A", "6": "L2C", "8": "L5-Q"},
    "R": {"0": "G1 C/A", "1": "G1 C/A", "3": "G2 C/A"},
    "E": {"0": "E1", "1": "E5a", "2": "E5b", "5": "E6", "7": "E1"},
    "C": {
        "0": "B1I",
        "1": "B1I",
        "3": "B1C",
        "5": "B2a",
        "6": "B2b",
        "8": "B3I",
        "B": "B2I",
    },
    "J": {"0": "L1 C/A", "1": "L1 C/A", "6": "L2C", "8": "L5-Q"},
    "I": {"0": "L5", "1": "L5"},
}

CONSTELLATION_SIGNAL_ORDER = {
    "G": ["1", "6", "8"],
    "R": ["1", "3"],
    "E": ["1", "2", "5", "7"],
    "C": ["1", "3", "5", "6", "8", "B"],
    "J": ["1", "6", "8"],
    "I": ["1"],
    "N": ["1", "6", "8"],
}

SYSTEM_NAMES = {
    "G": "GPS",
    "R": "GLONASS",
    "E": "Galileo",
    "C": "BeiDou",
    "J": "QZSS",
    "I": "NavIC",
    "N": "Mixed",
}

SYSTEM_ORDER = ["G", "C", "R", "E", "J", "I", "N"]

I18N = {
    "cn": {
        "html_lang": "zh-CN",
        "html_title": "GNSS C/N0 卫星信号强度统计",
        "page_title": "GNSS 卫星 C/N0 信号强度统计",
        "meta_elev": "仰角",
        "meta_azim": "方位角",
        "max_label": "MAX",
        "min_label": "MIN",
        "system_sat_suffix": "颗",
        "report_sat_suffix": "颗卫星",
        "no_sat_data": "无可用卫星数据",
        "no_log_data": "无可用日志数据",
        "parsed": "解析",
        "parsed_suffix": "颗卫星",
        "skipped": "跳过",
        "skip_reason": "未解析到有效卫星数据",
        "no_logs_notice": "当前目录未找到可用 .log 日志，生成空页面提示",
        "html_generated": "HTML 已生成",
    },
    "en": {
        "html_lang": "en",
        "html_title": "GNSS C/N0 Satellite Signal Statistics",
        "page_title": "GNSS Satellite C/N0 Signal Strength Statistics",
        "meta_elev": "Elev",
        "meta_azim": "Azim",
        "max_label": "MAX",
        "min_label": "MIN",
        "system_sat_suffix": "sats",
        "report_sat_suffix": "satellites",
        "no_sat_data": "No satellite data available",
        "no_log_data": "No log data available",
        "parsed": "Parsed",
        "parsed_suffix": "satellites",
        "skipped": "Skipped",
        "skip_reason": "no valid satellite data parsed",
        "no_logs_notice": "No usable .log files found in current directory; generating empty page notice",
        "html_generated": "HTML generated",
    },
}


# 跨天判定容差：时刻回退超过该秒数视为跨午夜（探测与解析共用）
CROSS_DAY_TOLERANCE_SEC: int = 80000

# 语句提取正则：模块级预编译，逐行解析时直接复用
# 不锚定行首：日志行前可能带二进制碎片，需用 search 在行内定位语句
_SENTENCE_RE = re.compile(r"(\$[A-Z]{2}(?:RMC|GGA|GSV),[^*]*\*[0-9A-Fa-f]{2})")

# 时间探测正则：只关心 RMC / GGA
_PROBE_SENTENCE_RE = re.compile(r"(\$[A-Z]{2}(?:RMC|GGA),[^*]*\*[0-9A-Fa-f]{2})")


def _validate_checksum(sentence: str) -> bool:
    """校验 NMEA 语句校验和：计算 $ 与 * 之间字符的 XOR，与 *hh 比对"""
    payload, star, checksum = sentence.partition("*")
    if not star:
        return False
    checksum = checksum.strip()
    if len(checksum) < 2:
        return False
    # reduce + map 在 C 层完成异或累加
    calc = reduce(xor, map(ord, payload[1:]), 0)  # payload[1:] 跳过 $
    return f"{calc:02X}" == checksum[:2].upper()


class NMEAParser:
    def __init__(self, utc_date: Optional[str] = None):
        self.sat_cn0_map = defaultdict(lambda: defaultdict(list))
        self.sat_el_az_map = defaultdict(lambda: defaultdict(list))
        self.current_date: Optional[datetime] = None
        self.utc_date: Optional[str] = utc_date
        # GGA 跨天累计：以 utc_date 为基准日期时，跨午夜需把日期 +1 天
        self.gga_day_offset: int = 0
        self.gga_prev_sec: Optional[int] = None

    def parse_log_line(self, line: str):
        # 用正则提取整条 RMC / GGA / GSV 语句（含 $ 与校验和），赋值回 line
        # 用 search 而非 match：日志行前可能存在二进制碎片
        sentence_match = _SENTENCE_RE.search(line)
        if not sentence_match:
            return
        line = sentence_match.group(1)

        # 校验 NMEA 校验和，通过才继续解析 parts
        if not _validate_checksum(line):
            return

        parts = re.split(r",|\*", line)
        if not parts:
            return

        sentence_type = parts[0]

        # 时间/日期追踪：兼容各系统自己的 RMC/GGA（如 GNRMC、GBRMC、GAGGA）
        if sentence_type.endswith("RMC") and not self.utc_date:
            if len(parts) >= 10 and parts[1] and parts[9]:
                ts = self._parse_time(parts[1], parts[9])
                if ts:
                    self.current_date = ts
            return
        elif sentence_type.endswith("GGA") and self.utc_date:
            if len(parts) >= 2 and parts[1]:
                ts = self._parse_time(parts[1], self.utc_date)
                if ts:
                    # 跨天处理：时刻回退超过容差视为跨午夜，日期 +1 天
                    sec = ts.hour * 3600 + ts.minute * 60 + ts.second
                    if (
                        self.gga_prev_sec is not None
                        and sec < self.gga_prev_sec - CROSS_DAY_TOLERANCE_SEC
                    ):
                        self.gga_day_offset += 1
                    self.gga_prev_sec = sec
                    self.current_date = ts + timedelta(days=self.gga_day_offset)
            return

        if not sentence_type.endswith("GSV") or len(sentence_type) < 6:
            return
        talker = sentence_type[1:3]
        constellation = TALKER_TO_CONSTELLATION.get(talker)
        if not constellation:
            return
        if not self.current_date:
            return

        ts = self.current_date

        if len(parts) < 8:
            return

        # 提取 signal_id（按系统映射到真实信号名）
        if len(parts[4:]) % 4 == 2:
            signal_id = parts[-2]
        elif len(parts[4:]) % 4 == 1:
            signal_id = "0"
        else:
            return

        signal_map = CONSTELLATION_SIGNAL_MAP.get(
            constellation, CONSTELLATION_SIGNAL_MAP.get("G", {})
        )
        freq = signal_map.get(signal_id)
        if not freq:
            return

        sat_count = int(parts[3]) if len(parts) > 3 and parts[3].isdigit() else 0
        idx = 4
        for _ in range(sat_count):
            if idx + 3 >= len(parts):
                break
            prn = parts[idx]
            elevation = parts[idx + 1] if idx + 1 < len(parts) else ""
            azimuth = parts[idx + 2] if idx + 2 < len(parts) else ""
            cn0 = parts[idx + 3] if idx + 3 < len(parts) else ""
            idx += 4
            if not prn:
                continue
            sat_id = self._normalize_sat_id(constellation, prn)

            # 存储 CN0
            if cn0.isdigit():
                cn0_val = int(cn0)
                if cn0_val <= 99:
                    self.sat_cn0_map[ts][sat_id].append((freq, cn0_val))

            # 存储仰角和方位角
            if elevation and azimuth:
                try:
                    el_val = float(elevation)
                    az_val = float(azimuth)
                    if 0 <= el_val <= 90 and 0 <= az_val <= 360:
                        self.sat_el_az_map[ts][sat_id].append((el_val, az_val))
                except ValueError:
                    pass

    def _normalize_sat_id(self, constellation: str, prn: str) -> str:
        prn = prn.strip()
        if prn.isdigit():
            return f"{constellation}{int(prn):02d}"
        return f"{constellation}{prn}"

    def _parse_time(self, time_str: str, date_str: str) -> datetime | None:
        if len(time_str) >= 6 and len(date_str) == 6:
            try:
                h, m, s = int(time_str[0:2]), int(time_str[2:4]), int(time_str[4:6])
                d, mon, y = (
                    int(date_str[0:2]),
                    int(date_str[2:4]),
                    2000 + int(date_str[4:6]),
                )
                return datetime(y, mon, d, h, m, s)
            except ValueError:
                return None

    def load_log(self, file_path: Path):
        # 重置 GGA 跨天状态，避免同一个 parser 复用多份日志时串状态
        self.gga_day_offset = 0
        self.gga_prev_sec = None

        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                if "RMC," not in line and "GGA," not in line and "GSV," not in line:
                    continue

                self.parse_log_line(line)

    def calc_stats(self, start_time: datetime, end_time: datetime) -> tuple[dict, dict]:
        """计算全部日志或时间窗口内的 CN0 统计值与平均仰角/方位角"""
        # CN0 均值
        prn_freq_cn0 = defaultdict(lambda: defaultdict(list))
        for ts in self.sat_cn0_map:
            if start_time <= ts <= end_time:
                for prn, items in self.sat_cn0_map[ts].items():
                    for freq, cn0 in items:
                        prn_freq_cn0[prn][freq].append(cn0)

        result = {}
        for prn, freq_dict in prn_freq_cn0.items():
            stat_dict = {}
            for freq, vals in freq_dict.items():
                if vals:
                    stat_dict[freq] = {
                        "avg": sum(vals) / len(vals),
                        "max": max(vals),
                        "min": min(vals),
                    }
            result[prn] = stat_dict

        # 仰角/方位角均值
        prn_el_az = defaultdict(list)
        for ts in self.sat_el_az_map:
            if start_time <= ts <= end_time:
                for prn, items in self.sat_el_az_map[ts].items():
                    prn_el_az[prn].extend(items)

        el_az_result = {}
        for prn, items in prn_el_az.items():
            if items:
                avg_el = sum(e for e, a in items) / len(items)
                avg_az = sum(a for e, a in items) / len(items)
                el_az_result[prn] = (avg_el, avg_az)
            else:
                el_az_result[prn] = (0, 0)

        return result, el_az_result


def _probe_parse_time(time_str: str, date_str: Optional[str]) -> Optional[datetime]:
    """探测用时间解析：time_str=hhmmss(.sss)，date_str=ddMMyy

    date_str 为空时日期取占位值 2000-01-01（仅时刻有效）。
    """
    if len(time_str) < 6 or not time_str[:6].isdigit():
        return None

    h, m, s = int(time_str[0:2]), int(time_str[2:4]), int(time_str[4:6])
    y, mon, d = 2000, 1, 1
    if date_str and len(date_str) == 6:
        try:
            d, mon, y = (
                int(date_str[0:2]),
                int(date_str[2:4]),
                2000 + int(date_str[4:6]),
            )
        except ValueError:
            return None

    try:
        return datetime(y, mon, d, h, m, s)
    except ValueError:
        return None


def probe_log_time(log_path: Path, utc_date: Optional[str] = None) -> dict:
    """探测单个 log 的时间范围（快速预览：只扫 RMC/GGA，不解析 GSV）

    RMC / GGA 两套机制独立累计，优先返回 RMC 的结果；
    仅当整个日志没有有效 RMC 时间时，才退回使用 GGA。

    - utc_date：ddMMyy 格式，仅作为 GGA 的日期基准；
      无 RMC 且未提供时，日期取占位值 2000-01-01，此时仅时刻有效。
    - 无日期基准时按跨午夜回绕累计（比上一条早 12 小时以上视为次日）。

    返回 {"name", "first", "last", "has_date"}：
    - name：日志文件名；
    - first/last：最早/最晚时间戳，无有效数据时为 None；
    - has_date：时间是否来自 RMC（False 时 first/last 的日期为占位值）。
    """
    # RMC / GGA 两套独立累计：[first, last]
    rmc: list[Any] = [None, None]
    gga: list[Any] = [None, None]
    rmc_date: Optional[str] = None
    gga_offset = 0
    gga_prev_sec: Optional[int] = None

    with open(log_path, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            line = line.strip()
            if not line or ("RMC," not in line and "GGA," not in line):
                continue

            sentence_match = _PROBE_SENTENCE_RE.search(line)
            if not sentence_match:
                continue
            sentence = sentence_match.group(1)
            if not _validate_checksum(sentence):
                continue

            parts = sentence.split(",")
            is_rmc = parts[0].endswith("RMC")
            if is_rmc:
                if len(parts) < 10 or not parts[1] or not parts[9]:
                    continue
                rmc_date = parts[9]
                clock = parts[1]
                acc, date_str = rmc, rmc_date
            else:
                if len(parts) < 2 or not parts[1]:
                    continue
                clock = parts[1]
                acc, date_str = gga, utc_date

            ts = _probe_parse_time(clock, date_str)
            if ts is None:
                continue

            if not is_rmc:
                # GGA 无真实日期：按上一条时刻判断跨午夜
                sec = ts.hour * 3600 + ts.minute * 60 + ts.second
                if (
                    gga_prev_sec is not None
                    and sec < gga_prev_sec - CROSS_DAY_TOLERANCE_SEC
                ):
                    gga_offset += 1
                gga_prev_sec = sec
                ts += timedelta(days=gga_offset)

            acc[0] = ts if acc[0] is None else min(acc[0], ts)
            acc[1] = ts if acc[1] is None else max(acc[1], ts)

    # 两套机制优先返回 RMC；无有效 RMC 时才退回 GGA
    if rmc[0] is not None:
        first, last, has_date = rmc[0], rmc[1], True
    elif gga[0] is not None:
        first, last, has_date = gga[0], gga[1], False
    else:
        first, last, has_date = None, None, False

    return {
        "name": log_path.name,
        "first": first,
        "last": last,
        "has_date": has_date,
    }


def merge_probe_results(results: list[dict]) -> dict:
    """多 log 探测结果取交集，返回统一的时间范围信息"""
    valid = [r for r in results if r.get("first") and r.get("last")]
    if not valid:
        return {
            "first": None,
            "last": None,
            "has_date": False,
            "count": 0,
            "intersect": False,
            "date_mixed": False,
        }

    first = max(r["first"] for r in valid)
    last = min(r["last"] for r in valid)
    dates = {r["first"].date() for r in valid if r["has_date"]}

    return {
        "first": first,
        "last": last,
        "has_date": all(r["has_date"] for r in valid),
        "count": len(valid),
        "intersect": first <= last,
        "date_mixed": len(dates) > 1,
    }


def format_time_info(start_time: datetime, end_time: datetime) -> str:
    time_span = f"{start_time:%H:%M:%S} ~ {end_time:%H:%M:%S}"
    if start_time.date() == end_time.date():
        return f"📅 {end_time:%Y-%m-%d} | ⏱ {time_span}"
    return f"📅 {start_time:%Y-%m-%d} ~ {end_time:%Y-%m-%d} | ⏱ {time_span}"


def generate_report_section(
    report_title: str,
    cn0_data: dict,
    el_az_data: dict,
    time_info: str,
    locale: dict,
) -> str:
    """生成单个日志文件的图表分区"""

    def sat_sort_key(sat_id: str):
        num_part = sat_id[1:] if len(sat_id) > 1 else ""
        if num_part.isdigit():
            return int(num_part)
        return 9999

    def display_sat_label(sat_id: str) -> str:
        if len(sat_id) > 1 and sat_id[1:].isdigit():
            return sat_id[1:]
        return sat_id

    grouped_cn0 = defaultdict(dict)
    grouped_el_az = defaultdict(dict)
    for sat_id, vals in cn0_data.items():
        code = sat_id[0] if sat_id else "N"
        grouped_cn0[code][sat_id] = vals
    for sat_id, vals in el_az_data.items():
        code = sat_id[0] if sat_id else "N"
        grouped_el_az[code][sat_id] = vals

    def get_freq_order_for_system(system_code: str, system_cn0: dict) -> list[str]:
        available_freqs = set()
        for vals in system_cn0.values():
            available_freqs.update(vals.keys())

        signal_map = CONSTELLATION_SIGNAL_MAP.get(system_code, {})
        ordered_ids = CONSTELLATION_SIGNAL_ORDER.get(system_code, [])
        ordered_freqs = [
            signal_map[sid]
            for sid in ordered_ids
            if sid in signal_map and signal_map[sid] in available_freqs
        ]
        extra_freqs = sorted(f for f in available_freqs if f not in ordered_freqs)
        return ordered_freqs + extra_freqs

    max_meta_row_count = 0
    for code, system_cn0 in grouped_cn0.items():
        freq_order = get_freq_order_for_system(code, system_cn0)
        max_meta_row_count = max(max_meta_row_count, 3 + len(freq_order) * 2)

    def render_system_chart(
        system_code: str, system_cn0: dict, system_el_az: dict
    ) -> str:
        prns = sorted(system_cn0.keys(), key=sat_sort_key)
        if not prns:
            return ""
        plot_width_px = len(prns) * COLUMN_WIDTH_PX
        chart_width_px = META_LABEL_WIDTH_PX + plot_width_px

        freq_order = get_freq_order_for_system(system_code, system_cn0)
        if not freq_order:
            return ""

        freq_colors = {
            freq: SERIES_COLOR_POOL[idx % len(SERIES_COLOR_POOL)]
            for idx, freq in enumerate(freq_order)
        }
        freq_axis_html = "".join(
            f'<div class="freq-axis-row" style="color:{freq_colors[freq]}">{freq} AVE</div>'
            for freq in freq_order
        )

        prn_max_vals = [
            max((freq_stats["avg"] for freq_stats in vals.values()), default=0)
            for vals in system_cn0.values()
        ]
        max_cn0 = max(prn_max_vals, default=50)

        if USE_FIXED_Y_AXIS_0_45:
            scale_min = 0.0
            scale_max = 45.0
        else:
            # 柱高以子图所有柱中的最大值为基准：0 基线，最高柱恒为满高
            scale_min = 0.0
            scale_max = max_cn0 if max_cn0 > 0 else 50.0
        scale_span = scale_max - scale_min

        bar_rows = []
        meta_row_defs = [
            ("PRN", []),
            (locale["meta_elev"], []),
            (locale["meta_azim"], []),
        ]
        for freq in freq_order:
            meta_row_defs.append((f"{freq} {locale['max_label']}", []))
            meta_row_defs.append((f"{freq} {locale['min_label']}", []))

        for prn in prns:
            vals = system_cn0[prn]
            el, az = system_el_az.get(prn, (0, 0))
            max_val = max(
                (freq_stats["avg"] for freq_stats in vals.values()), default=0
            )

            if max_val <= 0:
                bar_pct = 0
            elif scale_span <= 0:
                bar_pct = 100
            else:
                bar_pct = (max_val - scale_min) / scale_span * 100
                if bar_pct > 100:
                    bar_pct = 100

            cn0_rows_html = ""
            for freq in freq_order:
                freq_stats = vals.get(freq)
                v = freq_stats["avg"] if freq_stats else 0
                if v > 0:
                    cn0_rows_html += (
                        f'<div class="cn0-val" style="color:{freq_colors[freq]}">'
                        f"{v:.0f}</div>"
                    )
                else:
                    cn0_rows_html += '<div class="cn0-val cn0-empty">-</div>'

            tiny_class = " tiny-bar" if 0 < bar_pct < TINY_BAR_MARK_PCT else ""

            bar_rows.append(f"""
            <div class="bar-column">
                <div class="bar-body{tiny_class}" style="height:{bar_pct:.1f}%">
                    <div class="cn0-stack">{cn0_rows_html}</div>
                </div>
            </div>""")

            meta_row_defs[0][1].append(
                f'<div class="meta-cell">{display_sat_label(prn)}</div>'
            )
            meta_row_defs[1][1].append(
                f'<div class="meta-cell meta-cell-angle">{f"{el:.0f}" if el > 0 else "—"}</div>'
            )
            meta_row_defs[2][1].append(
                f'<div class="meta-cell meta-cell-angle">{f"{az:.0f}" if az > 0 else "—"}</div>'
            )
            row_idx = 3
            for freq in freq_order:
                freq_stats = vals.get(freq)
                max_text = (
                    f'{freq_stats["max"]:.0f}'
                    if freq_stats and freq_stats["max"] > 0
                    else "—"
                )
                min_text = (
                    f'{freq_stats["min"]:.0f}'
                    if freq_stats and freq_stats["min"] > 0
                    else "—"
                )
                meta_row_defs[row_idx][1].append(
                    f'<div class="meta-cell" style="color:{freq_colors[freq]}">{max_text}</div>'
                )
                meta_row_defs[row_idx + 1][1].append(
                    f'<div class="meta-cell" style="color:{freq_colors[freq]}">{min_text}</div>'
                )
                row_idx += 2

        y_ticks = []
        for i in range(5):
            pct = (i + 1) * 20
            tick_val = scale_max * pct / 100
            y_ticks.append(
                f'<div class="y-tick" style="bottom:{pct}%">'
                f'<span class="y-tick-label">{tick_val:.0f}</span>'
                f'<span class="y-line"></span></div>'
            )

        y_axis_html = "".join(y_ticks)
        bar_chart_html = "".join(bar_rows)
        meta_rows_html = "".join(f"""<div class="meta-row">
                <div class="meta-label">{label}</div>
                <div class="meta-cells" style="width:{plot_width_px}px">{"".join(cells)}</div>
            </div>""" for label, cells in meta_row_defs)
        filler_rows_html = "".join(f"""<div class="meta-row meta-row-empty">
                <div class="meta-label"></div>
                <div class="meta-cells" style="width:{plot_width_px}px"></div>
            </div>""" for _ in range(max_meta_row_count - len(meta_row_defs)))
        title = SYSTEM_NAMES.get(system_code, f"System-{system_code}")
        return f"""
        <div class="chart-card">
            <div class="system-title">{title} | {len(prns)} {locale['system_sat_suffix']}</div>
            <div class="chart-wrapper" style="width:{chart_width_px}px;">
                <div class="chart-area" style="margin-left:{META_LABEL_WIDTH_PX}px; width:{plot_width_px}px;">
                    <span class="y-axis-label">C/N0(db-hz)</span>
                    {y_axis_html}
                    <div class="freq-axis">{freq_axis_html}</div>
                    {bar_chart_html}
                </div>
                <div class="meta-grid">{meta_rows_html}{filler_rows_html}</div>
            </div>
        </div>"""

    chart_blocks = []
    for code in SYSTEM_ORDER:
        if code in grouped_cn0:
            block = render_system_chart(
                code, grouped_cn0[code], grouped_el_az.get(code, {})
            )
            if block:
                chart_blocks.append(block)
    for code in sorted(grouped_cn0.keys()):
        if code not in SYSTEM_ORDER:
            block = render_system_chart(
                code, grouped_cn0[code], grouped_el_az.get(code, {})
            )
            if block:
                chart_blocks.append(block)

    charts_html = (
        "".join(chart_blocks)
        if chart_blocks
        else f'<div class="no-data">{locale["no_sat_data"]}</div>'
    )

    return f"""
<section class="log-section">
    <div class="log-title">{report_title} ({time_info} | {len(cn0_data)} {locale["report_sat_suffix"]})</div>
    <div class="charts-fit">
        <div class="charts-row">
            {charts_html}
        </div>
    </div>
</section>"""


def _render_lang_body(reports: list[dict], locale_key: str) -> str:
    """生成指定语言的正文（页面标题 + 各日志分区）"""
    locale = I18N[locale_key]
    sections_html = (
        "".join(
            generate_report_section(
                report["title"],
                report["cn0_data"],
                report["el_az_data"],
                report["time_info"],
                locale,
            )
            for report in reports
        )
        if reports
        else f'<div class="no-data">{locale["no_log_data"]}</div>'
    )
    return f'<div class="page-title">{locale["page_title"]}</div>\n{sections_html}'


def generate_html(reports: list[dict], locale_key: str = "cn") -> str:
    """生成中英文双语单文件 HTML（右上角按钮切换，默认中文）"""
    locale = I18N[locale_key]
    alt_key = "en" if locale_key == "cn" else "cn"
    alt_locale = I18N[alt_key]
    body_html = (
        f'<div id="lang-{locale_key}" class="lang-block"'
        f' data-lang="{locale["html_lang"]}" data-title="{locale["html_title"]}">'
        f"{_render_lang_body(reports, locale_key)}</div>\n"
        f'<div id="lang-{alt_key}" class="lang-block" hidden'
        f' data-lang="{alt_locale["html_lang"]}"'
        f' data-title="{alt_locale["html_title"]}">'
        f"{_render_lang_body(reports, alt_key)}</div>"
    )
    toggle_label = "EN" if locale_key == "cn" else "CN"
    toggle_html = (
        '<div class="lang-switch">'
        f'<button id="lang-toggle" type="button">{toggle_label}</button></div>'
    )

    return f"""<!DOCTYPE html>
<html lang="{locale["html_lang"]}">
<head>
<meta charset="UTF-8">
<title>{locale["html_title"]}</title>
<style>
/* ===== 页面整体 ===== */
body {{
    font-family: Arial, sans-serif;     /* 字体 */
    margin: 8px;                        /* 页面外边距 */
    color: #333;                        /* 文字颜色 */
}}
.page-title {{
    text-align: center;
    font-size: 1.05em;
    font-weight: bold;
    margin: 0 0 4px 0;
}}
.page-subtitle {{
    text-align: center;
    font-size: 0.75em;
    color: #666;
    margin-bottom: 8px;
}}
.log-section {{
    margin-bottom: 14px;
}}
.log-title {{
    text-align: left;
    font-size: 0.76em;
    font-weight: bold;
    color: #444;
    margin: 0 0 2px 2px;
}}
.time-info {{
    text-align: center;                 /* 时间信息居中 */
    font-size: 0.7em;                   /* 字号 */
    color: #666;                        /* 颜色 */
    margin-bottom: 4px;                 /* 与下图表的间距 */
}}

/* ===== 图例（右上角 L5/L2/L1C） ===== */
.charts-row {{
    display: flex;
    flex-wrap: nowrap;                  /* 强制一行展示 */
    align-items: flex-start;
    gap: 0;
    width: max-content;                 /* 保留内容真实宽度，供自动缩放计算 */
    padding-bottom: 0;                  /* 去掉图底部到横拉栏的额外留白 */
    transform-origin: left top;
}}

.charts-fit {{
    width: 100%;
    overflow-x: auto;                   /* 过密时允许横向滚动，优先保证可读性 */
    overflow-y: hidden;
    scrollbar-width: thin;
    scrollbar-color: transparent transparent; /* Firefox: 默认隐藏滚动条 */
}}

.charts-fit:hover {{
    scrollbar-color: #b8b8b8 #f3f3f3;   /* Firefox: 悬停时显示滚动条 */
}}

.charts-fit::-webkit-scrollbar {{
    height: 8px;
}}

.charts-fit::-webkit-scrollbar-track {{
    background: transparent;
}}

.charts-fit::-webkit-scrollbar-thumb {{
    background: transparent;            /* Chrome/Edge: 默认隐藏滚动条 */
    border-radius: 999px;
}}

.charts-fit:hover::-webkit-scrollbar-track {{
    background: #f3f3f3;
}}

.charts-fit:hover::-webkit-scrollbar-thumb {{
    background: #b8b8b8;                /* Chrome/Edge: 悬停时显示滚动条 */
}}
.chart-card {{
    display: inline-block;
}}
.system-title {{
    text-align: center;
    font-size: 0.72em;
    color: #555;
    margin-bottom: 2px;
}}
.chart-wrapper {{
    border: none;                       /* 去掉子图边框 */
    padding: 6px 8px 6px 22px;         /* 左侧留出Y轴刻度数字空间；底部收紧贴近横拉栏 */
    position: relative;                 /* 为内部绝对定位提供锚点 */
    display: inline-block;
    box-sizing: content-box;
}}

/* ===== 柱状图绘图区 ===== */
.chart-area {{
    display: inline-flex;
    align-items: flex-end;              /* 柱子底部对齐 */
    justify-content: flex-start;
    gap: 0;                             /* 柱与柱之间的间距 */
    height: {CHART_HEIGHT_PX}px;        /* 绘图区高度（柱子最高值对应此高度） */
    border-bottom: 1px solid #ccc;      /* X轴底线 */
    padding-bottom: 0;
    position: relative;                 /* 为Y轴刻度提供绝对定位锚点 */
}}

.freq-axis {{
    position: absolute;
    left: -92px;                        /* 放在首柱左侧（刻度数字之外） */
    bottom: {FREQ_STACK_BOTTOM_PX}px;
    width: 62px;
    display: flex;
    flex-direction: column;
    align-items: flex-end;
    pointer-events: none;
}}

.freq-axis-row {{
    height: {FREQ_ROW_HEIGHT_PX}px;
    line-height: {FREQ_ROW_HEIGHT_PX}px;
    font-size: 0.58em;
    font-weight: bold;
    white-space: nowrap;
}}

/* ===== Y轴刻度线 ===== */
.y-tick {{
    position: absolute;                 /* 相对于chart-area定位 */
    left: 0;                        /* 负值=向左延伸到padding区（配平chart-wrapper的padding-left） */
    right: 0;                           /* 延伸到右侧 */
    height: 0;                          /* 不占高度 */
    pointer-events: none;               /* 不拦截鼠标事件 */
}}
/* Y轴虚线（水平参考线） */
.y-line {{
    position: absolute;
    left: 0;                            /* 从柱体左边缘开始 */
    right: 0;                           /* 延伸到右边缘 */
    border-top: 1px dashed #e0e0e0;    /* 虚线样式 */
}}
/* Y轴刻度数值（贴在绘图区左缘外侧） */
.y-tick-label {{
    position: absolute;
    right: 100%;                        /* 移到绘图区左外侧 */
    margin-right: 3px;
    bottom: -0.3em;                     /* 使数字中心与虚线对齐 */
    font-size: 0.5em;
    color: #888;
    white-space: nowrap;
    font-variant-numeric: tabular-nums;
}}

/* ===== X轴标签 ===== */
.meta-grid {{
    margin-top: 2px;                    /* 紧贴X轴下方 */
}}

.meta-row {{
    position: relative;
    min-height: 13px;
    padding-left: {META_LABEL_WIDTH_PX}px;
}}

.meta-row-empty {{
    visibility: hidden;                 /* 仅占高度，用于补齐各子图总高度 */
}}

.meta-label {{
    position: absolute;
    left: 0;
    top: 0;
    width: {META_LABEL_WIDTH_PX - 6}px;
    text-align: right;
    font-size: 0.52em;
    line-height: 1.2;
    white-space: nowrap;
}}

.meta-cells {{
    display: flex;
    gap: 0;
    overflow: hidden;
}}

.meta-cell {{
    width: {COLUMN_WIDTH_PX}px;         /* 与柱宽一致 */
    max-width: {COLUMN_WIDTH_PX}px;
    text-align: center;
    font-size: 0.52em;
    color: #666;
    line-height: 1.2;
    box-sizing: border-box;
    overflow: hidden;
    white-space: nowrap;
    font-variant-numeric: tabular-nums;
}}

.meta-cell-angle {{
    font-size: 0.48em;                  /* 三位数角度更紧凑，避免压到相邻列 */
}}

/* ===== Y轴标题（竖排文字） ===== */
.y-axis-label {{
    position: absolute;
    left: -24px;                        /* 放在Y轴左侧（刻度数字之外） */
    top: 50%;                           /* 垂直居中 */
    transform: translate(-50%, -50%) rotate(-90deg);
    font-size: 0.65em;                  /* Y轴标题字号 */
    color: #666;                        /* Y轴标题颜色 */
    white-space: nowrap;                /* 不换行 */
}}

/* ===== 单根柱子 ===== */
.bar-column {{
    display: flex;
    flex-direction: column;             /* 内容竖排：柱体→PRN→仰角→方位角 */
    align-items: center;                /* 水平居中 */
	width: {COLUMN_WIDTH_PX}px;         /* 柱宽与下方单元格严格一致 */
    max-width: {COLUMN_WIDTH_PX}px;
    align-self: stretch;                /* 在chart-area中拉满高度，确保柱体百分比高度生效 */
    height: 100%;                       /* 填满绘图区高度 */
    justify-content: flex-end;          /* 内容底部对齐 */
}}

/* ===== 柱体（灰色背景条） ===== */
.bar-body {{
    width: 100%;                        /* 充满窄列，减少额外留白 */
    box-sizing: border-box;             /* 把边框算进宽度，和下方表格列严格对齐 */
    background: #e8e8e8;                /* 柱体背景色 */
    border: 1px solid #bbb;             /* 柱体边框 */
    border-bottom: none;                /* 底部无边框（与背景融合） */
    position: relative;                 /* tiny-bar 标记定位锚点 */
    min-height: 0;                      /* 不再强行抬高，保证比例真实 */
}}
.tiny-bar::after {{
    content: "";
    position: absolute;
    left: 0;
    right: 0;
    top: -1px;
    height: 2px;
    background: #888;                   /* 非零小值可见提示，不改变柱高比例 */
    opacity: 0.45;
}}

/* ===== CN0数字 ===== */
.cn0-stack {{
    position: absolute;
    left: 0;
    right: 0;
    bottom: {FREQ_STACK_BOTTOM_PX}px;   /* 数字沉到柱底，并与频点标签对齐 */
    display: flex;
    flex-direction: column;
    align-items: center;
}}
.cn0-val {{
    height: {FREQ_ROW_HEIGHT_PX}px;
    line-height: {FREQ_ROW_HEIGHT_PX}px;
    font-size: 0.62em;                  /* CN0数值字号 */
    font-weight: bold;                  /* 加粗 */
    text-align: center;
}}
.cn0-empty {{
    color: #9aa0a6;                     /* 空值以 - 显示 */
}}

/* ===== PRN标签 ===== */
.no-data {{
    text-align: center;
    color: #888;
    font-size: 0.8em;
    margin: 8px 0;
}}

/* ===== 右上角语言切换按钮 ===== */
.lang-switch {{
    position: fixed;
    top: 10px;
    right: 20px;
    z-index: 100;
}}
#lang-toggle {{
    width: 40px;
    height: 32px;
    padding: 0;
    font-size: 0.85em;
    line-height: 32px;
    text-align: center;
    color: #ffffff;
    background: #0f3460;
    border: none;
    border-radius: 4px;
    cursor: pointer;
    transition: background 0.2s;
}}
#lang-toggle:hover {{
    background: #e94560;
}}
.lang-block[hidden] {{
    display: none;
}}
</style>
</head>
<body>
{toggle_html}
{body_html}

<script>
(function() {{
  var MIN_READABLE_SCALE = 0.72;  // 低于该比例时不再强行缩小，改用横向滚动
  var SCROLLBAR_SAFE_PX = 14;     // 预留横向滚动条高度，避免底部内容被遮挡
  function fitRows() {{
    var fits = document.querySelectorAll('.charts-fit');
    for (var i = 0; i < fits.length; i++) {{
      var fit = fits[i];
      var row = fit.querySelector('.charts-row');
      if (!row) continue;

      row.style.transform = 'scale(1)';
      var naturalWidth = row.scrollWidth;
      var naturalHeight = row.scrollHeight;
      var availableWidth = fit.clientWidth;
      if (!naturalWidth || !availableWidth) continue;

      var scale = availableWidth / naturalWidth;
      if (scale > 1) scale = 1;
      if (scale <= 0) scale = 1;
      var hasHScroll = naturalWidth > availableWidth + 1;
      var reserve = hasHScroll ? SCROLLBAR_SAFE_PX : 0;

      if (scale < MIN_READABLE_SCALE) {{
        // 内容过密：保持原始大小，使用横向滚动，避免文本过小看不清
        row.style.transform = 'scale(1)';
        fit.style.height = (naturalHeight + reserve) + 'px';
      }} else {{
        row.style.transform = 'scale(' + scale + ')';
        fit.style.height = (naturalHeight * scale + reserve) + 'px';
      }}
    }}
  }}
  window.addEventListener('load', fitRows);
  window.addEventListener('resize', fitRows);
}})();

(function() {{
  var STORAGE_KEY = 'gnss-lang';      // 与项目其它报告页共用语言记忆
  var DEFAULT_LANG = '{locale_key}';  // 默认语言
  var blocks = document.querySelectorAll('.lang-block');
  var toggle = document.getElementById('lang-toggle');
  if (!blocks.length) return;

  function currentLang() {{
    try {{
      var saved = localStorage.getItem(STORAGE_KEY);
      if (saved === 'cn' || saved === 'en') return saved;
    }} catch (e) {{}}
    return DEFAULT_LANG;
  }}

  function applyLang(lang) {{
    for (var i = 0; i < blocks.length; i++) {{
      var block = blocks[i];
      var isActive = block.id === 'lang-' + lang;
      block.hidden = !isActive;
      if (isActive) {{
        var pageLang = block.getAttribute('data-lang');
        var pageTitle = block.getAttribute('data-title');
        if (pageLang) document.documentElement.lang = pageLang;
        if (pageTitle) document.title = pageTitle;
      }}
    }}
    if (toggle) toggle.textContent = (lang === 'cn') ? 'EN' : 'CN';
    // 切换语言后内容宽度变化，重新计算缩放
    window.dispatchEvent(new Event('resize'));
  }}

  if (toggle) {{
    var onToggleClick = function() {{
      var next = (currentLang() === 'cn') ? 'en' : 'cn';
      applyLang(next);
      localStorage.setItem(STORAGE_KEY, next);
    }};
    toggle.addEventListener('click', onToggleClick);
  }}

  applyLang(currentLang());
}})();
</script>

</body>
</html>"""


def build_empty_report(log_path: Path, time_info: str = "") -> dict:
    """构造空报告：无有效卫星数据时返回，保证调用方始终拿到 dict 而非 None"""
    return {
        "title": log_path.name,
        "cn0_data": {},
        "el_az_data": {},
        "time_info": time_info,
    }


def build_report_from_log(
    log_path: Path,
    dt_start: Optional[datetime] = None,
    dt_end: Optional[datetime] = None,
    time_window: int = 0,
    utc_date: Optional[str] = None,
) -> dict:
    parser = NMEAParser(utc_date=utc_date)
    parser.load_log(log_path)
    if not parser.sat_cn0_map:
        return build_empty_report(log_path)

    timestamps = sorted(parser.sat_cn0_map.keys())
    if not timestamps:
        return build_empty_report(log_path)

    if time_window > 0:
        end_time = timestamps[-1]
        start_time = end_time - timedelta(minutes=time_window)
    else:
        s_time = timestamps[0]
        e_time = timestamps[-1]
        dt_s_time = dt_start if dt_start else timestamps[0]
        dt_e_time = dt_end if dt_end else timestamps[-1]

        start_time = max(s_time, dt_s_time)
        end_time = min(e_time, dt_e_time)

    if start_time > end_time:
        return build_empty_report(log_path)

    cn0_data, el_az_data = parser.calc_stats(start_time, end_time)

    return {
        "title": log_path.name,
        "cn0_data": cn0_data,
        "el_az_data": el_az_data,
        "time_info": format_time_info(start_time, end_time),
    }


def find_log_files(base_dir: Path) -> list[Path]:
    return sorted(path for path in base_dir.glob("*.log") if path.is_file())


def main():
    base_dir = Path(__file__).resolve().parent
    log_files = find_log_files(base_dir)
    reports = []
    cn_locale = I18N["cn"]
    en_locale = I18N["en"]

    for log_path in log_files:
        report = build_report_from_log(log_path)
        if report:
            reports.append(report)
            print(
                f"{en_locale['parsed']} {log_path.name}: {len(report['cn0_data'])} {en_locale['parsed_suffix']}"
            )
        else:
            print(f"{en_locale['skipped']} {log_path.name}: {en_locale['skip_reason']}")

    if not reports:
        print(en_locale["no_logs_notice"])
        print(cn_locale["no_logs_notice"])

    html = generate_html(reports, "cn")
    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"{cn_locale['html_generated']}: {OUTPUT_HTML}")


if __name__ == "__main__":
    main()
