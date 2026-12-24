# -*- coding: utf-8 -*-
"""
Excel款式统计工具 —— 三合一
功能一：款式统计（纯颜色分类）
功能二：统计未发款式销量
功能三：统计未申请退款款式销量

整合自三个独立脚本，逻辑保持一致，仅做速度与依赖优化。
依赖仅 openpyxl，无 pandas / numpy。
"""

import re
import unicodedata
import threading
import traceback
from collections import OrderedDict, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

# ============================================================
# 预编译正则 / 常量（提升到模块级，避免重复编译）
# ============================================================
_DIMENSION_RE = re.compile(
    r"(\d+(?:\.\d+)?\s*[*xX×]\s*\d+(?:\.\d+)?(?:.*)?)$"
)
_DELIMITER_RE = re.compile(r"[-－–—]+")
# 款式统计脚本：去除尺寸 70*70 等
_DIMENSION_CLEAN_RE = re.compile(
    r'\d+(?:\.\d+)?(?:\s*\\?\s*[*xX×＊]\s*\d+(?:\.\d+)?)+(?:\s*(?:cm|mm|厘米|毫米))?',
    re.IGNORECASE,
)
_SIZE_PATTERNS = [
    r'[一二三四五六七八九十单双多]\s*人(?:位|款)?', r'[1-9]\s*人(?:位|款)?',
    r'抱枕套$', r'脚踏', r'踏板', r'靠背', r'扶手', r'大号', r'中号', r'小号',
    r'特大', r'加大', r'迷你', r'标准', r'中长款', r'长款', r'短款',
    # 常见规格/工艺描述词（须清理，避免残留进颜色名）
    r'开叉', r'开衩', r'带坐垫', r'含坐垫', r'带靠垫', r'含靠垫', r'可拆洗',
    r'贵妃', r'妃位', r'妃座', r'单人位', r'双人位', r'三人位', r'四人位', r'多人位',
    r'定做', r'定制', r'订做', r'枕套', r'枕芯', r'吊牌',
]
_SIZE_PATTERN_RES = [re.compile(p) for p in _SIZE_PATTERNS]

# 未退款脚本专用正则
_SPECIAL_SPEC_RE_REFUND = re.compile(r"(靠背套|加大)")
# 未发脚本专用正则
_SPECIAL_SPEC_RE_SHIP = re.compile(r"(定做|靠背套|加大)")

# 颜色词表（未退款脚本用）
_COLOR_NAMES = {
    "深咖色", "浅咖色", "奶白色", "米白色", "浅灰色", "深灰色", "卡其色",
    "奶咖色", "桃粉色", "湖蓝色", "深绿色", "奶白", "米白", "米色", "灰色",
    "黑色", "白色", "绿色", "咖色", "深灰", "浅灰", "浅咖", "深咖", "暖咖",
    "深棕", "浅棕", "深棕咖", "金棕咖", "浅驼", "卡其", "米黄", "奶茶色",
    "橙色", "红色", "蓝色", "黄色", "白咖", "黑白", "咖白", "咖红", "灰白",
    "浅绿", "抹茶绿", "抹茶", "清新绿", "复古绿", "墨绿", "烟波绿", "湖蓝",
    "天空蓝", "雾蓝", "雾棕", "墨灰", "高级灰", "高级黑", "夜幕黑", "酒红",
    "焦糖色", "焦糖", "奶油白", "奶油咖", "香槟咖", "松露咖", "樱粉", "樱花粉",
    "浅驼色", "棕色", "深绿色", "浅绿色", "深蓝", "浅蓝", "紫色", "粉色",
}
_ORDERED_COLORS = sorted(_COLOR_NAMES, key=lambda c: (-len(c), c))

# 状态筛选（两个销量脚本共用）
_ALLOWED_STATUSES = {"发货中", "已发货", "异常", "已付款待审核"}
# 未退款脚本排除关键词
_EXCLUDED_KEYWORDS = ("定做", "枕套", "吊牌", "定制", "枕芯")

# 样式常量
_BODY_FONT = Font(name="Microsoft YaHei", size=10, color="000000")
_HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="000000")
_TOTAL_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FF0000")
_BLUE_TOTAL_FONT = Font(bold=True, color="FF0000")
_BLUE_BIG_FONT = Font(bold=True, color="FF0000", size=12)


# ============================================================
# 通用工具函数
# ============================================================
def normalize_header(value):
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    ignored = {"\ufeff", "\u200b", "\u200c", "\u200d", "\u2060"}
    return "".join(char for char in text if not char.isspace() and char not in ignored)


def display_number(value):
    value = float(value)
    return int(value) if value.is_integer() else value


def to_number(value, row_number):
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return float(value)
    text_value = str(value).strip().replace(",", "") if value is not None else ""
    if not text_value:
        raise ValueError(f"源表第 {row_number} 行数量为空或无效。")
    try:
        return float(text_value)
    except ValueError:
        raise ValueError(f"源表第 {row_number} 行数量不是数字：{value!r}")


def is_zero_value(value):
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return value == 0
    text_value = str(value).strip().replace(",", "")
    if not text_value:
        return False
    try:
        return float(text_value) == 0
    except (ValueError, OverflowError):
        return False


def make_sheet_name(name, used_names):
    invalid_chars = set('[]:*?/\\')
    safe = "".join("_" if char in invalid_chars else char for char in str(name))
    safe = safe.strip().strip("'") or "未命名款式"
    safe = safe[:31]
    base = safe
    index = 2
    while safe in used_names:
        suffix = f"_{index}"
        safe = base[:31 - len(suffix)] + suffix
        index += 1
    used_names.add(safe)
    return safe


# ============================================================
# 读表头（统一）
# ============================================================
def read_first_row(source_ws):
    first_row = next(source_ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if first_row is None:
        raise ValueError("源工作表为空，未找到表头。")
    return first_row


def find_index(headers, aliases):
    """aliases: 可迭代的字符串，匹配 header == alias 或 startswith(alias)"""
    for i, header in enumerate(headers):
        for alias in aliases:
            if header == alias or header.startswith(alias):
                return i
    return None


def parse_style_filter(raw):
    """解析「指定款式」输入：支持逗号/分号/顿号分隔多个，返回关键词列表（空列表=不过滤）"""
    if not raw:
        return []
    keywords = [k.strip() for k in re.split(r'[,，;；、]', str(raw)) if k.strip()]
    return keywords


def match_style(style, keywords):
    """包含匹配：style 包含任一关键词即命中；keywords 为空则全部命中"""
    if not keywords:
        return True
    style_str = str(style)
    return any(kw in style_str for kw in keywords)


def autofit_columns(ws):
    """按单元格内容自适应列宽（中文按 2 宽度计）"""
    for column_cells in ws.columns:
        column_letter = column_cells[0].column_letter
        max_display_width = 0
        for cell in column_cells:
            if cell.value is None:
                continue
            text_value = str(cell.value)
            display_width = 0
            for char in text_value:
                if char == "\t":
                    display_width += 4
                elif unicodedata.east_asian_width(char) in ("F", "W"):
                    display_width += 2
                else:
                    display_width += 1
            max_display_width = max(max_display_width, display_width)
        fitted_width = max(8, min(max_display_width + 2, 60))
        ws.column_dimensions[column_letter].width = fitted_width


# ============================================================
# 功能一：款式统计（纯颜色分类）
# ============================================================
def _extract_style_name_from_spec(spec_text):
    if spec_text is None or not isinstance(spec_text, str):
        return "未知款式"
    parts = spec_text.split('-')
    if len(parts) >= 3:
        return '-'.join(parts[1:-1])
    elif len(parts) == 2:
        return parts[0].strip()
    return spec_text.strip()


def _extract_pure_color(spec_text):
    if not isinstance(spec_text, str) or not spec_text.strip():
        return "未知颜色"
    color_size_part = spec_text.split('-')[-1].strip()

    # 主规则：颜色 = 最后一段中「第一个数字（尺寸）出现之前」的部分。
    # 因为颜色名是纯中文，尺寸/规格说明总是从数字开始（如 70*70、120*160cm 开叉贵妃）。
    digit_match = re.search(r'\d', color_size_part)
    if digit_match:
        color = color_size_part[:digit_match.start()].strip()
        # 去掉颜色名后可能残留的空格/分隔符
        color = re.sub(r'\s+', '', color).strip(' -－–—·,，.。')
        if color:
            return color

    # 回退规则（无数字，如纯颜色或颜色+纯文字规格）：去括号、去规格词、去分隔符
    cleaned = re.sub(r'[（(][^）)]*[）)]', '', color_size_part)
    cleaned = _DIMENSION_CLEAN_RE.sub('', cleaned)
    for pr in _SIZE_PATTERN_RES:
        cleaned = pr.sub('', cleaned)
    cleaned = re.sub(r'[()（）\[\]【】]', '', cleaned)
    cleaned = re.sub(r'[/／].*$', '', cleaned)
    cleaned = re.sub(r'\s+', '', cleaned).strip(' -－–—·,，.。')
    # 无颜色名（纯尺寸/纯规格）时，统一归为「无颜色」，避免每个尺寸被拆成独立颜色
    return cleaned if cleaned else "无颜色"


def _is_number(value):
    try:
        float(value)
        return True
    except (ValueError, TypeError):
        return False


def transform_to_target_format(input_file, output_file, style_filter=None):
    """功能一：款式统计。style_filter: 指定款式关键词列表（包含匹配），空则全量"""
    input_file = Path(input_file)
    keywords = parse_style_filter(style_filter)
    if not input_file.exists():
        raise FileNotFoundError(f"输入文件不存在：{input_file}")

    df_rows = []
    headers = None
    wb = load_workbook(input_file, data_only=True, read_only=True)
    try:
        ws = wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        try:
            headers = [c for c in next(it)]
        except StopIteration:
            raise ValueError("输入的Excel文件为空或无法解析")
        for row in it:
            if row and any(v is not None for v in row):
                df_rows.append(row)
    finally:
        wb.close()

    if not df_rows:
        raise ValueError("输入的Excel文件为空或无法解析")

    # 列名检测（表头）
    def _find_cols(columns_list):
        spec = next((c for c in columns_list if any(k in str(c) for k in ['颜色规格', '颜色及规格'])), None)
        qty = next((c for c in columns_list if '数量' in str(c)), None)
        return spec, qty

    color_spec_col, quantity_col = _find_cols(headers)
    col_indexes = {c: i for i, c in enumerate(headers)}
    if not color_spec_col or not quantity_col:
        # 回退：从第一行数据里找
        first_row_values = list(df_rows[0])
        spec_in_row, qty_in_row = _find_cols(first_row_values)
        if spec_in_row:
            color_spec_col = headers[first_row_values.index(spec_in_row)]
        if qty_in_row:
            quantity_col = headers[first_row_values.index(qty_in_row)]
        if spec_in_row or qty_in_row:
            df_rows = df_rows[1:]  # 第一行其实是表头，跳过
            col_indexes = {c: i for i, c in enumerate(headers)}
    if not color_spec_col or not quantity_col:
        raise ValueError("未找到必要的'颜色规格'或'数量'列。")

    spec_i = col_indexes[color_spec_col]
    qty_i = col_indexes[quantity_col]

    # 聚合：style -> {color -> {原始规格 -> 数量}}
    # 保持颜色出现顺序 + 款式出现顺序
    style_order = []
    style_colors = {}   # style -> list[color]
    agg = {}            # style -> color -> dict[spec -> qty]

    for row in df_rows:
        spec_text = row[spec_i] if spec_i < len(row) else None
        qty_val = row[qty_i] if qty_i < len(row) else None
        try:
            qty = float(qty_val)
        except (ValueError, TypeError):
            qty = 0.0
        if qty <= 0:
            continue
        style = _extract_style_name_from_spec(spec_text)
        color = _extract_pure_color(spec_text)
        if style == "未知款式":
            continue
        if not match_style(style, keywords):
            continue
        if style not in agg:
            agg[style] = {}
            style_order.append(style)
            style_colors[style] = []
        if color not in agg[style]:
            agg[style][color] = {}
            style_colors[style].append(color)
        raw_spec = spec_text if isinstance(spec_text, str) else str(spec_text)
        agg[style][color][raw_spec] = agg[style][color].get(raw_spec, 0.0) + qty

    out_wb = Workbook()
    default_sheet = out_wb.active
    sheets_created = False

    for style in style_order:
        if not style:
            continue
        ws_name = re.sub(r'[\\/*?:\[\]]', '_', str(style))[:31]
        ws = out_wb.create_sheet(title=ws_name)
        sheets_created = True

        colors = style_colors[style]
        colors_data = {}
        colors_totals = {}
        max_rows = 0
        for color in colors:
            if not color or color == "未知颜色":
                continue
            spec_qty = agg[style][color]
            # 按数量降序，稳定排序
            c_list = sorted(
                spec_qty.items(),
                key=lambda kv: (-kv[1], kv[0]),
            )
            c_list = [[k, int(v)] for k, v in c_list]
            colors_data[color] = c_list
            colors_totals[color] = sum(item[1] for item in c_list)
            max_rows = max(max_rows, len(c_list))

        curr_row = 1
        for i, color in enumerate(colors_data.keys()):
            ws.cell(row=curr_row, column=i * 2 + 1, value='颜色规格').font = Font(bold=True)
            ws.cell(row=curr_row, column=i * 2 + 2, value='数量').font = Font(bold=True, color='000000')
        curr_row += 1

        for r_idx in range(max_rows):
            for c_idx, (color, data_list) in enumerate(colors_data.items()):
                if r_idx < len(data_list):
                    ws.cell(row=curr_row, column=c_idx * 2 + 1, value=data_list[r_idx][0])
                    q_cell = ws.cell(row=curr_row, column=c_idx * 2 + 2, value=data_list[r_idx][1])
                    q_cell.font = Font(color='000000')
            curr_row += 1

        if colors_data:
            for i, (color, total) in enumerate(colors_totals.items()):
                ws.cell(row=curr_row, column=i * 2 + 1, value='合计').font = _BLUE_TOTAL_FONT
                ws.cell(row=curr_row, column=i * 2 + 2, value=total).font = _BLUE_TOTAL_FONT
            curr_row += 1
            ws.cell(row=curr_row, column=1, value='总计').font = _BLUE_BIG_FONT
            ws.cell(row=curr_row, column=2, value=sum(colors_totals.values())).font = _BLUE_BIG_FONT

    if sheets_created:
        out_wb.remove(default_sheet)
        for ws in out_wb.worksheets:
            autofit_columns(ws)
    else:
        default_sheet.title = "无有效数据"
        default_sheet.cell(row=1, column=1, value="未找到符合条件的款式数据，请检查源文件。").font = Font(color='FF0000')

    out_wb.save(output_file)
    return str(Path(output_file).resolve())


# ============================================================
# 功能二：统计未发款式销量
# ============================================================
def _parse_spec_ship(raw_value):
    """未发款式：尺寸 + 特殊规格（定做/靠背套/加大）"""
    if raw_value is None:
        return None
    raw_text = str(raw_value).strip()
    if not raw_text or raw_text == ".":
        return None
    parse_text = re.sub(
        r"\s*[-－–—]\s*(?=\d+(?:\.\d+)?\s*[*xX×]\s*\d+(?:\.\d+)?)",
        " ", raw_text,
    )
    parts = [p.strip() for p in _DELIMITER_RE.split(parse_text) if p.strip()]
    if len(parts) < 2:
        return None

    tail = parts[-1]
    dimension_match = _DIMENSION_RE.search(tail)
    if dimension_match:
        color = tail[:dimension_match.start()].strip()
        size_suffix = re.sub(r"\s+", "", dimension_match.group(1))
    else:
        special_match = _SPECIAL_SPEC_RE_SHIP.search(tail)
        if not special_match or special_match.start() <= 0:
            return None
        color = tail[:special_match.start()].strip()
        size_suffix = tail[special_match.start():].strip()

    style = parts[-2].strip()
    if not style or not color or not size_suffix:
        return None
    return style, color, size_suffix


def _summarize_ship(input_file, output_file, style_filter=None):
    """功能二：统计未发款式销量（状态+退款状态+实称重量=0，过滤款式总计<3）"""
    input_file = Path(input_file)
    keywords = parse_style_filter(style_filter)
    if not input_file.is_file():
        raise FileNotFoundError(f"找不到源文件：{input_file.resolve()}")
    if input_file.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("源文件必须是 .xlsx 或 .xlsm 格式。")

    source_wb = load_workbook(input_file, data_only=True, read_only=True)
    try:
        if not source_wb.worksheets:
            raise ValueError("源工作簿没有工作表。")
        source_ws = source_wb.worksheets[0]
        first_row = read_first_row(source_ws)
        headers = [normalize_header(v) for v in first_row]

        spec_index = find_index(headers, ("颜色及规格", "颜色规格"))
        quantity_index = find_index(headers, ("数量",))
        status_index = find_index(headers, ("状态",))
        refund_status_index = find_index(headers, ("退款状态",))
        actual_weight_index = find_index(headers, ("实称重量",))
        if spec_index is None:
            raise ValueError('源表第一行未找到"颜色及规格"或"颜色规格"列。')
        if quantity_index is None:
            raise ValueError('源表第一行未找到"数量"列。')
        if status_index is None:
            raise ValueError('源表第一行未找到"状态"列。')
        if refund_status_index is None:
            raise ValueError('源表第一行未找到"退款状态"列。')
        if actual_weight_index is None:
            raise ValueError('源表第一行未找到"实称重量"列。')

        style_order = []
        colors_by_style = defaultdict(list)
        aggregated = OrderedDict()
        original_label_by_key = {}
        style_totals = defaultdict(float)
        included_rows = 0
        skipped_status_rows = 0
        skipped_refund_status_rows = 0
        skipped_actual_weight_rows = 0
        skipped_rows = 0

        for row_number, row in enumerate(
            source_ws.iter_rows(min_row=2, values_only=True), start=2
        ):
            if not row or not any(v is not None for v in row):
                continue
            status_value = row[status_index] if status_index < len(row) else None
            if normalize_header(status_value) not in _ALLOWED_STATUSES:
                skipped_status_rows += 1
                continue
            refund_status_value = row[refund_status_index] if refund_status_index < len(row) else None
            if normalize_header(refund_status_value) != "未申请退款":
                skipped_refund_status_rows += 1
                continue
            actual_weight_value = row[actual_weight_index] if actual_weight_index < len(row) else None
            if not is_zero_value(actual_weight_value):
                skipped_actual_weight_rows += 1
                continue
            raw_spec = row[spec_index] if spec_index < len(row) else None
            parsed = _parse_spec_ship(raw_spec)
            if parsed is None:
                skipped_rows += 1
                continue
            quantity_value = row[quantity_index] if quantity_index < len(row) else None
            quantity = to_number(quantity_value, row_number)
            style, color, size_suffix = parsed
            if not match_style(style, keywords):
                continue
            key = (style, color, size_suffix)
            if style not in style_order:
                style_order.append(style)
            if color not in colors_by_style[style]:
                colors_by_style[style].append(color)
            if key not in aggregated:
                aggregated[key] = 0.0
                original_label_by_key[key] = raw_spec if isinstance(raw_spec, str) else str(raw_spec)
            aggregated[key] += quantity
            style_totals[style] += quantity
            included_rows += 1
    finally:
        source_wb.close()

    _write_summary_result(
        input_file, output_file,
        style_order, colors_by_style, aggregated, original_label_by_key, style_totals,
        min_total=0 if keywords else 3,
        min_total_msg="没有款式总计达到 3，未输出款式明细。",
    )

    recognized_total = sum(style_totals.values())
    print(f"[未发销量] 汇总完成：{Path(output_file).resolve()}")
    print(f"[未发销量] 已识别行数：{included_rows}，数量合计：{display_number(recognized_total)}")
    print(f"[未发销量] 状态跳过：{skipped_status_rows}，退款状态跳过：{skipped_refund_status_rows}，"
          f"实称重量跳过：{skipped_actual_weight_rows}，规格无法识别：{skipped_rows}")
    return str(Path(output_file).resolve())


# ============================================================
# 功能三：统计未申请退款款式销量
# ============================================================
def _find_color_match(parts):
    for index in range(len(parts) - 1, 0, -1):
        segment = parts[index].strip()
        if segment in _COLOR_NAMES:
            return index, segment, ""
        for color in _ORDERED_COLORS:
            if not segment.startswith(color):
                continue
            remainder = segment[len(color):]
            if remainder:
                first_char = remainder[0]
                category = unicodedata.category(first_char)
                if first_char.isspace() or category.startswith(("P", "S")):
                    return index, color, remainder.strip()
    return None


def _parse_spec_refund(raw_value):
    """未退款款式：颜色词表匹配 + 特殊规格（靠背套/加大）"""
    if raw_value is None:
        return None
    raw_text = str(raw_value).strip()
    if not raw_text or raw_text == ".":
        return None

    parse_text = re.sub(
        r"\s*[-－–—]\s*(?=\d+(?:\.\d+)?\s*[*xX×]\s*\d+(?:\.\d+)?)",
        " ", raw_text,
    )
    dimension_match = _DIMENSION_RE.search(parse_text)

    def split_parts(value):
        return [p.strip() for p in _DELIMITER_RE.split(value) if p.strip()]

    if dimension_match:
        prefix = parse_text[:dimension_match.start()].strip(" -－–—")
        size_part = re.sub(r"\s+", "", dimension_match.group(1))
        parts = split_parts(prefix)
        if len(parts) < 2:
            return None
        color_match = _find_color_match(parts)
        if color_match is not None:
            color_index, color, color_extra = color_match
            if color_index < len(parts) - 1:
                style = "-".join(parts[:color_index]).strip()
                following_parts = parts[color_index + 1:]
            else:
                style = "-".join(parts[:color_index]).strip()
                following_parts = []
            extra_parts = ([color_extra] if color_extra else []) + following_parts
            extra_spec = "-".join(p for p in extra_parts if p).strip()
            size_suffix = f"{extra_spec}{size_part}" if extra_spec else size_part
        else:
            style = "-".join(parts[:-1]).strip()
            color = parts[-1].strip()
            size_suffix = size_part
    else:
        special_match = _SPECIAL_SPEC_RE_REFUND.search(raw_text)
        if not special_match:
            parts = split_parts(raw_text)
            if len(parts) < 2:
                return None
            color = parts[-1].strip()
            if color not in _COLOR_NAMES:
                return None
            style = "-".join(parts[:-1]).strip()
            size_suffix = ""
        else:
            prefix = raw_text[:special_match.start()].strip(" -－–—")
            parts = split_parts(prefix)
            if len(parts) < 2:
                return None
            color_match = _find_color_match(parts)
            if color_match is not None:
                color_index, color, color_extra = color_match
                if color_index < len(parts) - 1:
                    style = "-".join(parts[:color_index]).strip()
                    following_parts = parts[color_index + 1:]
                else:
                    style = "-".join(parts[:color_index]).strip()
                    following_parts = []
                extra_parts = ([color_extra] if color_extra else []) + following_parts
                extra_spec = "-".join(p for p in extra_parts if p).strip()
                special_spec = special_match.group(1).strip()
                size_suffix = f"{extra_spec}{special_spec}" if extra_spec else special_spec
            else:
                style = "-".join(parts[:-1]).strip()
                color = parts[-1].strip()
                size_suffix = special_match.group(1).strip()

    if not style or not color:
        return None
    return style, color, size_suffix


def _summarize_refund(input_file, output_file, style_filter=None):
    """功能三：统计未申请退款款式销量（排除关键词，过滤款式总计<=5）"""
    input_file = Path(input_file)
    keywords = parse_style_filter(style_filter)
    if not input_file.is_file():
        raise FileNotFoundError(f"找不到源文件：{input_file.resolve()}")
    if input_file.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("源文件必须是 .xlsx 或 .xlsm 格式。")

    source_wb = load_workbook(input_file, data_only=True, read_only=True)
    try:
        if not source_wb.worksheets:
            raise ValueError("源工作簿没有工作表。")
        source_ws = source_wb.worksheets[0]
        first_row = read_first_row(source_ws)
        headers = [normalize_header(v) for v in first_row]

        spec_index = find_index(headers, ("颜色及规格", "颜色规格"))
        quantity_index = find_index(headers, ("数量",))
        status_index = find_index(headers, ("状态",))
        refund_status_index = find_index(headers, ("退款状态",))
        if spec_index is None:
            raise ValueError('源表第一行未找到"颜色及规格"或"颜色规格"列。')
        if quantity_index is None:
            raise ValueError('源表第一行未找到"数量"列。')
        if status_index is None:
            raise ValueError('源表第一行未找到"状态"列。')
        if refund_status_index is None:
            raise ValueError('源表第一行未找到"退款状态"列。')

        style_order = []
        colors_by_style = defaultdict(list)
        aggregated = OrderedDict()
        original_label_by_key = {}
        style_totals = defaultdict(float)
        included_rows = 0
        skipped_status_rows = 0
        skipped_refund_status_rows = 0
        skipped_keyword_rows = 0
        skipped_rows = 0

        for row_number, row in enumerate(
            source_ws.iter_rows(min_row=2, values_only=True), start=2
        ):
            if not row or not any(v is not None for v in row):
                continue
            status_value = row[status_index] if status_index < len(row) else None
            if normalize_header(status_value) not in _ALLOWED_STATUSES:
                skipped_status_rows += 1
                continue
            refund_status_value = row[refund_status_index] if refund_status_index < len(row) else None
            if normalize_header(refund_status_value) != "未申请退款":
                skipped_refund_status_rows += 1
                continue
            raw_spec = row[spec_index] if spec_index < len(row) else None
            raw_spec_text = str(raw_spec).strip() if raw_spec is not None else ""
            if any(kw in raw_spec_text for kw in _EXCLUDED_KEYWORDS):
                skipped_keyword_rows += 1
                continue
            parsed = _parse_spec_refund(raw_spec)
            if parsed is None:
                skipped_rows += 1
                continue
            quantity_value = row[quantity_index] if quantity_index < len(row) else None
            quantity = to_number(quantity_value, row_number)
            style, color, size_suffix = parsed
            if not match_style(style, keywords):
                continue
            key = (style, color, size_suffix)
            if style not in style_order:
                style_order.append(style)
            if color not in colors_by_style[style]:
                colors_by_style[style].append(color)
            if key not in aggregated:
                aggregated[key] = 0.0
                original_label_by_key[key] = raw_spec if isinstance(raw_spec, str) else str(raw_spec)
            aggregated[key] += quantity
            style_totals[style] += quantity
            included_rows += 1
    finally:
        source_wb.close()

    _write_summary_result(
        input_file, output_file,
        style_order, colors_by_style, aggregated, original_label_by_key, style_totals,
        min_total=0 if keywords else 6,
        min_total_msg="没有款式总计大于 5，未输出款式明细。",
    )

    recognized_total = sum(style_totals.values())
    print(f"[未退款销量] 汇总完成：{Path(output_file).resolve()}")
    print(f"[未退款销量] 已识别行数：{included_rows}，数量合计：{display_number(recognized_total)}")
    print(f"[未退款销量] 状态跳过：{skipped_status_rows}，退款状态跳过：{skipped_refund_status_rows}，"
          f"关键词排除：{skipped_keyword_rows}，规格无法识别：{skipped_rows}")
    return str(Path(output_file).resolve())


# ============================================================
# 输出写入（功能二/三共用）
# ============================================================
def _write_summary_result(input_file, output_file, style_order, colors_by_style,
                          aggregated, original_label_by_key, style_totals,
                          min_total, min_total_msg):
    output_file = Path(output_file)
    by_style_color = defaultdict(lambda: defaultdict(list))
    for (style, color, size_suffix), quantity in aggregated.items():
        by_style_color[style][color].append({
            "label": original_label_by_key[(style, color, size_suffix)],
            "size": size_suffix,
            "quantity": quantity,
        })

    export_styles = [s for s in style_order if style_totals[s] >= min_total]

    output_wb = Workbook()
    output_wb.remove(output_wb.active)
    used_names = set()

    for style in export_styles:
        ws = output_wb.create_sheet(make_sheet_name(style, used_names))
        colors = colors_by_style[style]
        items_by_color = {}
        max_items = 0
        for color in colors:
            items = sorted(
                by_style_color[style][color],
                key=lambda item: (-item["quantity"], item["size"]),
            )
            items_by_color[color] = items
            max_items = max(max_items, len(items))

        column_count = len(colors) * 2
        total_row = max_items + 2
        grand_total_row = total_row + 1

        for color_index, color in enumerate(colors):
            spec_col = color_index * 2 + 1
            quantity_col = spec_col + 1
            ws.cell(1, spec_col, "颜色规格")
            ws.cell(1, quantity_col, "数量")
            for row_index, item in enumerate(items_by_color[color], start=2):
                ws.cell(row_index, spec_col, item["label"])
                ws.cell(row_index, quantity_col, display_number(item["quantity"]))
            ws.cell(total_row, spec_col, "合计")
            ws.cell(total_row, quantity_col,
                    display_number(sum(item["quantity"] for item in items_by_color[color])))

        ws.cell(grand_total_row, 1, "总计")
        ws.cell(grand_total_row, 2, display_number(style_totals[style]))

        for row in ws.iter_rows(min_row=1, max_row=grand_total_row, min_col=1, max_col=column_count):
            for cell in row:
                cell.font = _BODY_FONT
                cell.alignment = Alignment(vertical="center")
                if cell.column % 2 == 0 and cell.row >= 2:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = "0" if float(cell.value).is_integer() else "0.##"
                    else:
                        cell.number_format = "General"

        for cell in ws[1]:
            cell.font = _HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        for row_num in (total_row, grand_total_row):
            for cell in ws[row_num][:column_count]:
                cell.font = _TOTAL_FONT
                cell.alignment = Alignment(vertical="center")
            ws.row_dimensions[row_num].height = 20

        for column_cells in ws.columns:
            column_letter = column_cells[0].column_letter
            max_display_width = 0
            for cell in column_cells:
                if cell.value is None:
                    continue
                text_value = str(cell.value)
                display_width = 0
                for char in text_value:
                    if char == "\t":
                        display_width += 4
                    elif unicodedata.east_asian_width(char) in ("F", "W"):
                        display_width += 2
                    else:
                        display_width += 1
                max_display_width = max(max_display_width, display_width)
            fitted_width = max(8, min(max_display_width + 2, 60))
            ws.column_dimensions[column_letter].width = fitted_width

        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = True

    if not export_styles:
        ws = output_wb.create_sheet("无符合条件款式")
        ws["A1"] = min_total_msg
        ws["A1"].font = _HEADER_FONT
        ws.column_dimensions["A"].width = 38

    output_file.parent.mkdir(parents=True, exist_ok=True)
    output_wb.save(output_file)


# ============================================================
# 统一入口：按功能编号分发
# ============================================================
FUNC_MAP = {
    1: ("款式统计", transform_to_target_format),
    2: ("统计未发款式销量", _summarize_ship),
    3: ("统计未申请退款款式销量", _summarize_refund),
}


def run_task(func_id, input_file, output_file, style_filter=None, do_screenshot=False):
    """执行指定功能。返回 (success, message)"""
    name, func = FUNC_MAP[func_id]
    try:
        result = func(input_file, output_file, style_filter)
        message = f"{name} 完成：{result}"

        # 可选截图
        if do_screenshot:
            try:
                # 先渲染到临时目录，再按规则分发
                import tempfile
                tmp_dir = Path(tempfile.mkdtemp(prefix="shot_"))
                paths = screenshot_workbook(output_file, tmp_dir)
                if not paths:
                    message += "\n截图：没有可截图的 sheet（可能全是无数据提示页）。"
                else:
                    target, shot_msg = save_screenshots(input_file, func_id, paths)
                    message += "\n" + shot_msg
            except Exception as shot_err:
                message += f"\n截图失败：{shot_err}"

        return True, message
    except Exception as e:
        return False, f"{name} 失败：{e}"


def default_output_path(input_file, func_id):
    """根据源文件路径生成默认输出路径（与源文件同目录）"""
    src = Path(input_file)
    prefix = {1: "款式统计", 2: "统计未发款式销量", 3: "统计未申请退款款式销量"}[func_id]
    return str(src.with_name(f"{prefix}_{src.stem}.xlsx"))


# ============================================================
# 截图功能（自绘表格图片，不依赖 Excel / LibreOffice）
# ============================================================
_SKIP_SHEET_TITLES = {"无有效数据", "无符合条件款式"}


def _find_cjk_font():
    """查找可用的中文字体文件路径（Windows / macOS / Linux）"""
    candidates = [
        r"C:\Windows\Fonts\msyh.ttc",       # 微软雅黑
        r"C:\Windows\Fonts\msyhbd.ttc",     # 微软雅黑粗体
        r"C:\Windows\Fonts\simhei.ttf",     # 黑体
        r"C:\Windows\Fonts\simsun.ttc",     # 宋体
        r"C:\Windows\Fonts\msyh.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    ]
    for path in candidates:
        if Path(path).exists():
            return path
    return None


def render_sheet_to_image(sheet, output_png):
    """将已读入的 sheet 数据渲染为 PNG 表格图片"""
    from PIL import Image, ImageDraw, ImageFont

    font_path = _find_cjk_font()
    if font_path:
        try:
            font = ImageFont.truetype(font_path, 20)
            font_bold = ImageFont.truetype(font_path, 20)
        except Exception:
            font = ImageFont.load_default()
            font_bold = font
    else:
        font = ImageFont.load_default()
        font_bold = font

    # 收集有内容的单元格（含坐标），确定表格范围
    cells = []  # (row, col, value)
    max_col = 0
    max_row = 0
    for row in sheet.iter_rows(values_only=False):
        for cell in row:
            if cell.value is not None:
                cells.append((cell.row, cell.column, cell.value))
                max_col = max(max_col, cell.column)
                max_row = max(max_row, cell.row)

    if not cells:
        return None

    # 计算每列最大显示宽度
    col_widths = {}
    for _, col, value in cells:
        text = str(value)
        w = 0
        for ch in text:
            w += 2 if unicodedata.east_asian_width(ch) in ("F", "W") else 1
        col_widths[col] = max(col_widths.get(col, 0), w)

    # 绘制参数
    cell_pad_x = 12
    cell_pad_y = 10
    line_h = 26
    header_bg = (0, 112, 192)   # 表头背景蓝
    total_text_color = (255, 0, 0)  # 合计/总计红
    grid_color = (200, 200, 200)
    text_color = (30, 30, 30)

    # 计算列 x 坐标
    x_positions = [0]
    running = 0
    for c in range(1, max_col + 1):
        w = col_widths.get(c, 6)
        running += w * 10 + cell_pad_x * 2
        x_positions.append(running)
    table_w = x_positions[-1]

    n_rows = max_row
    table_h = n_rows * line_h

    img_w = table_w + 2
    img_h = table_h + 2
    img = Image.new("RGB", (img_w, img_h), "white")
    draw = ImageDraw.Draw(img)

    # 值缓存：value -> 文本
    def text_at(r, c):
        for row, col, value in cells:
            if row == r and col == c:
                return str(value)
        return ""

    # 预判每行是否为「合计/总计」行（该行任一单元格文本为合计或总计）
    def is_total_row(r):
        for row, col, value in cells:
            if row == r and str(value) in ("合计", "总计"):
                return True
        return False

    # 预判每列是否为「数字列」：该列所有数据单元格（非表头、非合计/总计文字）均为数字
    def _is_number_val(v):
        if isinstance(v, bool):
            return False
        if isinstance(v, (int, float)):
            return True
        return False

    numeric_cols = set()
    for c in range(1, max_col + 1):
        col_values = [v for (row, col, v) in cells if col == c and row > 1]
        # 排除「合计/总计」文字，只统计纯数字
        num_vals = [v for v in col_values if _is_number_val(v)]
        text_vals = [v for v in col_values if not _is_number_val(v)]
        # 有数字且没有文字（或文字仅为合计/总计）→ 视为数字列
        if num_vals and not text_vals:
            numeric_cols.add(c)

    for r in range(1, n_rows + 1):
        total_row = is_total_row(r)
        for c in range(1, max_col + 1):
            x0 = x_positions[c - 1]
            x1 = x_positions[c]
            y0 = (r - 1) * line_h
            y1 = r * line_h

            text = text_at(r, c)
            # 背景：表头行填蓝，其余白
            if r == 1:
                draw.rectangle([x0, y0, x1, y1], fill=header_bg)
                f = font_bold
                color = (255, 255, 255)
            else:
                draw.rectangle([x0, y0, x1, y1], fill="white")
                f = font
                # 合计/总计整行（含数量）用红色
                if total_row:
                    color = total_text_color
                    f = font_bold
                else:
                    color = text_color

            # 网格线
            draw.rectangle([x0, y0, x1, y1], outline=grid_color)

            if text:
                try:
                    bbox = draw.textbbox((0, 0), text, font=f)
                    t_w = bbox[2] - bbox[0]
                    t_h = bbox[3] - bbox[1]
                except Exception:
                    t_w = 0
                    t_h = 20
                # 数字列（含表头）居中，文字列靠左
                if c in numeric_cols:
                    tx = x0 + (x1 - x0 - t_w) / 2
                else:
                    tx = x0 + cell_pad_x
                ty = y0 + (line_h - t_h) / 2 - bbox[1]
                draw.text((tx, ty), text, font=f, fill=color)

    img.save(output_png)
    return output_png


_INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|]')


def _sanitize_filename(name):
    """清洗文件名，移除 Windows 非法字符、控制字符，去首尾空白/点，超长截断"""
    if not name:
        name = "sheet"
    name = _INVALID_FILENAME_CHARS.sub('_', str(name))
    # 移除控制字符
    name = ''.join(ch for ch in name if ch >= ' ' and ch != '\x7f')
    # 去首尾空白和点
    name = name.strip().strip('.')
    if not name:
        name = "sheet"
    # Windows 路径段上限约 255，给 .png 和前缀留余量
    if len(name) > 200:
        name = name[:200].rstrip()
    return name


def screenshot_workbook(xlsx_path, output_dir):
    """把 xlsx 中每个有数据的 sheet 渲染成 PNG，返回图片路径列表。

    单张失败不影响其它 sheet，且对重名/非法文件名做清洗与去重。
    """
    from openpyxl import load_workbook as _lw
    wb = _lw(xlsx_path, data_only=True)
    paths = []
    used_names = set()
    try:
        for ws in wb.worksheets:
            if ws.title in _SKIP_SHEET_TITLES:
                continue
            # 跳过无数据的 sheet
            has_data = any(
                value is not None
                for row in ws.iter_rows(values_only=True)
                for value in row
            )
            if not has_data:
                continue

            base = _sanitize_filename(ws.title)
            name = base
            idx = 2
            while name in used_names:
                name = f"{base}_{idx}"
                idx += 1
            used_names.add(name)

            out_png = Path(output_dir) / f"{name}.png"
            try:
                render_sheet_to_image(ws, str(out_png))
                paths.append(str(out_png))
            except Exception:
                # 单张渲染失败不中断整体，继续处理后续 sheet
                continue
    finally:
        wb.close()
    return paths


def save_screenshots(input_file, func_id, screenshot_paths):
    """
    按规则保存截图：
    - 数量 > 1 → 在输入文件同目录新建文件夹存放
    - 数量 == 1 → 直接放输入文件同目录
    返回 (dir_or_file, message)
    """
    src = Path(input_file)
    prefix = {1: "款式统计", 2: "统计未发款式销量", 3: "统计未申请退款款式销量"}[func_id]

    if len(screenshot_paths) == 0:
        return None, "没有可截图的 sheet。"

    if len(screenshot_paths) == 1:
        # 直接放输入文件同目录，文件名带功能前缀 + sheet 名
        src_name = screenshot_paths[0]
        target = src.with_name(f"{prefix}_{Path(src_name).name}")
        import shutil
        shutil.move(src_name, str(target))
        return str(target), f"已生成 1 张截图：{target}"

    # 数量 > 1，新建文件夹
    folder = src.parent / f"{prefix}_截图"
    folder.mkdir(parents=True, exist_ok=True)
    import shutil
    for p in screenshot_paths:
        shutil.move(p, str(folder / Path(p).name))
    return str(folder), f"已生成 {len(screenshot_paths)} 张截图，存放于：{folder}"


# ============================================================
# 版本信息与在线更新
# ============================================================
APP_VERSION = "1.0.0"
GITHUB_REPO = "JaylonChun10/ExcelStyleStatistics"
# 最新版本信息地址（GitHub raw），用于启动时检查更新
VERSION_URL = f"https://raw.githubusercontent.com/{GITHUB_REPO}/main/version.json"
RELEASES_URL = f"https://github.com/{GITHUB_REPO}/releases"


# ============================================================
# GUI（tkinter）— 扁平化美化版
# ============================================================
# 配色体系（Excel 绿主题：主绿 + 浅灰背景）
_C = {
    "primary": "#2F8A5B",      # Excel 主绿
    "primary_dark": "#237046", # 主绿深（hover）
    "primary_light": "#E2F0E8",# 主绿浅（选中背景）
    "bg": "#F4F4F4",           # 窗口浅灰背景
    "card": "#FFFFFF",         # 内容白卡片
    "border": "#D5D5D5",       # 边框
    "head_bg": "#2F8A5B",      # 区块标题栏绿
    "head_fg": "#FFFFFF",      # 标题栏文字白
    "text": "#404040",         # 主文字
    "text_sub": "#909090",     # 次要文字
    "success": "#2F8A5B",      # 成功绿
    "error": "#D9534F",        # 错误红
    "warn": "#D98A3D",         # 提示橙
    "info_bg": "#FFF6EC",      # 提示框背景
    "info_fg": "#8A5B2D",      # 提示框文字
    "btn_gray": "#F9F9F9",     # 次要按钮底
    "btn_gray_border": "#D2D2D2",  # 次要按钮边框
}


def _icon_path():
    """返回图标路径（兼容源码运行与 PyInstaller 打包）。"""
    import sys
    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).parent
    return base / "app_icon.ico"


def _load_icon(root):
    """加载窗口图标（失败则忽略）。"""
    try:
        import sys
        # 优先用 .ico（标题栏 + 任务栏）
        ico = _icon_path()
        if ico.is_file():
            root.iconbitmap(str(ico))
            return
    except Exception:
        pass
    # 降级：透明占位（保证不报错）
    try:
        import base64
        import tkinter
        gif = base64.b64decode(
            "R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=="
        )
        root.iconphoto(False, tkinter.PhotoImage(data=gif))
    except Exception:
        pass


def _setup_styles(root=None):
    """定制 ttk 主题：扁平化、统一配色与字体。"""
    import tkinter as tk
    from tkinter import ttk

    # 显式传入 master，避免 ttk.Style 隐式创建默认根窗口
    style = ttk.Style(root)
    try:
        style.theme_use("clam")  # clam 主题最易定制
    except Exception:
        pass

    font_family = "Microsoft YaHei"

    # 通用背景
    style.configure(".", background=_C["bg"], foreground=_C["text"],
                    font=(font_family, 10), borderwidth=0, relief="flat")

    # 主按钮
    style.configure("Primary.TButton",
                    background=_C["primary"], foreground="#FFFFFF",
                    font=(font_family, 10, "bold"),
                    padding=(18, 8), borderwidth=0, relief="flat",
                    focusthickness=0)
    style.map("Primary.TButton",
              background=[("active", _C["primary_dark"]),
                          ("disabled", "#B9C8F0")],
              foreground=[("disabled", "#EFF3FF")])

    # 次级按钮（灰底灰字，扁平，参考图里的次要按钮）
    style.configure("Secondary.TButton",
                    background=_C["btn_gray"], foreground=_C["text"],
                    font=(font_family, 9),
                    padding=(14, 6), borderwidth=1, relief="solid",
                    bordercolor=_C["btn_gray_border"], focusthickness=0)
    style.map("Secondary.TButton",
              background=[("active", "#F5F7FA")],
              foreground=[("active", _C["primary"])])

    # 输入框
    style.configure("App.TEntry",
                    fieldbackground=_C["card"], foreground=_C["text"],
                    bordercolor=_C["border"], lightcolor=_C["border"],
                    darkcolor=_C["border"], padding=6,
                    insertcolor=_C["text"])
    style.map("App.TEntry",
              bordercolor=[("focus", _C["primary"])],
              lightcolor=[("focus", _C["primary"])],
              darkcolor=[("focus", _C["primary"])])

    # 复选按钮
    style.configure("App.TCheckbutton",
                    background=_C["card"], foreground=_C["text"],
                    font=(font_family, 10))
    style.map("App.TCheckbutton",
              background=[("active", _C["card"]), ("selected", _C["card"])],
              foreground=[("selected", _C["primary"])])

    # 进度条
    style.configure("App.Horizontal.TProgressbar",
                    background=_C["primary"], troughcolor=_C["border"],
                    bordercolor=_C["border"], lightcolor=_C["primary"],
                    darkcolor=_C["primary"], thickness=8)

    # 标签
    style.configure("App.TLabel", background=_C["bg"], foreground=_C["text"],
                    font=(font_family, 10))
    style.configure("Sub.TLabel", background=_C["bg"], foreground=_C["text_sub"],
                    font=(font_family, 9))

    # Notebook（Tab 页签）
    style.configure("App.TNotebook", background=_C["bg"],
                    borderwidth=0, tabmargins=(0, 0, 0, 0))
    style.configure("App.TNotebook.Tab",
                    background=_C["card"], foreground=_C["text_sub"],
                    font=(font_family, 10, "bold"),
                    padding=(22, 10), borderwidth=0, focusthickness=0)
    style.map("App.TNotebook.Tab",
              background=[("selected", _C["card"])],
              foreground=[("selected", _C["primary"])])

    return style


def build_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    # 注意：必须先创建根窗口，再初始化 ttk 样式。
    # 否则 ttk.Style() 会隐式创建另一个默认 Tk 根窗口，导致出现空白「tk」窗口。
    root = tk.Tk()
    root.title("Excel款式统计工具")
    root.geometry("860x700")
    root.minsize(820, 660)
    root.configure(bg=_C["bg"])

    _setup_styles(root)

    _load_icon(root)

    # 辅助：统一「Excel 绿标题栏 + 白卡片」分区容器，返回卡片 frame
    def _section(parent, title, padx=16, pady_top=12, pady_bot=8):
        outer = tk.Frame(parent, bg=_C["bg"])
        outer.pack(fill="x", padx=padx, pady=(pady_top, pady_bot))
        head = tk.Frame(outer, bg=_C["head_bg"])
        head.pack(fill="x")
        tk.Label(head, text=title, bg=_C["head_bg"], fg=_C["head_fg"],
                 font=("Microsoft YaHei", 10, "bold"), anchor="w",
                 padx=12, pady=5).pack(fill="x")
        card = tk.Frame(outer, bg=_C["card"], highlightbackground=_C["border"],
                        highlightthickness=1)
        card.pack(fill="x")
        return card

    # ---------- 源文件分区 ----------
    input_card = _section(root, "源文件（三个功能共用同一 Excel）", pady_top=14, pady_bot=10)
    input_var = tk.StringVar()
    input_entry = ttk.Entry(input_card, textvariable=input_var, style="App.TEntry")
    input_entry.pack(side="left", fill="x", expand=True, padx=(14, 10), pady=12)

    def pick_input():
        f = filedialog.askopenfilename(
            title="选择源 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls"), ("所有文件", "*.*")],
        )
        if f:
            input_var.set(f)

    ttk.Button(input_card, text="浏览选择", style="Secondary.TButton",
               command=pick_input).pack(side="right", padx=(0, 14), pady=12)

    # ---------- 功能选择（顶部卡片式切换）----------
    func_defs = [
        ("款式统计", 1,
         "无额外筛选，直接按「款式 + 颜色」分类统计全部数据（颜色自动去除尺寸、括号说明）。"),
        ("未发款式销量", 2,
         "状态 ∈ {发货中、已发货、异常、已付款待审核}，且退款状态 = 未申请退款，且实称重量 = 0；款式总计 ≥ 3 才输出。"),
        ("未申请退款销量", 3,
         "状态 ∈ {发货中、已发货、异常、已付款待审核}，且退款状态 = 未申请退款；排除含关键词（定做、枕套、吊牌、定制、枕芯）的规格；款式总计 > 5 才输出。"),
    ]

    # 顶部卡片容器
    tab_bar = tk.Frame(root, bg=_C["bg"])
    tab_bar.pack(fill="x", padx=16, pady=(0, 0))

    # 内容容器（切换显示）
    content_host = tk.Frame(root, bg=_C["bg"])
    content_host.pack(fill="both", expand=True, padx=16, pady=(8, 0))

    # 每个功能的内容 frame 与状态
    pages = {}
    card_buttons = {}

    def show_func(func_id):
        # 高亮切换
        for fid, (btn, lbl) in card_buttons.items():
            if fid == func_id:
                btn.configure(bg=_C["primary"], highlightbackground=_C["primary"])
                lbl.configure(bg=_C["primary"], fg="#FFFFFF")
            else:
                btn.configure(bg=_C["card"], highlightbackground=_C["border"])
                lbl.configure(bg=_C["card"], fg=_C["text"])
        for fid, page in pages.items():
            if fid == func_id:
                page.pack(fill="both", expand=True)
            else:
                page.pack_forget()

    def build_page(func_id, desc):
        page = tk.Frame(content_host, bg=_C["bg"])

        # 筛选条件：直接一行灰字显示，不用模块包裹
        tip_lbl = tk.Label(page, text="筛选条件：" + desc, bg=_C["bg"],
                           fg=_C["text_sub"], font=("Microsoft YaHei", 9),
                           justify="left", anchor="w", wraplength=780)
        tip_lbl.pack(fill="x", padx=2, pady=(2, 8))

        # 指定款式分区
        filter_card = _section(page, "指定款式（可选）", padx=0, pady_bot=6)
        filter_var = tk.StringVar()
        filter_entry = ttk.Entry(filter_card, textvariable=filter_var, style="App.TEntry")
        filter_entry.pack(fill="x", padx=14, pady=(10, 4))
        tk.Label(filter_card, text="可多个，用逗号 / 顿号分隔；留空则统计全部",
                 bg=_C["card"], fg=_C["text_sub"], font=("Microsoft YaHei", 9),
                 anchor="w").pack(anchor="w", padx=14, pady=(0, 10))

        # 生成截图 + 开始处理（同一行）
        action_row = tk.Frame(page, bg=_C["bg"])
        action_row.pack(fill="x", padx=2, pady=(0, 6))
        shot_var = tk.BooleanVar(value=False)
        shot_chk = tk.Checkbutton(
            action_row, text="整理完成后生成 sheet 截图", variable=shot_var,
            bg=_C["bg"], fg=_C["text"], activebackground=_C["bg"],
            activeforeground=_C["primary"], selectcolor=_C["card"],
            font=("Microsoft YaHei", 10), cursor="hand2", highlightthickness=0)
        shot_chk.pack(side="left")

        def start():
            src = input_var.get().strip()
            if not src:
                messagebox.showwarning("提示", "请先选择输入文件。")
                return
            if not Path(src).is_file():
                messagebox.showerror("错误", f"输入文件不存在：\n{src}")
                return

            dst = default_output_path(src, func_id)
            style_filter = filter_var.get().strip()
            do_shot = shot_var.get()

            start_btn.configure(state="disabled")
            prog.start(12)
            append_log(f"开始 {func_defs[func_id-1][0]} ...", "info")
            append_log(f"输入：{src}", "info")
            append_log(f"输出：{dst}", "info")
            append_log(f"指定款式：{style_filter if style_filter else '全部'}", "info")
            append_log(f"生成截图：{'是' if do_shot else '否'}", "info")

            def worker():
                try:
                    ok, msg = run_task(func_id, src, dst, style_filter, do_shot)
                except Exception as e:
                    ok, msg = False, f"未预期错误：{e}\n{traceback.format_exc()}"
                root.after(0, lambda: _done(ok, msg))

            def _done(ok, msg):
                prog.stop()
                start_btn.configure(state="normal")
                append_log(msg, "success" if ok else "error")
                append_log("处理完成 ✔" if ok else "处理失败 ✘",
                           "success" if ok else "error")

            threading.Thread(target=worker, daemon=True).start()

        start_btn = ttk.Button(action_row, text="开始处理", style="Primary.TButton",
                               command=start)
        start_btn.pack(side="right", padx=(0, 2))

        # 进度条（放在按钮下方）
        prog = ttk.Progressbar(page, mode="indeterminate",
                               style="App.Horizontal.TProgressbar")
        prog.pack(fill="x", padx=2, pady=(0, 6))

        # 日志分区
        log_card = _section(page, "运行日志", padx=0, pady_bot=0)
        log = tk.Text(log_card, height=10, state="disabled", wrap="word",
                      bg="#FAFBFC", fg=_C["text"], relief="flat",
                      font=("Microsoft YaHei", 9), padx=12, pady=8,
                      highlightthickness=0, selectbackground=_C["primary_light"])
        log.pack(fill="both", expand=True, padx=12, pady=(8, 12))

        # 日志标签：支持 info / success / error / warn 彩色输出
        log.tag_configure("info", foreground=_C["text"])
        log.tag_configure("success", foreground=_C["success"])
        log.tag_configure("error", foreground=_C["error"])
        log.tag_configure("warn", foreground=_C["warn"])

        def append_log(msg, tag="info"):
            log.configure(state="normal")
            log.insert("end", msg + "\n", tag)
            log.see("end")
            log.configure(state="disabled")

        return page

    # 构建顶部卡片按钮
    for i, (title, func_id, desc) in enumerate(func_defs):
        btn = tk.Frame(tab_bar, bg=_C["card"], highlightbackground=_C["border"],
                       highlightthickness=1, cursor="hand2")
        btn.pack(side="left", fill="x", expand=True,
                 padx=(0 if i == 0 else 6, 6 if i == 2 else 0))
        lbl = tk.Label(btn, text=title, bg=_C["card"], fg=_C["text"],
                       font=("Microsoft YaHei", 10, "bold"), padx=10, pady=10,
                       cursor="hand2")
        lbl.pack(fill="x")
        # 绑定点击
        for w in (btn, lbl):
            w.bind("<Button-1>", lambda e, fid=func_id: show_func(fid))
        card_buttons[func_id] = (btn, lbl)

    # 构建内容页
    for title, func_id, desc in func_defs:
        pages[func_id] = build_page(func_id, desc)

    # 默认显示第一个
    show_func(1)

    # ---------- 底部「图个妙」广告位（右下角，非按钮）----------
    footer = tk.Frame(root, bg=_C["bg"])
    footer.pack(fill="x", padx=16, pady=(8, 12))

    def open_tugemiao(event=None):
        import webbrowser
        webbrowser.open("https://tugemiao.junlistudio.com/")

    ad = tk.Label(
        footer, text="推荐 · 图个妙（AI生图，第三方服务）",
        bg=_C["bg"], fg=_C["text_sub"],
        font=("Microsoft YaHei", 9),
        cursor="hand2", anchor="e",
    )
    ad.pack(side="right")
    ad.bind("<Button-1>", open_tugemiao)

    return root


def _check_update(root):
    """后台检查 GitHub 最新版本，有新版则提示下载。"""
    import json
    import urllib.request

    def worker():
        try:
            req = urllib.request.Request(VERSION_URL, headers={"User-Agent": "ExcelStyleStatistics"})
            with urllib.request.urlopen(req, timeout=6) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            latest = data.get("version", "")
            if latest and latest != APP_VERSION:
                note = data.get("note", "")
                msg = f"发现新版本 v{latest}\n当前版本：v{APP_VERSION}"
                if note:
                    msg += f"\n\n更新说明：{note}"
                root.after(0, lambda: _show_update(root, msg))
        except Exception:
            # 网络失败、无新版等情况静默忽略
            pass

    threading.Thread(target=worker, daemon=True).start()


def _show_update(root, msg):
    from tkinter import messagebox
    if messagebox.askyesno("发现新版本", msg + "\n\n是否前往下载？"):
        import webbrowser
        webbrowser.open(RELEASES_URL)


def main():
    try:
        root = build_gui()
    except Exception as e:
        # 无 GUI 环境（如命令行）时打印错误，并写入日志文件便于诊断
        err = f"启动 GUI 失败：{e}\n{traceback.format_exc()}"
        print(err)
        try:
            log_path = Path(__file__).with_name("启动错误日志.txt") \
                if "__file__" in globals() and "__compiled__" not in globals() \
                else Path.cwd() / "启动错误日志.txt"
            log_path.write_text(err, encoding="utf-8")
        except Exception:
            pass
        return
    # 启动后延迟 1 秒后台检查更新（不阻塞界面）
    root.after(1000, lambda: _check_update(root))
    root.mainloop()


if __name__ == "__main__":
    main()
