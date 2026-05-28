from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Iterable
from xml.etree import ElementTree

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

from .font_finder import find_default_font
from .range_parser import ExcelRange, parse_excel_range


MAX_OUTPUT_PIXELS = 90_000_000
DEFAULT_COL_WIDTH = 8.43
DEFAULT_ROW_HEIGHT_PT = 15
BASE_DPI = 96


@dataclass(frozen=True)
class RenderResult:
    output_path: Path
    sheet_name: str
    range_ref: str
    width: int
    height: int


def render_range_to_png(
    workbook_path: Path,
    range_text: str,
    output_path: Path,
    scale: int = 3,
    show_gridlines: bool = True,
) -> RenderResult:
    excel_range = parse_excel_range(range_text)
    scale = max(1, min(int(scale), 5))

    style_wb = load_workbook(workbook_path, data_only=False)
    value_wb = load_workbook(workbook_path, data_only=True)
    try:
        if excel_range.sheet_name not in style_wb.sheetnames:
            available = ", ".join(style_wb.sheetnames)
            raise ValueError(f"找不到工作表：{excel_range.sheet_name}。可用工作表：{available}")

        ws = style_wb[excel_range.sheet_name]
        value_ws = value_wb[excel_range.sheet_name]
        theme_colors = _theme_colors(style_wb)

        base_col_widths = _column_widths(ws, excel_range)
        base_row_heights = _row_heights(ws, excel_range)
        col_widths = [max(1, round(width * scale)) for width in base_col_widths]
        row_heights = [max(1, round(height * scale)) for height in base_row_heights]
        x_positions = _prefix_positions(col_widths)
        y_positions = _prefix_positions(row_heights)
        width = x_positions[-1] + 1
        height = y_positions[-1] + 1

        if width * height > MAX_OUTPUT_PIXELS:
            raise ValueError("输出图片太大，请缩小单元格范围或降低清晰度倍率。")

        image = Image.new("RGBA", (width, height), "white")
        draw = ImageDraw.Draw(image)
        merges = _merge_lookup(ws.merged_cells.ranges)

        _draw_fills(draw, ws, excel_range, merges, x_positions, y_positions, scale, theme_colors)
        _draw_text(draw, ws, value_ws, excel_range, merges, x_positions, y_positions, scale, theme_colors)
        _draw_borders(
            draw,
            ws,
            excel_range,
            merges,
            x_positions,
            y_positions,
            scale,
            theme_colors,
            show_gridlines=show_gridlines,
        )

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(suffix=".png", dir=output_path.parent, delete=False) as temp:
            temp_path = Path(temp.name)
        image.save(temp_path)
        temp_path.replace(output_path)

        return RenderResult(
            output_path=output_path,
            sheet_name=excel_range.sheet_name,
            range_ref=_canonical_range(excel_range),
            width=width,
            height=height,
        )
    finally:
        style_wb.close()
        value_wb.close()


def _column_widths(ws, excel_range: ExcelRange) -> list[float]:
    widths = []
    default_width = ws.sheet_format.defaultColWidth or DEFAULT_COL_WIDTH
    for col in range(excel_range.min_col, excel_range.max_col + 1):
        letter = get_column_letter(col)
        dimension = ws.column_dimensions.get(letter)
        if dimension and dimension.hidden:
            widths.append(0)
            continue
        width = dimension.width if dimension and dimension.width else default_width
        widths.append(_excel_col_width_to_px(width))
    return widths


def _row_heights(ws, excel_range: ExcelRange) -> list[float]:
    heights = []
    default_height = ws.sheet_format.defaultRowHeight or DEFAULT_ROW_HEIGHT_PT
    for row in range(excel_range.min_row, excel_range.max_row + 1):
        dimension = ws.row_dimensions.get(row)
        if dimension and dimension.hidden:
            heights.append(0)
            continue
        height_pt = dimension.height if dimension and dimension.height else default_height
        heights.append(height_pt * BASE_DPI / 72)
    return heights


def _excel_col_width_to_px(width: float) -> float:
    if width <= 0:
        return 0
    if width < 1:
        return width * 12
    return width * 8 + 8


def _prefix_positions(sizes: Iterable[int]) -> list[int]:
    positions = [0]
    for size in sizes:
        positions.append(positions[-1] + size)
    return positions


def _merge_lookup(merged_ranges) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    lookup = {}
    for merged in merged_ranges:
        bounds = (merged.min_col, merged.min_row, merged.max_col, merged.max_row)
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                lookup[(col, row)] = bounds
    return lookup


def _draw_fills(draw, ws, excel_range, merges, x_positions, y_positions, scale, theme_colors) -> None:
    for row in range(excel_range.min_row, excel_range.max_row + 1):
        for col in range(excel_range.min_col, excel_range.max_col + 1):
            bounds = _visible_cell_bounds(col, row, excel_range, merges, x_positions, y_positions)
            if not bounds:
                continue
            cell = ws.cell(row=row, column=col)
            fill = _cell_fill(cell, theme_colors)
            if fill:
                draw.rectangle(bounds, fill=fill)


def _draw_text(draw, ws, value_ws, excel_range, merges, x_positions, y_positions, scale, theme_colors) -> None:
    for row in range(excel_range.min_row, excel_range.max_row + 1):
        for col in range(excel_range.min_col, excel_range.max_col + 1):
            bounds = _visible_cell_bounds(col, row, excel_range, merges, x_positions, y_positions)
            if not bounds:
                continue

            style_cell = ws.cell(row=row, column=col)
            value_cell = value_ws.cell(row=row, column=col)
            text = _format_value(value_cell.value, style_cell.number_format)
            if text == "":
                continue

            font = _font_for_cell(style_cell, scale)
            color = _color_to_rgba(style_cell.font.color, default=(0, 0, 0, 255), theme_colors=theme_colors)
            alignment = style_cell.alignment
            x1, y1, x2, y2 = bounds
            padding = max(3, round(4 * scale))
            text_box = (x1 + padding, y1 + padding, x2 - padding, y2 - padding)

            lines = _text_lines(draw, text, font, max(1, text_box[2] - text_box[0]), bool(alignment.wrap_text))
            if not lines:
                continue

            line_gap = max(1, round(2 * scale))
            line_heights = [_text_size(draw, line, font)[1] for line in lines]
            total_text_height = sum(line_heights) + line_gap * (len(lines) - 1)
            y = _aligned_y(text_box, total_text_height, alignment.vertical)

            for line, line_height in zip(lines, line_heights):
                line_width = _text_size(draw, line, font)[0]
                x = _aligned_x(text_box, line_width, alignment.horizontal, style_cell.data_type)
                _draw_text_with_weight(draw, (x, y), line, font, fill=color, bold=bool(style_cell.font.bold), scale=scale)
                y += line_height + line_gap


def _draw_borders(draw, ws, excel_range, merges, x_positions, y_positions, scale, theme_colors, show_gridlines: bool) -> None:
    grid_color = (216, 216, 216, 255)
    grid_width = max(1, round(scale * 0.45))

    for row in range(excel_range.min_row, excel_range.max_row + 1):
        for col in range(excel_range.min_col, excel_range.max_col + 1):
            bounds = _visible_cell_bounds(col, row, excel_range, merges, x_positions, y_positions)
            if not bounds:
                continue

            cell = ws.cell(row=row, column=col)
            x1, y1, x2, y2 = bounds
            sides = (
                ("left", (x1, y1, x1, y2)),
                ("right", (x2, y1, x2, y2)),
                ("top", (x1, y1, x2, y1)),
                ("bottom", (x1, y2, x2, y2)),
            )

            for side_name, line in sides:
                side = getattr(cell.border, side_name)
                border = _border_style(side, scale, theme_colors)
                if border:
                    color, width = border
                    draw.line(line, fill=color, width=width)
                elif show_gridlines:
                    draw.line(line, fill=grid_color, width=grid_width)


def _visible_cell_bounds(col, row, excel_range, merges, x_positions, y_positions):
    merge = merges.get((col, row))
    if merge:
        min_col, min_row, max_col, max_row = merge
        if (col, row) != (min_col, min_row):
            return None
        min_col = max(min_col, excel_range.min_col)
        min_row = max(min_row, excel_range.min_row)
        max_col = min(max_col, excel_range.max_col)
        max_row = min(max_row, excel_range.max_row)
    else:
        min_col = max_col = col
        min_row = max_row = row

    x1 = x_positions[min_col - excel_range.min_col]
    y1 = y_positions[min_row - excel_range.min_row]
    x2 = x_positions[max_col - excel_range.min_col + 1]
    y2 = y_positions[max_row - excel_range.min_row + 1]
    return (x1, y1, x2, y2)


def _cell_fill(cell, theme_colors) -> tuple[int, int, int, int] | None:
    fill = cell.fill
    if not fill or fill.fill_type != "solid":
        return None
    return _color_to_rgba(fill.fgColor, default=None, theme_colors=theme_colors)


def _border_style(side, scale: int, theme_colors) -> tuple[tuple[int, int, int, int], int] | None:
    if not side or not side.style:
        return None

    width_map = {
        "hair": 1,
        "dotted": 1,
        "dashDotDot": 1,
        "dashDot": 1,
        "dashed": 1,
        "thin": 1,
        "medium": 2,
        "mediumDashed": 2,
        "mediumDashDot": 2,
        "mediumDashDotDot": 2,
        "slantDashDot": 2,
        "thick": 3,
        "double": 3,
    }
    width = max(1, round(width_map.get(side.style, 1) * scale * 0.7))
    color = _color_to_rgba(side.color, default=(0, 0, 0, 255), theme_colors=theme_colors)
    return color, width


def _color_to_rgba(color, default, theme_colors):
    if color is None:
        return default

    try:
        if color.type == "rgb" and color.rgb:
            rgb = color.rgb
            if len(rgb) == 8:
                rgb = rgb[2:]
            return tuple(int(rgb[i : i + 2], 16) for i in range(0, 6, 2)) + (255,)

        if color.type == "indexed" and color.indexed is not None:
            value = COLOR_INDEX[color.indexed]
            if len(value) == 8:
                value = value[2:]
            return tuple(int(value[i : i + 2], 16) for i in range(0, 6, 2)) + (255,)

        if color.type == "theme" and color.theme is not None:
            base = theme_colors.get(color.theme)
            if not base:
                return default
            return _apply_tint(base, color.tint or 0)
    except (TypeError, ValueError, IndexError):
        return default

    return default


def _theme_colors(workbook) -> dict[int, tuple[int, int, int, int]]:
    defaults = {
        0: (255, 255, 255, 255),
        1: (0, 0, 0, 255),
        2: (231, 230, 230, 255),
        3: (68, 84, 106, 255),
    }
    if not workbook.loaded_theme:
        return defaults

    try:
        root = ElementTree.fromstring(workbook.loaded_theme)
    except ElementTree.ParseError:
        return defaults

    namespace = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    scheme = root.find(".//a:clrScheme", namespace)
    if scheme is None:
        return defaults

    order = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
    colors = {}
    for index, name in enumerate(order):
        node = scheme.find(f"a:{name}", namespace)
        if node is None:
            continue
        value = _theme_node_rgb(node, namespace)
        if value:
            colors[index] = value

    colors.update({key: value for key, value in defaults.items() if key not in colors})
    return colors


def _theme_node_rgb(node, namespace) -> tuple[int, int, int, int] | None:
    srgb = node.find(".//a:srgbClr", namespace)
    if srgb is not None and srgb.get("val"):
        value = srgb.get("val")
        return tuple(int(value[i : i + 2], 16) for i in range(0, 6, 2)) + (255,)

    system = node.find(".//a:sysClr", namespace)
    if system is not None and system.get("lastClr"):
        value = system.get("lastClr")
        return tuple(int(value[i : i + 2], 16) for i in range(0, 6, 2)) + (255,)
    return None


def _apply_tint(color: tuple[int, int, int, int], tint: float) -> tuple[int, int, int, int]:
    if tint == 0:
        return color
    channels = []
    for channel in color[:3]:
        if tint < 0:
            adjusted = channel * (1 + tint)
        else:
            adjusted = channel + (255 - channel) * tint
        channels.append(max(0, min(255, round(adjusted))))
    return (*channels, color[3])


def _font_for_cell(cell, scale: int):
    size = int(round((cell.font.sz or 11) * BASE_DPI / 72 * scale))
    font_path = find_default_font()
    if font_path:
        try:
            return ImageFont.truetype(str(font_path), size=size)
        except OSError:
            pass
    return ImageFont.load_default(size=size)


def _format_value(value, number_format: str | None) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, Decimal):
        value = float(value)
    if isinstance(value, float):
        if number_format and "%" in number_format:
            return f"{value * 100:.2f}".rstrip("0").rstrip(".") + "%"
        if value.is_integer():
            return str(int(value))
        return f"{value:.10g}"
    return str(value)


def _text_lines(draw, text: str, font, max_width: int, wrap: bool) -> list[str]:
    explicit_lines = str(text).splitlines() or [str(text)]
    if not wrap:
        return explicit_lines

    lines = []
    for raw_line in explicit_lines:
        current = ""
        for char in raw_line:
            candidate = current + char
            if current and _text_size(draw, candidate, font)[0] > max_width:
                lines.append(current)
                current = char
            else:
                current = candidate
        lines.append(current)
    return lines


def _text_size(draw, text, font) -> tuple[int, int]:
    box = draw.textbbox((0, 0), text, font=font)
    return box[2] - box[0], box[3] - box[1]


def _aligned_x(text_box, text_width, horizontal, data_type) -> int:
    x1, _, x2, _ = text_box
    horizontal = horizontal or "general"
    if horizontal in {"center", "centerContinuous"}:
        return x1 + max(0, (x2 - x1 - text_width) // 2)
    if horizontal == "right" or (horizontal == "general" and data_type == "n"):
        return x2 - text_width
    return x1


def _aligned_y(text_box, text_height, vertical) -> int:
    _, y1, _, y2 = text_box
    vertical = vertical or "bottom"
    if vertical == "center":
        return y1 + max(0, (y2 - y1 - text_height) // 2)
    if vertical == "top":
        return y1
    return y2 - text_height


def _draw_text_with_weight(draw, xy, text, font, fill, bold: bool, scale: int) -> None:
    draw.text(xy, text, font=font, fill=fill)
    if bold:
        offset = max(1, round(scale * 0.35))
        draw.text((xy[0] + offset, xy[1]), text, font=font, fill=fill)


def _canonical_range(excel_range: ExcelRange) -> str:
    return (
        f"{excel_range.sheet_name}!"
        f"{get_column_letter(excel_range.min_col)}{excel_range.min_row}:"
        f"{get_column_letter(excel_range.max_col)}{excel_range.max_row}"
    )
