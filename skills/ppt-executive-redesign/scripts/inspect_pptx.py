import json
import sys
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


sys.stdout.reconfigure(encoding="utf-8")


def color_value(color):
    try:
        if color.type is None:
            return None
        if color.rgb is not None:
            return str(color.rgb)
        if color.theme_color is not None:
            return f"theme:{color.theme_color}"
    except (AttributeError, ValueError):
        return None
    return None


def inspect(source_path):
    source = Path(source_path)
    prs = Presentation(source)
    slides = []
    font_names = Counter()
    font_sizes = Counter()
    colors = Counter()

    for index, slide in enumerate(prs.slides, 1):
        shapes = []
        texts = []
        for shape in slide.shapes:
            item = {
                "name": shape.name,
                "type": str(shape.shape_type),
                "left": round(shape.left / 914400, 3),
                "top": round(shape.top / 914400, 3),
                "width": round(shape.width / 914400, 3),
                "height": round(shape.height / 914400, 3),
            }
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                item["image_ext"] = shape.image.ext
                item["image_size"] = list(shape.image.size)
            if shape.has_chart:
                chart = shape.chart
                item["chart_type"] = str(chart.chart_type)
                item["chart_series"] = [series.name for series in chart.series]
                try:
                    item["chart_values"] = [list(series.values) for series in chart.series]
                except (AttributeError, TypeError, ValueError):
                    pass
            if shape.has_table:
                item["table"] = [
                    [cell.text for cell in row.cells]
                    for row in shape.table.rows
                ]
            if shape.has_text_frame:
                shape_text = shape.text.strip()
                if shape_text:
                    item["text"] = shape_text
                    texts.append(shape_text)
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.name:
                            font_names[run.font.name] += 1
                        if run.font.size:
                            font_sizes[round(run.font.size.pt, 1)] += 1
                        value = color_value(run.font.color)
                        if value:
                            colors[value] += 1
            shapes.append(item)
        slides.append(
            {
                "number": index,
                "layout": slide.slide_layout.name,
                "shape_count": len(slide.shapes),
                "texts": texts,
                "shapes": shapes,
            }
        )

    return {
        "source": str(source),
        "size_inches": [
            round(prs.slide_width / 914400, 3),
            round(prs.slide_height / 914400, 3),
        ],
        "slide_count": len(prs.slides),
        "slide_masters": len(prs.slide_masters),
        "fonts": font_names.most_common(),
        "font_sizes": font_sizes.most_common(),
        "colors": colors.most_common(),
        "slides": slides,
    }


if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit("usage: inspect_pptx.py SOURCE.pptx REPORT.json")
    report = inspect(sys.argv[1])
    output = Path(sys.argv[2])
    output.write_text(
        json.dumps(report, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "slide_count": report["slide_count"],
                "size_inches": report["size_inches"],
                "fonts": report["fonts"],
                "font_sizes": report["font_sizes"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
