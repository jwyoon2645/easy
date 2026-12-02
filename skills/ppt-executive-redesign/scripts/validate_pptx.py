import sys
from pathlib import Path

from pptx import Presentation


sys.stdout.reconfigure(encoding="utf-8")


def validate(path):
    prs = Presentation(path)
    width, height = prs.slide_width, prs.slide_height
    issues = []

    for slide_number, slide in enumerate(prs.slides, 1):
        if not slide.shapes:
            issues.append(f"슬라이드 {slide_number}: 도형 없음")
        for shape in slide.shapes:
            if shape.left < 0 or shape.top < 0:
                issues.append(f"슬라이드 {slide_number}: 음수 좌표 {shape.name}")
            if shape.left + shape.width > width + 1000:
                issues.append(f"슬라이드 {slide_number}: 가로 경계 초과 {shape.name}")
            if shape.top + shape.height > height + 1000:
                issues.append(f"슬라이드 {slide_number}: 세로 경계 초과 {shape.name}")
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text and run.font.size and run.font.size.pt < 8:
                            issues.append(
                                f"슬라이드 {slide_number}: 8pt 미만 텍스트 "
                                f"{shape.name} ({run.font.size.pt:.1f}pt)"
                            )

    return prs, issues


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("usage: validate_pptx.py PRESENTATION.pptx")
    path = Path(sys.argv[1])
    presentation, problems = validate(path)
    print(f"file={path}")
    print(f"slides={len(presentation.slides)}")
    print(
        "size="
        f"{presentation.slide_width / 914400:.3f}x"
        f"{presentation.slide_height / 914400:.3f}"
    )
    print(f"issues={len(problems)}")
    for problem in problems:
        print(problem)
    if problems:
        raise SystemExit(1)
