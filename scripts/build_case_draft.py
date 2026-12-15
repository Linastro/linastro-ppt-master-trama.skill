from argparse import ArgumentParser
from copy import deepcopy
from dataclasses import dataclass
from io import BytesIO
from itertools import product
import json
from pathlib import Path

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt


TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "PPT模板 - 美化.pptx"
SLIDE_SIZE = (12192000, 6858000)
GAP = 12


@dataclass
class Figure:
    caption: str
    data: bytes
    aspect: float


def load_figure(item, root):
    if not isinstance(item, dict) or set(item) - {"file", "caption"} or "file" not in item:
        raise ValueError("每张图片填写 file，可另填 caption。")
    path = (root / item["file"]).resolve(strict=True)
    caption = item.get("caption", "").strip()
    with Image.open(path) as source:
        orientation = source.getexif().get(274, 1)
        if source.format in {"PNG", "JPEG"} and orientation == 1 and source.mode not in {"CMYK", "I", "F"}:
            width, height = source.size
            data = path.read_bytes()
        else:
            img = ImageOps.exif_transpose(source)
            width, height = img.size
            stream = BytesIO()
            img.convert("RGBA" if "A" in img.getbands() else "RGB").save(stream, format="PNG")
            data = stream.getvalue()
    return Figure(caption, data, width / height)


def pack_bands(aspects, bounds):
    x, y, width, height = bounds
    for cuts in product((False, True), repeat=len(aspects) - 1):
        bands = [[aspects[0]]]
        for cut, aspect in zip(cuts, aspects[1:]):
            if cut:
                bands.append([])
            bands[-1].append(aspect)
        natural = [(width - GAP * (len(row) - 1)) / sum(row) for row in bands]
        height_limit = height - GAP * (len(bands) - 1)
        scale = min(1, height_limit / sum(natural))
        band_heights = [value * scale for value in natural]
        top = y + (height_limit - sum(band_heights)) / 2
        boxes = []
        for band, band_height in zip(bands, band_heights):
            widths = [aspect * band_height for aspect in band]
            left = x + (width - sum(widths) - GAP * (len(band) - 1)) / 2
            for item_width in widths:
                boxes.append((left, top, item_width, band_height))
                left += item_width + GAP
            top += band_height + GAP
        yield boxes


def layout_figures(figures, caption_space):
    # The canvas is 1280 by 720 reference pixels. Keep the artwork above the footer.
    bounds = (52, 123, 1176, 545 - caption_space)
    aspects = [f.aspect for f in figures]
    x, y, width, height = bounds
    horizontal = list(pack_bands(aspects, bounds))
    vertical = [
        [(top, left, h, w) for left, top, w, h in boxes]
        for boxes in pack_bands([1 / ratio for ratio in aspects], (y, x, height, width))
    ]
    # A transposed arrangement can interleave reading order. Keep reading order
    # stable when the manifest pairs individual captions with related views.
    vertical = [
        boxes for boxes in vertical
        if [i for i, _ in sorted(enumerate(boxes), key=lambda pair: (round(pair[1][1], 4), pair[1][0]))]
        == list(range(len(boxes)))
    ]
    return max(horizontal + vertical, key=lambda boxes: sum(w * h for _, _, w, h in boxes))


def clear_body(slide):
    title = slide.shapes.title
    for shape in list(slide.shapes):
        if shape.element is not title.element:
            shape.element.getparent().remove(shape.element)
    return title


def add_picture_page(slide, figures, title):
    heading = clear_body(slide)
    if heading.text != title:
        run = next((run for p in heading.text_frame.paragraphs for run in p.runs), None)
        if run is None or len(heading.text_frame.paragraphs) != 1 or len(heading.text_frame.paragraphs[0].runs) != 1:
            heading.text = title
        else:
            run.text = title
    if not figures:
        return
    caption_space = 35 if any(item.caption for item in figures) else 0
    # Reserve a dedicated caption band. With multi-row layouts, the captions
    # identify each image in reading order on one or two centered lines.
    for figure, (x, y, w, h) in zip(figures, layout_figures(figures, caption_space)):
        slide.shapes.add_picture(BytesIO(figure.data), emu(x), emu(y), emu(w), emu(h))
    if caption_space:
        labels = [figure.caption.replace("\n", " ") for figure in figures]
        count = sum(bool(label) for label in labels)
        if count == 1 and len(figures) == 1:
            lines = [labels[0]]
        else:
            annotated = [f"{i + 1}. {label}" for i, label in enumerate(labels) if label]
            split = (len(annotated) + 1) // 2 if len("　　".join(annotated)) > 52 else len(annotated)
            lines = ["　　".join(annotated[:split])]
            if split < len(annotated):
                lines.append("　　".join(annotated[split:]))
        box = slide.shapes.add_textbox(emu(53), emu(637), emu(1174), emu(34))
        frame = box.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        for i, line in enumerate(lines):
            paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            paragraph.alignment = PP_ALIGN.CENTER
            paragraph.space_before = paragraph.space_after = Pt(0)
            run = paragraph.add_run()
            run.text = line
            run.font.name = "等线"
            run.font.size = Pt(12 if len(line) <= 55 else 10)


def emu(value):
    return round(value * 9525)


def read_groups(manifest):
    spec = json.loads(manifest.read_text(encoding="utf-8-sig"))
    if not isinstance(spec, dict) or set(spec) != {"groups"} or not isinstance(spec["groups"], list):
        raise ValueError("清单顶层填写 groups 数组。")
    groups = []
    for group in spec["groups"]:
        if not isinstance(group, dict) or set(group) - {"title", "section", "images"}:
            raise ValueError("每个组填写 images，可另填 title 和 section。")
        images = group.get("images")
        if not isinstance(images, list) or not 1 <= len(images) <= 4:
            raise ValueError("每个影像组包含 1 至 4 张图片。图片较多时分组分页。")
        section = group.get("section", "exams")
        if section not in {"exams", "treatment"}:
            raise ValueError("section 只能填 exams 或 treatment。")
        title = group.get("title") or ("检查结果" if section == "exams" else "后续治疗")
        groups.append((section, title, [load_figure(image, manifest.parent) for image in images]))
    return groups


def add_template_page(deck, prototype, position):
    slide = deck.slides.add_slide(prototype.slide_layout)
    title = slide.shapes.title
    if title is None:
        raise ValueError("检查页的原生版式须包含标题占位符。")
    # Copy the source title's style and transform. The bundled title has no
    # relationship-bearing children, so it is portable within this package.
    original = prototype.shapes.title.element
    if any(key.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}")
           for node in original.iter() for key in node.attrib):
        raise ValueError("检查页标题包含媒体或链接，请改用原生编辑排图。")
    copied_title = deepcopy(original)
    copied_title.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(title.shape_id))
    title.element.addnext(copied_title)
    title.element.getparent().remove(title.element)
    ids = deck.slides._sldIdLst
    new_id = ids[-1]
    ids.remove(new_id)
    ids.insert(position, new_id)
    return slide


def build_draft(manifest, output, template):
    groups = read_groups(manifest)
    deck = Presentation(template)
    if (deck.slide_width, deck.slide_height) != SLIDE_SIZE or len(deck.slides) != 8:
        raise ValueError("请使用内置的八页 16:9 模板，其他版式由 ppt-master 原生编辑处理。")
    prototype = deck.slides[4]
    if prototype.shapes.title is None or prototype.shapes.title.text.strip() != "检查结果":
        raise ValueError("模板第 5 页须为「检查结果」。")
    exams = [(title, figures) for section, title, figures in groups if section == "exams"]
    treatment = [(title, figures) for section, title, figures in groups if section == "treatment"]
    first_title, first_figures = exams[0] if exams else ("检查结果", [])
    add_picture_page(prototype, first_figures, first_title)
    for position, (title, figures) in enumerate(exams[1:], start=5):
        slide = add_template_page(deck, prototype, position)
        add_picture_page(slide, figures, title)
    for title, figures in treatment:
        slide = add_template_page(deck, prototype, len(deck.slides))
        add_picture_page(slide, figures, title)
    # Align package slide numbers with presentation order for native round-trip editing.
    deck.part.rename_slide_parts([slide_id.rId for slide_id in deck.slides._sldIdLst])
    payload = BytesIO()
    deck.save(payload)
    with output.open("xb") as file:
        file.write(payload.getbuffer())
    return len(deck.slides)


def main():
    parser = ArgumentParser(description="从创伤中心空白模板和本地影像清单生成已排图的病例 PPTX 底稿。")
    parser.add_argument("manifest", type=Path, help="影像分组清单 JSON")
    parser.add_argument("output", type=Path, help="要创建的底稿 PPTX，须是新文件")
    parser.add_argument("--template", type=Path, default=TEMPLATE, help="兼容的八页原生模板")
    args = parser.parse_args()
    try:
        count = build_draft(args.manifest.resolve(), args.output, args.template)
    except (OSError, ValueError, TypeError, KeyError) as error:
        parser.exit(1, f"{error}\n")
    print(f"{args.output}（{count} 页底稿）")


if __name__ == "__main__":
    main()
