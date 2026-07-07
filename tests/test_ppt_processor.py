import os
import sys
import io
import csv
import shutil
import tempfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from ppt_processor import PPTProcessor
from ppt_processor import PPTX_AVAILABLE

if PPTX_AVAILABLE:
    import pptx
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.dml.color import RGBColor
    from PIL import Image


def test_processor_initializes_without_windows_com():
    processor = PPTProcessor()
    assert hasattr(processor, 'com_available')
    assert isinstance(processor.com_available, bool)


def test_prepare_presentation_input_uses_pptx_as_is():
    deck_path = os.path.join(os.getcwd(), "sample.pptx")

    processor = PPTProcessor()

    assert processor._prepare_presentation_input(deck_path) == os.path.abspath(deck_path)


def test_prepare_presentation_input_rejects_unknown_extensions():
    text_path = os.path.join(os.getcwd(), "sample.txt")

    processor = PPTProcessor()

    try:
        processor._prepare_presentation_input(text_path)
    except ValueError as exc:
        assert "Unsupported input file type" in str(exc)
    else:
        raise AssertionError("Unsupported extensions should raise ValueError")


def test_bulk_process_folder_converts_and_cleans_each_file_independently():
    if not PPTX_AVAILABLE:
        return

    input_dir = tempfile.mkdtemp(prefix="ppt_brand_remover_test_in_")
    output_dir = tempfile.mkdtemp(prefix="ppt_brand_remover_test_out_")
    try:
        filenames = ["deck_a.pptx", "deck_b.pptx"]
        for filename in filenames:
            prs = pptx.Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            box = slide.shapes.add_textbox(0, 0, prs.slide_width, 500000)
            box.text_frame.text = "Old Company Confidential"
            prs.save(os.path.join(input_dir, filename))

        profile = {
            "text_patterns": [{"text": "Old Company Confidential"}],
            "image_signatures": [],
            "shape_patterns": [],
            "match_threshold": 0.5,
        }

        processor = PPTProcessor()
        log_lines, report_data = processor.bulk_process_folder(input_dir, output_dir, profile)

        assert len(report_data) == 2
        assert {row["Filename"] for row in report_data} == set(filenames)
        for row in report_data:
            assert row["Status"] == "Success"
            assert row["TextRemoved"] == 1

        for filename in filenames:
            cleaned_path = os.path.join(output_dir, f"{os.path.splitext(filename)[0]}_cleaned.pptx")
            assert os.path.exists(cleaned_path)
            cleaned_prs = pptx.Presentation(cleaned_path)
            cleaned_slide = cleaned_prs.slides[0]
            assert all(not (s.has_text_frame and "Old Company" in s.text_frame.text) for s in cleaned_slide.shapes)

        with open(os.path.join(output_dir, "report.csv"), newline="", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
        assert len(rows) == 2
    finally:
        shutil.rmtree(input_dir, ignore_errors=True)
        shutil.rmtree(output_dir, ignore_errors=True)


def test_apply_region_overlays_adds_cover_shape():
    if not PPTX_AVAILABLE:
        return

    processor = PPTProcessor()
    prs = pptx.Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = Image.new("RGB", (320, 180), "white")
    image_stream = io.BytesIO()
    background.save(image_stream, format="PNG")
    image_stream.seek(0)
    slide.shapes.add_picture(image_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    profile = {
        "region_overlays": [
            {
                "rel_left": 0.1,
                "rel_top": 0.8,
                "rel_width": 0.2,
                "rel_height": 0.05,
                "fill_color": "FFFFFF",
            }
        ]
    }

    added = processor._apply_region_overlays(slide, profile, prs.slide_width / 12700, prs.slide_height / 12700)

    assert added == 1
    assert len(slide.shapes) == 2


def test_region_patch_uses_reference_image_over_white_fallback():
    if not PPTX_AVAILABLE:
        return

    processor = PPTProcessor()
    prs = pptx.Presentation()
    # Blank layout - no embedded background picture and no solid fill defined,
    # simulating a slide whose background is a gradient (the common real-world case).
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_w = prs.slide_width / 12700
    slide_h = prs.slide_height / 12700

    reference_image = Image.new("RGB", (400, 300), (120, 30, 140))
    region = {"rel_left": 0.6, "rel_top": 0.7, "rel_width": 0.2, "rel_height": 0.2}

    patch_stream = processor._create_region_background_patch(
        slide, region, slide_w, slide_h, reference_image=reference_image
    )

    assert patch_stream is not None
    patch = Image.open(patch_stream).convert("RGB")
    px = patch.getpixel((patch.width // 2, patch.height // 2))
    assert abs(px[0] - 120) < 40 and abs(px[1] - 30) < 40 and abs(px[2] - 140) < 40


def test_find_region_occurrences_locates_all_watermark_instances():
    if not PPTX_AVAILABLE:
        return
    from ppt_processor import cv2 as cv2_dep
    if cv2_dep is None:
        return

    from PIL import ImageDraw

    processor = PPTProcessor()
    img_w, img_h = 400, 300
    reference = Image.new("RGB", (img_w, img_h), (230, 230, 230))
    draw = ImageDraw.Draw(reference)
    patch_w, patch_h = 40, 20
    # Same watermark repeated at two different corners - a fixed-position region
    # should only ever find the first one; the whole-slide search should find both.
    positions = [(10, 10), (340, 260)]
    for (x, y) in positions:
        # A patch with internal contrast (not a flat solid color) - normalized
        # cross-correlation is degenerate against a zero-variance template.
        draw.rectangle([x, y, x + patch_w, y + patch_h], fill=(20, 20, 20))
        draw.rectangle([x + 10, y + 5, x + 25, y + 15], fill=(200, 200, 60))

    template = reference.crop((positions[0][0], positions[0][1], positions[0][0] + patch_w, positions[0][1] + patch_h))
    region = {
        "rel_left": positions[0][0] / img_w,
        "rel_top": positions[0][1] / img_h,
        "rel_width": patch_w / img_w,
        "rel_height": patch_h / img_h,
    }

    boxes = processor._find_region_occurrences(reference, template, region, threshold=0.8)

    assert len(boxes) == 2
    found_lefts = sorted(b[0] for b in boxes)
    assert found_lefts[0] < 20
    assert found_lefts[1] > 300


def test_find_region_occurrences_returns_none_for_solid_color_template():
    if not PPTX_AVAILABLE:
        return
    from ppt_processor import cv2 as cv2_dep
    if cv2_dep is None:
        return

    processor = PPTProcessor()
    reference = Image.new("RGB", (400, 300), (230, 230, 230))
    template = Image.new("RGB", (40, 20), (20, 20, 20))
    region = {"rel_left": 0.0, "rel_top": 0.0, "rel_width": 40 / 400, "rel_height": 20 / 300}

    # A near-uniform-color template makes normalized cross-correlation unreliable;
    # the caller should be told "couldn't search" (None) rather than "found nothing"
    # ([]), so it falls back to the fixed trained position instead of silently
    # skipping a real logo/text that just happens to be a flat color.
    result = processor._find_region_occurrences(reference, template, region, threshold=0.8)

    assert result is None


def test_inpaint_region_preserves_background_only_removes_foreground():
    if not PPTX_AVAILABLE:
        return
    from ppt_processor import cv2 as cv2_dep
    if cv2_dep is None:
        return

    from PIL import ImageDraw

    processor = PPTProcessor()
    img = Image.new("RGB", (200, 150), (240, 240, 245))
    draw = ImageDraw.Draw(img)
    # The trained box has margin around the actual glyph, as a real user's drag
    # selection typically would - only the glyph should get removed/reconstructed.
    box = (60, 50, 140, 100)
    glyph_box = (85, 65, 115, 85)
    draw.rectangle(glyph_box, fill=(10, 10, 10))

    patch = processor._inpaint_region(img, box)

    bg_local = (5, 5)
    original_bg_pixel = img.getpixel((box[0] + bg_local[0], box[1] + bg_local[1]))
    patched_bg_pixel = patch.getpixel(bg_local)
    assert sum(abs(a - b) for a, b in zip(original_bg_pixel, patched_bg_pixel)) < 10

    glyph_local = (glyph_box[0] - box[0] + 5, glyph_box[1] - box[1] + 5)
    glyph_pixel_after = patch.getpixel(glyph_local)
    assert sum(abs(c - 10) for c in glyph_pixel_after) > 30


def test_region_search_rejects_same_shape_different_color():
    if not PPTX_AVAILABLE:
        return
    from ppt_processor import cv2 as cv2_dep
    if cv2_dep is None:
        return

    from PIL import ImageDraw

    processor = PPTProcessor()
    img_w, img_h = 400, 300
    reference = Image.new("RGB", (img_w, img_h), (230, 230, 230))
    draw = ImageDraw.Draw(reference)
    patch_w, patch_h = 40, 20

    # Same silhouette (rectangle-in-rectangle accent) reused with a totally
    # different color scheme, like a decorative graphic that recurs across
    # differently-themed slides. Only the true, matching-color occurrence
    # should be reported.
    true_pos = (10, 10)
    decoy_pos = (340, 260)
    draw.rectangle([true_pos[0], true_pos[1], true_pos[0] + patch_w, true_pos[1] + patch_h], fill=(20, 20, 140))
    draw.rectangle([true_pos[0] + 10, true_pos[1] + 5, true_pos[0] + 25, true_pos[1] + 15], fill=(200, 200, 60))
    draw.rectangle([decoy_pos[0], decoy_pos[1], decoy_pos[0] + patch_w, decoy_pos[1] + patch_h], fill=(140, 20, 20))
    draw.rectangle([decoy_pos[0] + 10, decoy_pos[1] + 5, decoy_pos[0] + 25, decoy_pos[1] + 15], fill=(60, 200, 200))

    template = reference.crop((true_pos[0], true_pos[1], true_pos[0] + patch_w, true_pos[1] + patch_h))
    region = {
        "rel_left": true_pos[0] / img_w,
        "rel_top": true_pos[1] / img_h,
        "rel_width": patch_w / img_w,
        "rel_height": patch_h / img_h,
    }

    boxes = processor._find_region_occurrences(reference, template, region, threshold=0.5)

    assert len(boxes) == 1
    assert boxes[0][0] < 20


def test_find_region_occurrences_matches_a_differently_sized_instance():
    if not PPTX_AVAILABLE:
        return
    from ppt_processor import cv2 as cv2_dep
    if cv2_dep is None:
        return

    from PIL import ImageDraw

    processor = PPTProcessor()
    img_w, img_h = 400, 300
    reference = Image.new("RGB", (img_w, img_h), (230, 230, 230))
    draw = ImageDraw.Draw(reference)

    def draw_logo(x, y, w, h):
        draw.rectangle([x, y, x + w, y + h], fill=(20, 20, 140))
        draw.rectangle([x + w * 0.25, y + h * 0.25, x + w * 0.6, y + h * 0.75], fill=(200, 200, 60))

    # Trained instance (used as the template) is 40x20; a second slide layout
    # renders the *same* logo ~30% larger, at a totally different position -
    # a fixed-scale-only search would miss this one entirely.
    train_pos = (10, 10)
    train_w, train_h = 40, 20
    draw_logo(train_pos[0], train_pos[1], train_w, train_h)

    other_pos = (300, 240)
    other_w, other_h = int(train_w * 1.3), int(train_h * 1.3)
    draw_logo(other_pos[0], other_pos[1], other_w, other_h)

    template = reference.crop((train_pos[0], train_pos[1], train_pos[0] + train_w, train_pos[1] + train_h))
    region = {
        "rel_left": train_pos[0] / img_w,
        "rel_top": train_pos[1] / img_h,
        "rel_width": train_w / img_w,
        "rel_height": train_h / img_h,
    }

    boxes = processor._find_region_occurrences(reference, template, region, threshold=0.68)

    assert len(boxes) == 2
    lefts = sorted(b[0] for b in boxes)
    assert lefts[0] < 20
    assert lefts[1] > 280


def _add_picture_to_shapetree(shapes, image_stream, x, y, cx, cy):
    """
    LayoutShapes/MasterShapes don't expose add_picture() publicly like SlideShapes
    does, so build the <p:pic> XML directly against the collection's image part.
    """
    from pptx.oxml import parse_xml

    image_part, rId = shapes.part.get_or_add_image_part(image_stream)
    pic_xml = (
        '<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<p:nvPicPr><p:cNvPr id="2" name="bg.png"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )
    shapes._spTree.append(parse_xml(pic_xml))


def test_find_background_picture_falls_back_to_layout():
    if not PPTX_AVAILABLE:
        return

    processor = PPTProcessor()
    prs = pptx.Presentation()
    layout = prs.slide_layouts[6]
    background = Image.new("RGB", (320, 180), "purple")
    image_stream = io.BytesIO()
    background.save(image_stream, format="PNG")
    image_stream.seek(0)
    _add_picture_to_shapetree(layout.shapes, image_stream, 0, 0, prs.slide_width, prs.slide_height)
    slide = prs.slides.add_slide(layout)

    # The picture lives on the layout, not on the slide itself.
    assert len(slide.shapes) == 0
    bg_shape = processor._find_background_picture(slide)

    assert bg_shape is not None
    assert bg_shape.shape_type == 13


def test_clean_pptx_shapes_clears_text_but_keeps_filled_shape():
    if not PPTX_AVAILABLE:
        return

    processor = PPTProcessor()
    prs = pptx.Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, int(prs.slide_height * 0.9), prs.slide_width, int(prs.slide_height * 0.1)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0x80, 0x00, 0x80)
    bar.text_frame.text = "Other Company Footer"

    profile = {
        "text_patterns": [{"text": "Other Company Footer", "shape_type": bar.shape_type}],
        "image_signatures": [],
        "shape_patterns": [],
        "match_threshold": 0.5,
    }

    slide_w = prs.slide_width / 12700
    slide_h = prs.slide_height / 12700
    removed_txt, removed_img, removed_shp = processor._clean_pptx_shapes_collection(
        slide.shapes, profile, slide_w, slide_h, "slide"
    )

    assert removed_txt == 1
    assert len(slide.shapes) == 1
    remaining = slide.shapes[0]
    assert remaining.text_frame.text == ""
    assert remaining.fill.fore_color.rgb == RGBColor(0x80, 0x00, 0x80)
