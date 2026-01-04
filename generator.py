import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from PIL import Image


def images_to_pptx_from_paths(
    image_paths,
    output_path,
    add_title=False,
    title_regex=r"Charging\s+(\d{4})-(\d{2})-(\d{2})",
    default_title="BIỂU ĐỒ",
):
    """
    Tạo PowerPoint từ danh sách đường dẫn ảnh.

    Parameters
    ----------
    image_paths : list[str]
        Danh sách path ảnh
    output_path : str
        File pptx xuất ra
    add_title : bool
        Có thêm tiêu đề theo tên file hay không
    """

    if not image_paths:
        raise ValueError("image_paths rỗng")

    prs = Presentation()
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    title_height = Inches(1.0)

    for img in image_paths:
        if not os.path.exists(img):
            continue

        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # ===== Title (optional) =====
        if add_title:
            match = re.search(title_regex, os.path.basename(img))
            if match:
                y, m, d = match.groups()
                title_text = f"NGÀY {d}/{m}/{y}"
            else:
                title_text = default_title

            title_box = slide.shapes.add_textbox(
                Inches(0), Inches(0.2), slide_width, title_height
            )
            tf = title_box.text_frame
            tf.text = title_text
            p = tf.paragraphs[0]
            p.font.bold = True
            p.font.size = Pt(28)
            p.alignment = PP_ALIGN.CENTER

        # ===== Image =====
        with Image.open(img) as im:
            img_w, img_h = im.size

        max_w = slide_width
        max_h = slide_height - (title_height if add_title else 0)

        img_ratio = img_w / img_h
        slide_ratio = max_w / max_h

        if img_ratio > slide_ratio:
            display_w = max_w
            display_h = max_w / img_ratio
        else:
            display_h = max_h
            display_w = max_h * img_ratio

        left = (slide_width - display_w) / 2
        top = (
            title_height if add_title else Inches(0)
        ) + (max_h - display_h) / 2

        slide.shapes.add_picture(
            img, left, top, width=display_w, height=display_h
        )

    prs.save(output_path)
    return output_path
