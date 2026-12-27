"""sheetcore 最小示例：基础读写与「插入内嵌图片后复制工作表」。

运行：python examples/demo.py
输出目录默认为系统临时目录下的 sheetcore_examples，可用 SHEETCORE_DEMO_DIR 覆盖。
"""

from __future__ import annotations

import base64
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import sheetcore as sc

# ---- 可配置项 ----
OUTPUT_DIR = os.environ.get(
    "SHEETCORE_DEMO_DIR",
    os.path.join(tempfile.gettempdir(), "sheetcore_examples"),
)
IMAGE_PATH = os.environ.get("SHEETCORE_DEMO_IMAGE", "")  # 留空则使用内置 1x1 PNG
# -------------------

# 内置 48x48 蓝色 PNG，保证示例不依赖外部图片文件且肉眼可见
BUILTIN_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAIAAADYYG7QAAAAQklEQVR4nO3OQQ0AIAwAsSlBJ2IRgwuOR5MK6Kx9vjL5QEhISKgeCAkJCdUDISEhoXogJCQkVA+EhISE6oGQkNBjF/m6AsSe0Q75AAAAAElFTkSuQmCC"
)


def demo_basic() -> str:
    """创建工作簿、写数据与公式、设置样式，再打开读取并原地保真编辑。"""
    path = os.path.join(OUTPUT_DIR, "basic.xlsx")

    b = sc.create_workbook()
    s = b.sheet("Sheet1")
    s.set_range("A1:C1", [["品名", "单价", "数量"]])
    s.set_range("A2:C3", [["苹果", 5.5, 12], ["香蕉", 3.2, 20]])
    s.set_cell_style(
        "A1:C1",
        sc.Style(font=sc.FontStyle(bold=True), fill=sc.FillStyle(color="FFFFFF00")),
    )
    s.set_cell_formula("D2", "B2*C2")
    s.set_cell_formula("D3", "B3*C3")
    s.set_col_width(1, 14)
    b.save_as(path)

    b2 = sc.open_workbook(path)
    s2 = b2.sheet("Sheet1")
    print("A1:", s2.get_cell_value("A1"), "| B2:", s2.get_cell_value("B2"))
    print("D2 公式:", s2.get_cell_formula("D2"))
    print("前两行:", s2.get_rows())

    s2.insert_rows(2, 1)
    s2.add_comment("A1", "由 sheetcore 生成", "demo")
    b2.save()
    print("插入行后 A3:", sc.get_cell_value(path, "Sheet1", "A3"))
    return path


def demo_picture_copy() -> str:
    """插入 WPS 单元格内嵌图片，再复制工作表并核对图片随表复制。"""
    path = os.path.join(OUTPUT_DIR, "pic_demo.xlsx")
    img = open(IMAGE_PATH, "rb").read() if IMAGE_PATH else BUILTIN_PNG

    b = sc.create_workbook()
    s = b.sheet("Sheet1")
    s.set_cell_value("A1", "带内嵌图片的工作表")
    s.set_col_width(2, 18)                    # 单元格图片按单元格大小显示
    s.set_row_height(2, 45)
    s.add_cell_picture_from_bytes("B2", img)  # WPS _xlfn.DISPIMG + cellimages.xml
    copy_name = b.copy_sheet("Sheet1", "Sheet1_副本")
    b.save_as(path)

    b2 = sc.open_workbook(path)
    print("工作表:", sc.get_sheet_list(path))
    print("图片数:", len(b2.sheet("Sheet1").get_pictures()),
          len(b2.sheet(copy_name).get_pictures()),
          "| 媒体:", [p.media_path for p in b2.sheet(copy_name).get_pictures()])
    return path


if __name__ == "__main__":
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    demo_basic()
    demo_picture_copy()
    print("输出目录:", OUTPUT_DIR)
