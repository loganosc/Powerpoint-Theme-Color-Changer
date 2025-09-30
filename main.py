from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL, MSO_COLOR_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
import os

# === Helpers ===
def parse_rgb(value: str) -> RGBColor:
    """Accepts '#RRGGBB' or 'R,G,B'."""
    value = value.strip()
    if value.startswith("#") and len(value) == 7:
        r = int(value[1:3], 16)
        g = int(value[3:5], 16)
        b = int(value[5:7], 16)
        return RGBColor(r, g, b)
    elif "," in value:
        parts = [int(p.strip()) for p in value.split(",")]
        if len(parts) == 3:
            return RGBColor(*parts)
    raise ValueError("Invalid color format. Use '#RRGGBB' or 'R,G,B'.")

def shape_has_solid_rgb(shape):
    try:
        f = shape.fill
        return (f.type == MSO_FILL.SOLID
                and f.fore_color.type == MSO_COLOR_TYPE.RGB)
    except Exception:
        return False

def replace_shape_fill_if_match(shape, old_rgb, new_rgb):
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            replace_shape_fill_if_match(sub, old_rgb, new_rgb)
        return

    if not hasattr(shape, "fill"):
        return

    try:
        f = shape.fill
    except Exception:
        return

    try:
        if f.type == MSO_FILL.SOLID and f.fore_color.type == MSO_COLOR_TYPE.RGB:
            if f.fore_color.rgb == old_rgb:
                f.fore_color.rgb = new_rgb
    except Exception:
        pass

def replace_background_if_match(bg, old_rgb, new_rgb):
    try:
        f = bg.fill
        if f.type == MSO_FILL.SOLID and f.fore_color.type == MSO_COLOR_TYPE.RGB:
            if f.fore_color.rgb == old_rgb:
                f.fore_color.rgb = new_rgb
    except Exception:
        pass

# === User Input ===
pptx_path = input("Enter path to .pptx file: ").strip()
old_color_input = input("Enter old color (format '#RRGGBB' or 'R,G,B'): ")
new_color_input = input("Enter new color (format '#RRGGBB' or 'R,G,B'): ")

old_color = parse_rgb(old_color_input)
new_color = parse_rgb(new_color_input)

# === Process Presentation ===
prs = Presentation(pptx_path)

for master in prs.slide_masters:
    for shp in master.shapes:
        replace_shape_fill_if_match(shp, old_color, new_color)
    replace_background_if_match(master.background, old_color, new_color)

    for layout in master.slide_layouts:
        for shp in layout.shapes:
            replace_shape_fill_if_match(shp, old_color, new_color)
        replace_background_if_match(layout.background, old_color, new_color)

# === Save output ===
output_path = os.path.join(os.path.dirname(pptx_path), "UPDATED_" + os.path.basename(pptx_path))
prs.save(output_path)
print(f"✅ Updated presentation saved at:\n{output_path}")
