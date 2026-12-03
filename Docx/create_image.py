import os
from PIL import Image, ImageDraw
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# 1. Generate high-res (300 DPI) background graphics for 2.125" x 3.379" (1:1.59 ratio)
W, H = 638, 1014  # 2.125 * 300 = 637.5, 3.379 * 300 = 1013.7

def create_base_bg():
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    
    # Subtle diagonal light grey stripes
    for i in range(-H, W + H, 140):
        draw.polygon([(i, 0), (i + 70, 0), (i - 200 + 70, H), (i - 200, H)], fill=(248, 249, 251))
    
    # Top thin dark blue bar
    draw.rectangle([0, 0, W, 16], fill=(10, 75, 145))
    
    # Top-right geometric blue shapes
    draw.polygon([(320, 0), (470, 0), (495, 32), (345, 32)], fill=(65, 130, 190))
    draw.polygon([(465, 0), (505, 0), (485, 28)], fill=(15, 45, 95))
    draw.polygon([(500, 0), (638, 0), (638, 55), (535, 55)], fill=(15, 75, 145))
    draw.polygon([(485, 15), (545, 15), (585, 65), (525, 65)], fill=(55, 120, 180))
    draw.polygon([(580, 65), (638, 65), (638, 95)], fill=(25, 85, 150))

    # Bottom-left geometric triangles
    draw.polygon([(0, H - 110), (140, H), (0, H)], fill=(210, 225, 240))
    draw.polygon([(0, H - 75), (95, H), (0, H)], fill=(55, 120, 180))
    draw.polygon([(0, H - 45), (55, H), (0, H)], fill=(15, 45, 95))

    # Bottom-right geometric triangles
    draw.polygon([(W, H - 110), (W - 140, H), (W, H)], fill=(210, 225, 240))
    draw.polygon([(W, H - 75), (W - 95, H), (W, H)], fill=(55, 120, 180))
    draw.polygon([(W, H - 45), (W - 55, H), (W, H)], fill=(15, 45, 95))
    
    return img

# Front background
front_bg = create_base_bg()
draw_f = ImageDraw.Draw(front_bg)

# Middle blue band behind photo
draw_f.rectangle([0, 355, W, 535], fill=(5, 75, 145))

# Bottom-left geometric triangles
draw_f.polygon([(0, H - 110), (140, H), (0, H)], fill=(210, 225, 240))
draw_f.polygon([(0, H - 75), (95, H), (0, H)], fill=(55, 120, 180))
draw_f.polygon([(0, H - 45), (55, H), (0, H)], fill=(15, 45, 95))

# Bottom-right geometric triangles
draw_f.polygon([(W, H - 110), (W - 140, H), (W, H)], fill=(210, 225, 240))
draw_f.polygon([(W, H - 75), (W - 95, H), (W, H)], fill=(55, 120, 180))
draw_f.polygon([(W, H - 45), (W - 55, H), (W, H)], fill=(15, 45, 95))

front_bg.save("front_bg.png")

# Back background
back_bg = create_base_bg()
back_bg.save("back_bg.png")

# Create a placeholder photo image
photo_img = Image.new("RGB", (300, 340), (0, 155, 195))
draw_p = ImageDraw.Draw(photo_img)
# Simple silhouette
draw_p.ellipse([105, 60, 195, 150], fill=(220, 235, 245))
draw_p.pieslice([60, 165, 240, 350], 180, 360, fill=(220, 235, 245))
photo_img.save("photo_placeholder.png")

print("Backgrounds and placeholder created successfully.")