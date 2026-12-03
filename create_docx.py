import docx
from docx.shared import Inches, Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

doc = docx.Document()

# Set page size to 2.125" x 3.379" (1:1.59 ratio)
section = doc.sections[0]
section.page_width = Inches(2.125)
section.page_height = Inches(3.379)
section.top_margin = Inches(0.20)
section.bottom_margin = Inches(0.08)
section.left_margin = Inches(0.12)
section.right_margin = Inches(0.12)

FONT_NAME = "Nirmala UI"

def add_bg_image(paragraph, image_path, width_in=2.125, height_in=3.379):
    """Add a full-page background image anchored behind text."""
    run = paragraph.add_run()
    inline_shape = run.add_picture(image_path, width=Inches(width_in), height=Inches(height_in))
    
    # Convert inline to anchor behindDoc="1"
    inline = inline_shape._inline
    r_id = inline.xpath('./a:graphic/a:graphicData/pic:pic/pic:blipFill/a:blip/@r:embed')[0]
    cx = int(Inches(width_in))
    cy = int(Inches(height_in))
    
    anchor_xml = f'''
    <wp:anchor {nsdecls("wp", "a", "pic", "r")} distT="0" distB="0" distL="0" distR="0"
               simplePos="0" relativeHeight="251658240" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
      <wp:extent cx="{cx}" cy="{cy}"/>
      <wp:effectExtent l="0" t="0" r="0" b="0"/>
      <wp:wrapNone/>
      <wp:docPr id="1" name="Background"/>
      <wp:cNvGraphicFramePr/>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <pic:pic>
            <pic:nvPicPr>
              <pic:cNvPr id="0" name="bg.png"/>
              <pic:cNvPicPr/>
            </pic:nvPicPr>
            <pic:blipFill>
              <a:blip r:embed="{r_id}"/>
              <a:stretch><a:fillRect/></a:stretch>
            </pic:blipFill>
            <pic:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </pic:spPr>
          </pic:pic>
        </a:graphicData>
      </a:graphic>
    </wp:anchor>
    '''
    drawing = inline.getparent()
    drawing.remove(inline)
    drawing.append(parse_xml(anchor_xml))

def set_cell_margins(cell, top=15, bottom=15, left=30, right=30):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'<w:tblBorders {nsdecls("w")}>'
                        '<w:top w:val="none"/><w:left w:val="none"/>'
                        '<w:bottom w:val="none"/><w:right w:val="none"/>'
                        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
                        '</w:tblBorders>')
    tblPr.append(borders)

def add_para(text="", size=8, bold=False, color=(0, 0, 0), align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=1):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.05
    if text:
        r = p.add_run(text)
        r.font.name = FONT_NAME
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = RGBColor(*color)
    return p

# ================= PAGE 1: FRONT SIDE =================
p_bg1 = add_para(space_after=0)
add_bg_image(p_bg1, "front_bg.png")

add_para("પટેલ હિતેષભાઈ મનુભાઈ", size=10.5, bold=True, color=(216, 59, 1), align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=1)
p_sub = add_para("(લેબર કોન્ટ્રાક્ટર)", size=7.5, bold=True, color=(27, 20, 100), align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)

# Thin blue line under subtitle
pPr = p_sub._p.get_or_add_pPr()
pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="4A89DC"/></w:pBdr>')
pPr.append(pBdr)

add_para("ઓળખ કાર્ડ", size=10, bold=True, color=(27, 20, 100), align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=4)

# Photo placeholder in a bordered 1x1 table for clean framing
photo_tbl = doc.add_table(rows=1, cols=1)
photo_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
cell = photo_tbl.cell(0, 0)
cell.width = Inches(0.95)
set_cell_margins(cell, top=20, bottom=20, left=20, right=20)
tcPr = cell._tc.get_or_add_tcPr()
tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="FFFFFF"/>'))
tcPr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}>'
                      '<w:top w:val="single" w:sz="12" w:color="054B91"/>'
                      '<w:left w:val="single" w:sz="12" w:color="054B91"/>'
                      '<w:bottom w:val="single" w:sz="12" w:color="054B91"/>'
                      '<w:right w:val="single" w:sz="12" w:color="054B91"/>'
                      '</w:tcBorders>'))
p_img = cell.paragraphs[0]
p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_img.paragraph_format.space_before = Pt(0)
p_img.paragraph_format.space_after = Pt(0)
p_img.add_run().add_picture("photo_placeholder.png", width=Inches(0.88), height=Inches(1.00))

# Spacer
add_para(space_before=4, space_after=2)

# Member Details Table
details_front = [
    ("નામ", ": હરિસિંહ બાલુસિંહ મકવાણા"),
    ("હોદ્દો", ": કામદાર"),
    ("વિભાગ", ": પનીર વિભાગ"),
    ("સરનામું", ": બોરીયા, સાબરડેરી પાસે,\n  તા. હિંમતનગર, સા.કાં.")
]
tbl_f = doc.add_table(rows=len(details_front), cols=2)
tbl_f.alignment = WD_TABLE_ALIGNMENT.CENTER
remove_table_borders(tbl_f)

for i, (lbl, val) in enumerate(details_front):
    row = tbl_f.rows[i]
    c0, c1 = row.cells[0], row.cells[1]
    c0.width = Inches(0.52)
    c1.width = Inches(1.36)
    set_cell_margins(c0, top=15, bottom=15, left=10, right=10)
    set_cell_margins(c1, top=15, bottom=15, left=10, right=10)
    
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run(lbl)
    r0.font.name = FONT_NAME
    r0.font.size = Pt(7.5)
    r0.font.bold = True
    
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.05
    r1 = p1.add_run(val)
    r1.font.name = FONT_NAME
    r1.font.size = Pt(7.5)
    r1.font.bold = True

# ================= PAGE 2: BACK SIDE =================
doc.add_page_break()

p_bg2 = add_para(space_after=0)
add_bg_image(p_bg2, "back_bg.png")

# Top fields
details_back = [
    ("જન્મ તા.", ":  00-00-1976"),
    ("મો. નં.", ":  8200397306")
]
tbl_b = doc.add_table(rows=2, cols=2)
tbl_b.alignment = WD_TABLE_ALIGNMENT.CENTER
remove_table_borders(tbl_b)

for i, (lbl, val) in enumerate(details_back):
    row = tbl_b.rows[i]
    c0, c1 = row.cells[0], row.cells[1]
    c0.width = Inches(0.62)
    c1.width = Inches(1.26)
    set_cell_margins(c0, top=20, bottom=20, left=10, right=10)
    set_cell_margins(c1, top=20, bottom=20, left=10, right=10)
    
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run(lbl)
    r0.font.name = FONT_NAME
    r0.font.size = Pt(8)
    r0.font.bold = True
    
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run(val)
    r1.font.name = FONT_NAME
    r1.font.size = Pt(8)
    r1.font.bold = True

add_para("કોન્ટ્રાક્ટરની સહી ........................................", size=7, bold=False, space_before=6, space_after=5)

# ":: નિયમો ::" Pill Header
pill_tbl = doc.add_table(rows=1, cols=1)
pill_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
p_cell = pill_tbl.cell(0, 0)
p_cell.width = Inches(0.95)
set_cell_margins(p_cell, top=25, bottom=25, left=40, right=40)
p_cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="2E3192"/>'))
pp = p_cell.paragraphs[0]
pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
pp.paragraph_format.space_before = Pt(0)
pp.paragraph_format.space_after = Pt(0)
pr = pp.add_run(":: નિયમો ::")
pr.font.name = FONT_NAME
pr.font.size = Pt(9)
pr.font.bold = True
pr.font.color.rgb = RGBColor(255, 255, 255)

add_para(space_before=2, space_after=1)

# Rules list
rules = [
    "૧. કામ ઉપર દાખલ થતાં દરેક કામદારભાઈએ ઓળખકાર્ડ અવશ્ય સાથે રાખવું.",
    "૨. કોન્ટ્રાક્ટનો અંત આવેથી ઓળખકાર્ડ રદ બાતલ ગણાશે.",
    "૩. આ ઓળખકાર્ડનો ઉપયોગ માત્ર ને માત્ર કામદાર ના ઓળખ પુરતો જ છે. તેનો બીજો ઉપયોગ કે તબદીલ ટ્રાન્સફર થઈ શકશે નહીં.",
    "૪. મસાલા, ગુટખા તથા મોબાઈલ લઈને કામ પર આવવું નહીં.",
    "૫. ઉપરોક્ત ગુન્હામાં પકડાશો તો સંઘ જે શિક્ષાત્મક પગલાં લેશે તે મંજુર રાખવાના રહેશે.",
    "૬. કામ ઉપર આવનાર કામદારે બાલ,દાઢી, નખ કાપીને આવવાનું રહેશે."
]

for rule in rules:
    p_r = add_para(rule, size=6.5, bold=True, color=(20, 20, 20), space_before=0, space_after=2)
    p_r.paragraph_format.line_spacing = 1.08

output_filename = "ID_Card_Template.docx"
doc.save(output_filename)
print(f"Saved {output_filename} successfully.")