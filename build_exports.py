#!/usr/bin/env python3
"""Build current PDF and Word downloads. Main slides are preserved from the supplied PDF."""
from __future__ import annotations
import html, json, re, tempfile
from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import arabic_reshaper
from bidi.algorithm import get_display

ROOT=Path(__file__).resolve().parents[1]
ASSETS=ROOT/'assets'
HTML=(ROOT/'index.html').read_text(encoding='utf-8')
MARK=re.compile(r'\[\[(amber|blue|green|violet|rose|red|teal)\|([\s\S]*?)\]\]')
COLORS={'amber':'E69A00','blue':'0070C0','green':'00A550','violet':'7030A0','rose':'C2185B','red':'FF0000','teal':'0E7C86'}

def get_recap():
    m=re.search(r'window\.recapScenes=(\[.*?\]);\s*\(function',HTML,re.S)
    if not m: raise RuntimeError('Could not find recap data in index.html')
    return json.loads(m.group(1))
RECAP=get_recap()
MAIN_PDF=ASSETS/'main-presentation.pdf'
SLIDES=sorted((ASSETS/'main-slides').glob('slide-*.png'))

# Word helpers
def set_rtl(paragraph,rtl=False):
    pPr=paragraph._p.get_or_add_pPr();bidi=OxmlElement('w:bidi');bidi.set(qn('w:val'),'1' if rtl else '0');pPr.append(bidi)
    paragraph.alignment=WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT

def set_font(run,size=9,bold=False,color='333333',rtl=False):
    run.font.name='DejaVu Sans';run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'DejaVu Sans')
    run.font.size=Pt(size);run.bold=bold;run.font.color.rgb=RGBColor.from_string(color)
    if rtl:
        rPr=run._element.get_or_add_rPr();tag=OxmlElement('w:rtl');tag.set(qn('w:val'),'1');rPr.append(tag)

def add_colored_runs(paragraph,text,rtl=False,size=9):
    pos=0
    for m in MARK.finditer(text):
        if m.start()>pos:
            r=paragraph.add_run(text[pos:m.start()]);set_font(r,size,rtl=rtl)
        r=paragraph.add_run(m.group(2));set_font(r,size,True,COLORS[m.group(1)],rtl)
        pos=m.end()
    if pos<len(text):
        r=paragraph.add_run(text[pos:]);set_font(r,size,rtl=rtl)
    set_rtl(paragraph,rtl)

def shade(cell,color):
    shd=OxmlElement('w:shd');shd.set(qn('w:fill'),color);cell._tc.get_or_add_tcPr().append(shd)

def add_recap_docx(doc,items):
    doc.add_heading('آنچه گذشت · مرور ارائه‌ی پیشین',level=1)
    for i,x in enumerate(items):
        p=doc.add_paragraph();p.paragraph_format.space_after=Pt(5)
        r=p.add_run(f"{i+1:02d} · {x['tag']}");set_font(r,9,True,'6558A5')
        table=doc.add_table(rows=1,cols=2);table.alignment=WD_TABLE_ALIGNMENT.CENTER;table.autofit=False
        table.columns[0].width=Inches(3.25);table.columns[1].width=Inches(3.25)
        en,fa=table.rows[0].cells
        for c in (en,fa):c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.TOP
        shade(en,'F5F3FA');shade(fa,'FBF2EC')
        p=en.paragraphs[0];r=p.add_run(x['enTitle']);set_font(r,11,True,'252B38')
        p=en.add_paragraph();p.paragraph_format.space_after=Pt(5);add_colored_runs(p,x['en'])
        p=en.add_paragraph();p.paragraph_format.space_before=Pt(4);add_colored_runs(p,x['keyEn'],size=8)
        p=fa.paragraphs[0];r=p.add_run(x['faTitle']);set_font(r,11,True,'252B38',True);set_rtl(p,True)
        p=fa.add_paragraph();p.paragraph_format.space_after=Pt(5);add_colored_runs(p,x['fa'],True)
        p=fa.add_paragraph();p.paragraph_format.space_before=Pt(4);add_colored_runs(p,x['keyFa'],True,8)
        if i<len(items)-1:doc.add_page_break()

def build_docx():
    if not SLIDES:raise RuntimeError('Source slide images are missing; run tools/render_source_slides.py')
    doc=Document();sec=doc.sections[0]
    sec.orientation=1  # landscape
    sec.page_width=Inches(11.69);sec.page_height=Inches(8.27)
    sec.top_margin=Inches(.30);sec.bottom_margin=Inches(.30);sec.left_margin=Inches(.35);sec.right_margin=Inches(.35)
    for i,img in enumerate(SLIDES):
        p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0)
        p.add_run().add_picture(str(img),width=Inches(10.9))
        if i<len(SLIDES)-1:doc.add_page_break()
    doc.add_page_break()
    p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run('ارائه‌دهندگان');set_font(r,20,True,'6558A5',True);set_rtl(p,True)
    for name in ('امیررضا واحدی','ماهان جهانگرد','محمدمهدی اکرمی'):
        p=doc.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(name);set_font(r,18,True,'252B38',True);set_rtl(p,True)
    sec=doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation=0;sec.page_width=Inches(8.27);sec.page_height=Inches(11.69)
    sec.top_margin=Inches(.55);sec.bottom_margin=Inches(.55);sec.left_margin=Inches(.65);sec.right_margin=Inches(.65)
    normal=doc.styles['Normal'];normal.font.name='DejaVu Sans';normal.font.size=Pt(9)
    add_recap_docx(doc,RECAP)
    doc.save(ASSETS/'presentation.docx')

def shape_fa(text):return get_display(arabic_reshaper.reshape(text))
def rich_text(text,rtl=False):
    out=[];pos=0
    for m in MARK.finditer(text):
        if m.start()>pos:out.append((text[pos:m.start()],None))
        out.append((m.group(2),COLORS[m.group(1)]));pos=m.end()
    if pos<len(text):out.append((text[pos:],None))
    if rtl:out.reverse()
    result=[]
    for chunk,color in out:
        chunk=shape_fa(chunk) if rtl else chunk
        chunk=html.escape(chunk).replace('\n','<br/>')
        result.append(f'<font color="#{color}"><b>{chunk}</b></font>' if color else chunk)
    return ''.join(result)

def build_recap_pdf(path):
    font='/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf';bold='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
    if not Path(font).exists():raise FileNotFoundError('Install fonts-dejavu-core before making PDF exports')
    if 'DejaVu' not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont('DejaVu',font));pdfmetrics.registerFont(TTFont('DejaVu-Bold',bold))
    pagesize=landscape(A4);w,h=pagesize
    doc=SimpleDocTemplate(str(path),pagesize=pagesize,rightMargin=13*mm,leftMargin=13*mm,topMargin=13*mm,bottomMargin=13*mm,title='What Came Before — Bilingual Recap')
    styles={
      'label':ParagraphStyle('label',fontName='DejaVu-Bold',fontSize=8,leading=11,textColor=colors.HexColor('#6558A5')),
      'titleEn':ParagraphStyle('titleEn',fontName='DejaVu-Bold',fontSize=13,leading=17,textColor=colors.HexColor('#252B38'),alignment=TA_LEFT,spaceAfter=5),
      'titleFa':ParagraphStyle('titleFa',fontName='DejaVu-Bold',fontSize=13,leading=18,textColor=colors.HexColor('#252B38'),alignment=TA_RIGHT,spaceAfter=5),
      'bodyEn':ParagraphStyle('bodyEn',fontName='DejaVu',fontSize=9,leading=14,textColor=colors.HexColor('#3F4552'),alignment=TA_LEFT),
      'bodyFa':ParagraphStyle('bodyFa',fontName='DejaVu',fontSize=9,leading=15,textColor=colors.HexColor('#3F4552'),alignment=TA_RIGHT),
      'keyEn':ParagraphStyle('keyEn',fontName='DejaVu-Bold',fontSize=8,leading=11,textColor=colors.HexColor('#6558A5'),alignment=TA_LEFT,spaceBefore=7),
      'keyFa':ParagraphStyle('keyFa',fontName='DejaVu-Bold',fontSize=8,leading=12,textColor=colors.HexColor('#C2185B'),alignment=TA_RIGHT,spaceBefore=7),
    }
    story=[]
    for i,x in enumerate(RECAP):
        story.extend([Paragraph(f"{i+1:02d} / {len(RECAP)} · {html.escape(x['tag'])} · WHAT CAME BEFORE",styles['label']),Spacer(1,4*mm)])
        en=[Paragraph(html.escape(x['enTitle']),styles['titleEn']),Paragraph(rich_text(x['en']),styles['bodyEn']),Paragraph(rich_text(x['keyEn']),styles['keyEn'])]
        fa=[Paragraph(rich_text(x['faTitle'],True),styles['titleFa']),Paragraph(rich_text(x['fa'],True),styles['bodyFa']),Paragraph(rich_text(x['keyFa'],True),styles['keyFa'])]
        table=Table([[en,fa]],colWidths=[(w-26*mm-8*mm)/2]*2,hAlign='LEFT')
        table.setStyle(TableStyle([('BACKGROUND',(0,0),(0,0),colors.HexColor('#F5F3FA')),('BACKGROUND',(1,0),(1,0),colors.HexColor('#FBF2EC')),('BOX',(0,0),(-1,-1),.5,colors.HexColor('#E6DFD4')),('INNERGRID',(0,0),(-1,-1),.6,colors.HexColor('#E6DFD4')),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),10),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10)]))
        story.append(table)
        if i<len(RECAP)-1:story.append(PageBreak())
    doc.build(story)

def build_presenters_pdf(path):
    font='/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf';bold='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
    if 'DejaVu' not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont('DejaVu',font));pdfmetrics.registerFont(TTFont('DejaVu-Bold',bold))
    page=landscape(A4);doc=SimpleDocTemplate(str(path),pagesize=page,rightMargin=20*mm,leftMargin=20*mm,topMargin=20*mm,bottomMargin=20*mm)
    title=ParagraphStyle('presenterTitle',fontName='DejaVu-Bold',fontSize=23,leading=30,alignment=TA_RIGHT,textColor=colors.HexColor('#6558A5'),spaceAfter=14)
    name=ParagraphStyle('presenterName',fontName='DejaVu-Bold',fontSize=18,leading=28,alignment=TA_RIGHT,textColor=colors.HexColor('#252B38'),spaceAfter=9)
    story=[Spacer(1,45*mm),Paragraph(rich_text('ارائه‌دهندگان',True),title)]
    story.extend(Paragraph(rich_text(x,True),name) for x in ('امیررضا واحدی','ماهان جهانگرد','محمدمهدی اکرمی'))
    doc.build(story)

def build_pdf():
    if not MAIN_PDF.exists():raise FileNotFoundError('assets/main-presentation.pdf is required')
    with tempfile.TemporaryDirectory() as td:
        recap_path=Path(td)/'recap.pdf';presenters_path=Path(td)/'presenters.pdf'
        build_recap_pdf(recap_path);build_presenters_pdf(presenters_path)
        writer=PdfWriter()
        for page in PdfReader(str(MAIN_PDF)).pages:writer.add_page(page)
        for page in PdfReader(str(presenters_path)).pages:writer.add_page(page)
        for page in PdfReader(str(recap_path)).pages:writer.add_page(page)
        writer.add_metadata({'/Title':'Ethics in Mathematics — Main Slides and Bilingual Recap'})
        with (ASSETS/'presentation.pdf').open('wb') as f:writer.write(f)

if __name__=='__main__':
    ASSETS.mkdir(exist_ok=True)
    build_docx();build_pdf()
    print('Built exact source-slide PDF/Word plus generated recap.')
    print('Original main slides:',len(SLIDES),'Recap scenes:',len(RECAP))
