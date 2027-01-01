import sys
from pptx import Presentation
from pptx.util import Cm,Pt,Emu
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR,MSO_AUTO_SIZE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
O=sys.argv[1];IMG=sys.argv[2]
LOR='Sprzedaż w czwartym kwartale wzrosła o dwanaście procent dzięki nowym klientom i większym zamówieniom.'
def new(w=33.867,h=19.05):
    p=Presentation();p.slide_width=Cm(w);p.slide_height=Cm(h);return p
# 1 układy wbudowane, listy
p=new(25.4,19.05);s=p.slides.add_slide(p.slide_layouts[0]);s.shapes.title.text='Plan na rok 2027';s.placeholders[1].text='Spotkanie zespołu\n4 stycznia'
s=p.slides.add_slide(p.slide_layouts[1]);s.shapes.title.text='Cele';tf=s.placeholders[1].text_frame;tf.text='Więcej klientów'
for t,l in(('serwis komputerów',1),('sprzedaż',1),('używany sprzęt',2),('Niższe koszty',0),(LOR,0)):
    q=tf.add_paragraph();q.text=t;q.level=l
s=p.slides.add_slide(p.slide_layouts[3]);s.shapes.title.text='Dwie kolumny';s.placeholders[1].text=LOR;s.placeholders[2].text='Punkt A\nPunkt B\nPunkt C'
s=p.slides.add_slide(p.slide_layouts[4]);s.shapes.title.text='Porównanie';s.placeholders[1].text='Przed';s.placeholders[2].text='a\nb';s.placeholders[3].text='Po';s.placeholders[4].text='c\nd'
s=p.slides.add_slide(p.slide_layouts[8]);s.shapes.title.text='Zdjęcie z podpisem';s.placeholders[1].insert_picture(IMG);s.placeholders[2].text=LOR
p.save(O+'/01_uklady.pptx')
# 2 kształty
p=new();s=p.slides.add_slide(p.slide_layouts[6])
sh=[MSO_SHAPE.RECTANGLE,MSO_SHAPE.ROUNDED_RECTANGLE,MSO_SHAPE.OVAL,MSO_SHAPE.ISOSCELES_TRIANGLE,MSO_SHAPE.DIAMOND,MSO_SHAPE.PENTAGON,MSO_SHAPE.CHEVRON,MSO_SHAPE.RIGHT_ARROW,MSO_SHAPE.LEFT_RIGHT_ARROW,MSO_SHAPE.STAR_5_POINT,MSO_SHAPE.CLOUD,MSO_SHAPE.HEART,MSO_SHAPE.CAN,MSO_SHAPE.CUBE,MSO_SHAPE.RECTANGULAR_CALLOUT,MSO_SHAPE.OVAL_CALLOUT,MSO_SHAPE.CROSS,MSO_SHAPE.DONUT]
for i,x in enumerate(sh):
    a=s.shapes.add_shape(x,Cm(1+5.4*(i%6)),Cm(1+6*(i//6)),Cm(4.6),Cm(4.4));a.text_frame.text=f'{i+1}'
    if i%3==1:a.fill.solid();a.fill.fore_color.rgb=RGBColor(0xff,0xc0,0);a.line.color.rgb=RGBColor(0x80,0,0);a.line.width=Pt(3)
    if i%3==2:a.fill.background();a.text_frame.paragraphs[0].runs[0].font.color.rgb=RGBColor(0,0,0);a.line.dash_style=4
    if i==3:a.rotation=20
s=p.slides.add_slide(p.slide_layouts[6])
a=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Cm(2),Cm(2),Cm(10),Cm(6));a.fill.gradient();a.shadow.inherit=False
c=s.shapes.add_connector(MSO_CONNECTOR.ELBOW,Cm(12),Cm(5),Cm(20),Cm(12));c.line.width=Pt(3)
c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Cm(12),Cm(3),Cm(20),Cm(2));c.line.width=Pt(2);c.line._get_or_add_ln().append(parse_xml('<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="triangle"/>'))
g=s.shapes.add_group_shape()
for k in range(3):
    a=g.shapes.add_shape(MSO_SHAPE.OVAL,Cm(20+3*k),Cm(11),Cm(2.5),Cm(2.5));a.text_frame.text=str(k)
t=s.shapes.add_textbox(Cm(2),Cm(10),Cm(9),Cm(6));tf=t.text_frame;tf.word_wrap=True
for al,tx in((1,'Do lewej'),(2,'Do środka'),(3,'Do prawej'),(4,LOR)):
    q=tf.add_paragraph();q.text=tx;q.alignment=al;q.font.size=Pt(14+2*al);q.font.bold=al==2;q.font.italic=al==3
q=tf.paragraphs[0];r=q.add_run();r.text='Kolor ';r.font.color.rgb=RGBColor(0xc0,0,0);r=q.add_run();r.text='i podkreślenie';r.font.underline=True;r.font.name='Georgia'
t=s.shapes.add_textbox(Cm(22),Cm(2),Cm(9),Cm(6));t.fill.solid();t.fill.fore_color.theme_color=MSO_THEME_COLOR.ACCENT_3;t.text_frame.text='Na dole';t.text_frame.vertical_anchor=MSO_ANCHOR.BOTTOM
p.save(O+'/02_ksztalty.pptx')
# 3 tabela i wykresy
p=new();s=p.slides.add_slide(p.slide_layouts[5]);s.shapes.title.text='Tabela'
t=s.shapes.add_table(5,4,Cm(3),Cm(5),Cm(28),Cm(9)).table
for i in range(5):
    for j in range(4):t.cell(i,j).text=('Produkt','Styczeń','Luty','Marzec')[j] if i==0 else ('Laptopy','Drukarki','Telefony','Razem')[i-1] if j==0 else str(i*j*120)
t.cell(4,1).merge(t.cell(4,3));t.columns[0].width=Cm(10);t.cell(2,2).fill.solid();t.cell(2,2).fill.fore_color.rgb=RGBColor(0xff,0xee,0x99)
for ct in(XL_CHART_TYPE.COLUMN_CLUSTERED,XL_CHART_TYPE.LINE_MARKERS,XL_CHART_TYPE.PIE,XL_CHART_TYPE.BAR_STACKED,XL_CHART_TYPE.DOUGHNUT,XL_CHART_TYPE.AREA):
    s=p.slides.add_slide(p.slide_layouts[5]);s.shapes.title.text='Wykres '+str(ct).split('.')[-1].split(' ')[0].lower()
    d=CategoryChartData();d.categories=['Q1','Q2','Q3','Q4'];d.add_series('Przychód',(12,19,15,24))
    if ct not in(XL_CHART_TYPE.PIE,XL_CHART_TYPE.DOUGHNUT):d.add_series('Koszt',(8,11,9,13))
    c=s.shapes.add_chart(ct,Cm(4),Cm(4.5),Cm(26),Cm(13),d).chart;c.has_legend=True;c.legend.position=XL_LEGEND_POSITION.BOTTOM;c.legend.include_in_layout=False
    c.plots[0].has_data_labels=ct in(XL_CHART_TYPE.PIE,XL_CHART_TYPE.COLUMN_CLUSTERED)
p.save(O+'/03_tabela_wykresy.pptx')
# 4 tło, obraz przycięty, numeracja, notatki, stopki
p=new();s=p.slides.add_slide(p.slide_layouts[6]);s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor(0x1f,0x38,0x64)
t=s.shapes.add_textbox(Cm(3),Cm(6),Cm(28),Cm(5));t.text_frame.text='Oferta serwisu';r=t.text_frame.paragraphs[0].runs[0];r.font.size=Pt(60);r.font.bold=True;r.font.color.rgb=RGBColor(255,255,255);t.text_frame.paragraphs[0].alignment=2
s=p.slides.add_slide(p.slide_layouts[6]);a=s.shapes.add_picture(IMG,Cm(2),Cm(2),Cm(12),Cm(8));a.crop_left=.25;a.crop_right=.1
a=s.shapes.add_picture(IMG,Cm(18),Cm(3),Cm(10));a.rotation=12
t=s.shapes.add_textbox(Cm(2),Cm(11),Cm(14),Cm(7));tf=t.text_frame;tf.word_wrap=True
for i,x in enumerate(('pierwszy krok','drugi krok, dłuższy opis, który na pewno zawinie się do następnego wiersza','trzeci krok')):
    q=tf.paragraphs[0] if i==0 else tf.add_paragraph();q.text=x;pp=q._p.get_or_add_pPr();pp.set('marL','457200');pp.set('indent','-457200');pp.append(parse_xml('<a:buFont xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="+mj-lt"/>'));pp.append(parse_xml('<a:buAutoNum xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="arabicPeriod"/>'))
    q.line_spacing=1.2;q.space_after=Pt(6)
t=s.shapes.add_textbox(Cm(18),Cm(11),Cm(12),Cm(5));tf=t.text_frame;tf.word_wrap=True;tf.auto_size=MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE;tf.text=LOR*3
t.text_frame._txBody.find(qn('a:bodyPr')).find(qn('a:normAutofit')).set('fontScale','62500')
s.notes_slide.notes_text_frame.text='Notatka prelegenta'
p.save(O+'/04_tlo_obrazy.pptx')
