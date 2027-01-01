import sys,os
from docx import Document
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import *
from docx.enum.table import *
from docx.enum.section import *
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn,nsdecls
from PIL import Image,ImageDraw
O=sys.argv[1]
im=Image.new('RGB',(600,300),'#1f6f8b');d=ImageDraw.Draw(im);d.ellipse((150,40,450,260),fill='#ffcc00');d.rectangle((20,20,120,120),fill='#d33');im.save(O+'/img.png')
LOR='Zamawiający zobowiązuje się do odebrania przedmiotu umowy w terminie siedmiu dni od daty zawiadomienia o gotowości, a w razie zwłoki Wykonawca może naliczyć opłatę za przechowanie zgodnie z cennikiem obowiązującym w dniu zawarcia umowy. '
def shade(c,f):
    c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{f}"/>'))
def fld(p,code,txt='1'):
    for t,v in(('begin',None),('i',code),('separate',None),('t',txt),('end',None)):
        r=p.add_run()
        if t=='i':
            e=OxmlElement('w:instrText');e.set(qn('xml:space'),'preserve');e.text=v;r._r.append(e)
        elif t=='t': r.text=v
        else:
            e=OxmlElement('w:fldChar');e.set(qn('w:fldCharType'),t);r._r.append(e)
def base(font='Calibri',size=11):
    d=Document();d.styles['Normal'].font.name=font;d.styles['Normal'].font.size=Pt(size)
    d.styles['Normal'].element.rPr.rFonts.set(qn('w:eastAsia'),font)
    s=d.sections[0];s.page_width=Cm(21);s.page_height=Cm(29.7);s.left_margin=s.right_margin=s.top_margin=s.bottom_margin=Cm(2.5)
    return d
# 1 pismo urzędowe
d=base('Times New Roman',12)
p=d.add_paragraph('Kraków, dnia 3 grudnia 2026 r.');p.alignment=2
d.add_paragraph('Jan Kowalski\nul. Długa 15/4\n31-147 Kraków\ntel. 600 100 200')
p=d.add_paragraph();r=p.add_run('Urząd Miasta Krakowa');r.bold=True;p.paragraph_format.left_indent=Cm(9);p.add_run('\nWydział Architektury\nRynek Podgórski 1')
p=d.add_paragraph();p.alignment=1;p.paragraph_format.space_before=Pt(24);p.paragraph_format.space_after=Pt(18);r=p.add_run('WNIOSEK O WYDANIE ZAŚWIADCZENIA');r.bold=True;r.font.size=Pt(14)
for i in range(3):
    p=d.add_paragraph(LOR*2);p.alignment=3;p.paragraph_format.first_line_indent=Cm(1.25);p.paragraph_format.line_spacing=1.5
p=d.add_paragraph('Załączniki:');p.runs[0].underline=True
for t in('kopia dowodu wpłaty','pełnomocnictwo','mapa do celów projektowych'):d.add_paragraph(t,style='List Number')
p=d.add_paragraph();p.paragraph_format.tab_stops.add_tab_stop(Cm(12),WD_TAB_ALIGNMENT.CENTER);p.paragraph_format.space_before=Pt(40)
p.add_run('\t........................................\n\t');r=p.add_run('(czytelny podpis)');r.italic=True;r.font.size=Pt(9)
d.save(O+'/01_pismo.docx')
# 2 umowa: numeracja wielopoziomowa
d=base('Arial',10)
np=d.part.numbering_part.element
ab=parse_xml(f'''<w:abstractNum {nsdecls("w")} w:abstractNumId="90"><w:multiLevelType w:val="multilevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="§ %1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr><w:rPr><w:b/></w:rPr></w:lvl>
<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1134" w:hanging="567"/></w:pPr></w:lvl>
<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%3)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1701" w:hanging="567"/></w:pPr></w:lvl></w:abstractNum>''')
np.insert(0,ab);np.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="90"><w:abstractNumId w:val="90"/></w:num>'))
def num(p,l):
    pr=p._p.get_or_add_pPr();pr.append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{l}"/><w:numId w:val="90"/></w:numPr>'))
p=d.add_paragraph();p.alignment=1;r=p.add_run('UMOWA O DZIEŁO NR 12/2026');r.bold=True;r.font.size=Pt(16)
for s in('Przedmiot umowy','Terminy','Wynagrodzenie','Kary umowne','Postanowienia końcowe'):
    p=d.add_paragraph();num(p,0);p.add_run(s).bold=True;p.paragraph_format.keep_with_next=True;p.paragraph_format.space_before=Pt(12)
    for k in range(2):
        p=d.add_paragraph(LOR);num(p,1);p.alignment=3
        for a in('projekt wykonawczy,','dokumentacja powykonawcza,','protokół odbioru.'):
            p=d.add_paragraph(a);num(p,2);p.paragraph_format.space_after=Pt(0)
t=d.add_table(1,2);t.alignment=1
for c,x in zip(t.rows[0].cells,('ZAMAWIAJĄCY','WYKONAWCA')):
    c.text='\n\n....................................\n'+x
    for p in c.paragraphs:p.alignment=1
f=d.sections[0].footer.paragraphs[0];f.alignment=1;f.add_run('Strona ');fld(f,' PAGE ');f.add_run(' z ');fld(f,' NUMPAGES ','3')
d.sections[0].header.paragraphs[0].text='Umowa nr 12/2026\t\tPoufne'
d.save(O+'/02_umowa.docx')
# 3 CV
d=base('Calibri',10.5);s=d.sections[0];s.left_margin=s.right_margin=Cm(1.5);s.top_margin=s.bottom_margin=Cm(1.5)
t=d.add_table(1,2);t.autofit=False
a,b=t.rows[0].cells;a.width=Cm(6);b.width=Cm(12);shade(a,'1F3864')
a.paragraphs[0].add_run().add_picture(O+'/img.png',width=Cm(4));a.paragraphs[0].alignment=1
for h,l in(('KONTAKT',['tel. 600 100 200','anna@example.com','Kraków']),('JĘZYKI',['angielski C1','niemiecki B1']),('UMIEJĘTNOŚCI',['Excel','prawo jazdy B'])):
    p=a.add_paragraph();r=p.add_run(h);r.bold=True;r.font.color.rgb=RGBColor(255,255,255);r.font.size=Pt(12);p.paragraph_format.space_before=Pt(14)
    for x in l:
        p=a.add_paragraph();r=p.add_run(x);r.font.color.rgb=RGBColor(0xdd,0xe6,0xf5);p.paragraph_format.space_after=Pt(2)
r=b.paragraphs[0].add_run('Anna Nowak');r.font.size=Pt(28);r.font.color.rgb=RGBColor(0x1f,0x38,0x64)
b.add_paragraph('Specjalistka ds. księgowości').runs[0].italic=True
for h in('DOŚWIADCZENIE','WYKSZTAŁCENIE'):
    p=b.add_paragraph();r=p.add_run(h);r.bold=True;r.font.size=Pt(13)
    p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="1" w:color="1F3864"/></w:pBdr>'))
    for y in('2020–2026','2016–2020'):
        p=b.add_paragraph();p.add_run(y+'\t').bold=True;p.add_run('Firma Handlowa XYZ sp. z o.o.');p.paragraph_format.tab_stops.add_tab_stop(Cm(3))
        for z in('prowadzenie ksiąg rachunkowych','rozliczanie podatku VAT i CIT'):b.add_paragraph(z,style='List Bullet')
d.save(O+'/03_cv.docx')
# 4 raport
d=base();d.add_heading('Raport roczny 2026',0)
p=d.add_paragraph('Spis treści',style='TOC Heading' if 'TOC Heading' in [s.name for s in d.styles] else None)
for n,(t,l) in enumerate((('1. Wprowadzenie',1),('1.1. Zakres',2),('2. Wyniki',1),('3. Wnioski',1))):
    p=d.add_paragraph();p.paragraph_format.tab_stops.add_tab_stop(Cm(16),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS);p.paragraph_format.left_indent=Cm(.5*(l-1));p.add_run(t+'\t'+str(n+2))
d.add_page_break()
d.add_heading('1. Wprowadzenie',1);d.add_paragraph(LOR*3);d.add_heading('1.1. Zakres',2);p=d.add_paragraph(LOR)
r=p.add_run('wyróżnienie');r.font.highlight_color=7;p.add_run(' H');r=p.add_run('2');r.font.subscript=True;p.add_run('O, m');r=p.add_run('2');r.font.superscript=True
d.add_paragraph('Cytat wyróżniony w ramce.',style='Intense Quote')
d.add_heading('2. Wyniki',1)
t=d.add_table(5,4,style='Light Grid Accent 1')
for i in range(5):
    for j in range(4):t.cell(i,j).text=('Kwartał','Przychód','Koszt','Zysk')[j] if i==0 else (f'Q{i}' if j==0 else f'{i*j*1250} zł')
    for j in(1,2,3):t.cell(i,j).paragraphs[0].alignment=2
p=d.add_paragraph('Tabela 1. Wyniki kwartalne',style='Caption')
p=d.add_paragraph();p.alignment=1;p.add_run().add_picture(O+'/img.png',width=Cm(9));d.add_paragraph('Rysunek 1. Logo',style='Caption').alignment=1
d.add_heading('3. Wnioski',1)
for x in('Wzrost sprzedaży','Spadek kosztów'):
    d.add_paragraph(x,style='List Bullet');d.add_paragraph('szczegół poziomu drugiego',style='List Bullet 2')
for x in range(4):d.add_paragraph(f'Krok {x+1}',style='List Number')
s=d.add_section(WD_SECTION.NEW_PAGE);s.orientation=1;s.page_width,s.page_height=Cm(29.7),Cm(21)
d.add_heading('Załącznik poziomy',1);t=d.add_table(4,8,style='Table Grid')
for i in range(4):
    for j in range(8):t.cell(i,j).text=f'{i},{j}'
d.sections[0].header.paragraphs[0].text='Raport 2026';f=d.sections[0].footer.paragraphs[0];f.alignment=2;fld(f,' PAGE ')
d.save(O+'/04_raport.docx')
# 5 protokół: scalone komórki, szerokości, wysokości
d=base('Calibri',10);p=d.add_paragraph();p.alignment=1;r=p.add_run('PROTOKÓŁ PRZYJĘCIA DO SERWISU');r.bold=True;r.font.size=Pt(15)
t=d.add_table(8,4,style='Table Grid');t.autofit=False
W=(4,5,3,4)
for row in t.rows:
    for c,w in zip(row.cells,W):c.width=Cm(w)
g=t.cell
m=g(0,0).merge(g(0,3));m.text='Dane klienta';shade(m,'D9E2F3');m.paragraphs[0].alignment=1;m.paragraphs[0].runs[0].bold=True
for i,(x,y) in enumerate((('Imię i nazwisko','Telefon'),('Adres','E-mail')),1):g(i,0).text=x;g(i,2).text=y
m=g(3,0).merge(g(3,3));m.text='Sprzęt';shade(m,'D9E2F3')
m=g(4,0).merge(g(6,0));m.text='Opis usterki';m.vertical_alignment=1
m=g(4,1).merge(g(6,3));m.text='Komputer nie uruchamia się.';t.rows[5].height=Cm(2);t.rows[5].height_rule=2
g(7,0).text='Cena';m=g(7,1).merge(g(7,3));m.text='250,00 zł';m.paragraphs[0].alignment=2
d.add_paragraph()
p=d.add_paragraph('☐ zasilacz   ☐ torba   ☒ bateria');p=d.add_paragraph(LOR);p.runs[0].font.size=Pt(8)
d.save(O+'/05_protokol.docx')
# 6 gazetka: kolumny
d=base('Georgia',11);d.add_heading('Gazetka szkolna',0);s=d.add_section(WD_SECTION.CONTINUOUS)
s._sectPr.append(parse_xml(f'<w:cols {nsdecls("w")} w:num="2" w:space="708" w:sep="1"/>')) if s._sectPr.find(qn('w:cols')) is None else [s._sectPr.find(qn('w:cols')).set(qn('w:'+k),v) for k,v in(('num','2'),('space','708'),('sep','1'))]
for i in range(4):
    d.add_heading(f'Artykuł {i+1}',2);p=d.add_paragraph(LOR*2);p.alignment=3
    if i==1:d.add_paragraph().add_run().add_picture(O+'/img.png',width=Cm(6))
s=d.add_section(WD_SECTION.CONTINUOUS);c=s._sectPr.find(qn('w:cols'));[c.attrib.pop(k) for k in list(c.attrib)]
d.add_paragraph('Stopka redakcyjna na całą szerokość.').alignment=1
d.save(O+'/06_gazetka.docx')
# 7 menu / tabulatory, odstępy, obramowania akapitu
d=base('Cambria',12)
s=d.sections[0];s._sectPr.append(parse_xml(f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'+''.join(f'<w:{x} w:val="double" w:sz="6" w:space="24" w:color="C00000"/>' for x in('top','left','bottom','right'))+'</w:pgBorders>'))
p=d.add_paragraph();p.alignment=1;r=p.add_run('Menu');r.font.size=Pt(36);r.font.color.rgb=RGBColor(0xc0,0,0);r.font.small_caps=True
for h in('Zupy','Dania główne','Desery'):
    p=d.add_paragraph();r=p.add_run(h);r.bold=True;r.font.size=Pt(16);r.font.all_caps=True
    p._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="FCE4D6"/>'))
    for i in range(4):
        p=d.add_paragraph(f'Pozycja {i+1}\t{12+i},00 zł');p.paragraph_format.tab_stops.add_tab_stop(Cm(16),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS);p.paragraph_format.space_after=Pt(3)
p=d.add_paragraph('Alergeny: ');r=p.add_run('gluten');r.font.strike=True
p.paragraph_format.line_spacing=Pt(30)
p=d.add_paragraph();r=p.add_run('ROZSTRZELONY');r._r.get_or_add_rPr().append(parse_xml(f'<w:spacing {nsdecls("w")} w:val="80"/>'))
d.save(O+'/07_menu.docx')
