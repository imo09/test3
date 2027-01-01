# Crea i documenti Word di prova, con dati inventati: python3 prova/genera-documento.py CARTELLA   (serve python-docx)
import docx, io, sys, struct, zlib
from docx.shared import Pt, Cm, RGBColor
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
def png():
    w=h=60; raw=b''.join(b'\0'+bytes([40,110,90])*w for _ in range(h))
    c=lambda t,d: struct.pack('>I',len(d))+t+d+struct.pack('>I',zlib.crc32(t+d))
    return b'\x89PNG\r\n\x1a\n'+c(b'IHDR',struct.pack('>IIBBBBB',w,h,8,2,0,0,0))+c(b'IDAT',zlib.compress(raw))+c(b'IEND',b'')

def campo(p,istr,testo):
    for k,v in (('begin',None),('instr',istr),('separate',None),('t',testo),('end',None)):
        r=p.add_run()._r
        if k=='instr': e=OxmlElement('w:instrText'); e.set(qn('xml:space'),'preserve'); e.text=v
        elif k=='t': e=OxmlElement('w:t'); e.text=v
        else: e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),k)
        r.append(e)
def crea(nome, sezioni):
    d=docx.Document()
    d.sections[0].header.paragraphs[0].text='Relazione di prova - Ditta Esempio'
    p=d.sections[0].footer.paragraphs[0]; p.add_run('Pagina '); campo(p,' PAGE ','1')
    d.add_heading('Relazione tecnica di prova',0)
    campo(d.add_paragraph(),' TOC \\o "1-3" \\h \\z \\u ','Indice da aggiornare')
    for s in range(1,sezioni+1):
        d.add_heading(f'Sezione {s}: fornitura',1)
        p=d.add_paragraph('Il fornitore consegna il materiale entro '); r=p.add_run('30 giorni'); r.bold=True
        p.add_run(' dalla data dell\'ordine, salvo diverso accordo scritto fra le parti. '); r=p.add_run('Il ritardo comporta una penale.'); r.italic=True; r.font.color.rgb=RGBColor(0x80,0,0)
        d.add_heading(f'Dettagli {s}',2)
        for v in ('verifica dei documenti','controllo delle quantità','firma del verbale'): d.add_paragraph(v,style='List Number')
        for v in ('cemento','acciaio'): d.add_paragraph(v,style='List Bullet')
        t=d.add_table(rows=1,cols=3,style='Light Grid Accent 1')
        for c,x in zip(t.rows[0].cells,('Voce','Quantità','Importo')): c.text=x
        for a in (('Cemento','10','1.200,00'),('Acciaio','4','3.450,50'),('Totale','','4.650,50')):
            for c,x in zip(t.add_row().cells,a): c.text=x
        t.rows[3].cells[0].merge(t.rows[3].cells[1])
    d.add_picture(io.BytesIO(png()),width=Cm(3))
    p=d.add_paragraph('Paragrafo con commento e con una revisione di altri: ')
    r=p.add_run('importo da confermare'); d.add_comment(r,text='Da verificare con la contabilità',author='Mario Rossi',initials='MR')
    p._p.append(parse_xml(f'<w:ins {nsdecls("w")} w:id="901" w:author="Mario Rossi" w:date="2026-12-01T10:00:00Z"><w:r><w:t xml:space="preserve"> entro marzo</w:t></w:r></w:ins>'))
    p._p.append(parse_xml(f'<w:del {nsdecls("w")} w:id="902" w:author="Mario Rossi" w:date="2026-12-01T10:00:00Z"><w:r><w:delText xml:space="preserve"> entro aprile</w:delText></w:r></w:del>'))
    d.element.body.insert(len(d.element.body)-1, parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtPr><w:alias w:val="Cliente"/><w:tag w:val="cliente"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Cliente Esempio Srl</w:t></w:r></w:p></w:sdtContent></w:sdt>'))
    d.save(nome)
cartella = sys.argv[1] if len(sys.argv) > 1 else '.'
crea(f'{cartella}/ricco.docx', 3)
crea(f'{cartella}/lungo.docx', 300)
