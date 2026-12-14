import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from decimal import Decimal
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

MONTHS = 'Janeiro Fevereiro Março Abril Maio Junho Julho Agosto Setembro Outubro Novembro Dezembro'.split()
def normalize(s):
    s = ''.join(c for c in unicodedata.normalize('NFD', s.upper()) if unicodedata.category(c) != 'Mn')
    return ' '.join(s.replace('—','-').replace('–','-').split())
MONTH_ALIASES = {alias: i for i,m in enumerate(MONTHS,1) for alias in (normalize(m),normalize(m)[:3])}
NUM_PT = re.compile(r'^\(?-?(?:\d{1,3}(?:[.\s]\d{3})+|\d+),\d{2}\)?$')
YEAR_PATTERNS = [r'FICHA\s+FINANCEIRA(?:\s+DE)?\s+(\d{4})',r'\bANO\b\s*[:-]?\s*(\d{4})',r'\bEXERCICIO\b\s*[:-]?\s*(\d{4})']
def parse_mm_aaaa(s):
    m = re.fullmatch(r'(\d{2})/(\d{4})',s.strip())
    if not m or not 1 <= int(m[1]) <= 12 or not 1 <= int(m[2]) <= 9999:
        raise ValueError('Use mm/aaaa, por exemplo 01/2019.')
    return int(m[1]),int(m[2])
def month_iter(sm,sy,em,ey):
    for n in range(sy*12+sm-1,ey*12+em):
        y,m=divmod(n,12); yield y,m+1

def month_cell_label(y,m):
    return f'{normalize(MONTHS[m-1])[:3].lower()}/{y if y>=2020 else format(y%100,"02d")}'
def center(w): return (w['top']+w['bottom'])/2
def xc(w): return (w['x0']+w['x1'])/2

def group_lines(words,tol=3):
    lines=[]
    for w in sorted(words,key=center):
        if lines and abs(center(w)-lines[-1][0])<=tol:
            lines[-1][1].append(w)
        else: lines.append((center(w),[w]))
    return [(y,sorted(ws,key=lambda w:w['x0'])) for y,ws in lines]

def extract_year_from_page(page):
    txt=normalize(page.extract_text() or '')
    for rx in YEAR_PATTERNS:
        m=re.search(rx,txt)
        if m: return int(m[1])
    return None

def extract_month_line_with_y(words):
    candidates=[]
    for y,ws in group_lines(words,4):
        cols=[(MONTH_ALIASES[normalize(w['text'])],xc(w)) for w in ws if normalize(w['text']) in MONTH_ALIASES]
        if cols: candidates.append((len(set(m for m,x in cols)),y,cols))
    if not candidates: return [],None
    _,y,cols=max(candidates,key=lambda c:c[0]); return cols,y

def encontrar_limites_proventos(lines,months_y):
    for y,ws in lines:
        if y<=months_y: continue
        text=normalize(' '.join(w['text'] for w in ws))
        if re.match(r'^(?:TOTAL\s+(?:DE\s+)?(?:VANTAGENS|PROVENTOS|DESCONTOS)|DESCONTOS?\b|RETENCOES\b|LIQUIDO\b)',text):
            return y
    return None

def coletar_valores(pdf_path,rubricas,sm,sy,em,ey,log=print):
    interval=list(month_iter(sm,sy,em,ey)); wanted=set(interval)
    data={r:defaultdict(Decimal) for r in rubricas}; seen=set(); matched=set()
    with pdfplumber.open(str(pdf_path)) as pdf:
        for i,page in enumerate(pdf.pages,1):
            year=extract_year_from_page(page)
            if year is None:
                log(f'AVISO: página {i}: ano não identificado.'); continue
            if not sy<=year<=ey: continue
            words=page.extract_words(x_tolerance=3,y_tolerance=3,use_text_flow=True)
            cols,y=extract_month_line_with_y(words)
            if len(cols)<2 or len({m for m,x in cols})!=len(cols):
                log(f'AVISO: página {i}: cabeçalho de meses não confiável.'); continue
            lines=group_lines(words); end=encontrar_limites_proventos(lines,y)
            if end is None:
                log(f'AVISO: página {i}: limite de proventos não identificado; página ignorada.'); continue
            seen.update((year,m) for m,x in cols)
            spacing=min(b[1]-a[1] for a,b in zip(cols,cols[1:]))
            for ly,ws in lines:
                if not y+3<ly<end: continue
                label=normalize(' '.join(w['text'] for w in ws if xc(w)<cols[0][1]-spacing/2))
                for r in rubricas:
                    if normalize(r) not in label: continue
                    for w in ws:
                        s=w['text']; x=xc(w)
                        if not NUM_PT.fullmatch(s): continue
                        m,mx=min(cols,key=lambda c:abs(c[1]-x))
                        if abs(mx-x)>spacing/2 or (year,m) not in wanted: continue
                        value=Decimal(s.replace(' ','').replace('.','').replace(',','.').replace('(','-').replace(')',''))
                        data[r][year,m]+=value; matched.add(r)
    for r in rubricas:
        if r not in matched: log(f'AVISO: rubrica sem valores encontrados: {r}')
    if wanted-seen: log(f'AVISO: {len(wanted-seen)} competências sem leitura confirmada; células vazias.')
    return interval,{r:{k:float(vals.get(k,0)) for k in wanted & seen} for r,vals in data.items()}

def escrever_excel(out_path,interval,data,orient):
    wb=Workbook(); ws=wb.active; ws.title='Rubricas'
    rubricas=list(data)
    if orient=='v':
        ws.append(['Ano','Mês',*rubricas]); last=None
        for y,m in interval:
            ws.append([y if y!=last else None,month_cell_label(y,m),*[data[r].get((y,m)) for r in rubricas]]); last=y
        headers=1; first=3; ws.freeze_panes='C2'
    else:
        ws.append(['',*[y for y,m in interval]]); ws.append(['Rubrica',*[month_cell_label(y,m) for y,m in interval]])
        for r in rubricas: ws.append([r,*[data[r].get(k) for k in interval]])
        start=2
        while start<=len(interval)+1:
            end=start
            while end<len(interval)+1 and interval[end-1][0]==interval[start-2][0]: end+=1
            if end>start: ws.merge_cells(start_row=1,start_column=start,end_row=1,end_column=end)
            start=end+1
        headers=2; first=2; ws.freeze_panes='B3'
    for row in ws.iter_rows():
        for c in row:
            c.border=Border(bottom=Side(style='thin',color='DDDDDD'))
            if c.row<=headers:
                c.font=Font(bold=True); c.fill=PatternFill('solid',fgColor='D9E1F2'); c.alignment=Alignment(horizontal='center')
            elif c.column>=first: c.number_format='0.00'
    for j in range(1,ws.max_column+1):
        ws.column_dimensions[get_column_letter(j)].width=(45 if j==1 else 14) if orient=='h' else (12 if j<=2 else max(18,len(rubricas[j-3])+2))
    wb.save(out_path)

def run_extraction(pdf_paths,inicio_mm_aaaa,fim_mm_aaaa,rubricas,orient,out_dir,log=print):
    sm,sy=parse_mm_aaaa(inicio_mm_aaaa); em,ey=parse_mm_aaaa(fim_mm_aaaa)
    if (sy,sm)>(ey,em): raise ValueError('O início deve preceder o fim.')
    if not rubricas or not pdf_paths: raise ValueError('Informe PDFs e rubricas.')
    out=Path(out_dir); out.mkdir(parents=True,exist_ok=True); results=[]
    for p in pdf_paths:
        p=Path(p); log(f'Processando: {p.name}')
        interval,data=coletar_valores(p,rubricas,sm,sy,em,ey,log)
        stem=f'{p.stem}__rubricas_{sy}-{ey}_{sm:02d}-{em:02d}_{orient.upper()}'
        dest=out/(stem+'.xlsx'); i=2
        while dest.exists(): dest=out/f'{stem}_{i}.xlsx'; i+=1
        escrever_excel(dest,interval,data,orient); results.append(dest); log(f'Gerado: {dest.name}')
    return results
