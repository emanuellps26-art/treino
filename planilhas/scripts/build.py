import csv, glob, io, zipfile, re, sys
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter
S = sys.argv[1]; OUT = sys.argv[2]
mun = {}
with zipfile.ZipFile(f'{S}/data/mun.zip') as z:
    for r in csv.reader(io.TextIOWrapper(z.open(z.namelist()[0]), 'latin-1'), delimiter=';'):
        mun[r[0]] = r[1]
emp = {}
for f in glob.glob(f'{S}/data/emp*.csv'):
    for r in csv.reader(open(f, encoding='utf-8'), delimiter=';'):
        emp[r[0]] = r[1]
rows = []
for f in sorted(glob.glob(f'{S}/data/est*.csv')):
    rows += list(csv.reader(open(f, encoding='utf-8'), delimiter=';'))
DDD_OK = {11,12,13,14,15,16,17,18,19,21,22,24,27,28,31,32,33,34,35,37,38,41,42,43,44,45,46,47,48,49,51,53,54,55,61,62,63,64,65,66,67,68,69,71,73,74,75,77,79,81,82,83,84,85,86,87,88,89,91,92,93,94,95,96,97,98,99}
def tel(ddd, n):
    ddd = re.sub(r'\D','',ddd or '').lstrip('0'); n = re.sub(r'\D','',n or '')
    if not n or set(n) <= {'0'}: return None
    if not ddd.isdigit() or int(ddd) not in DDD_OK: return None
    if len(n) == 9 and n[0] == '9': kind = 'Celular'
    elif len(n) == 8 and n[0] in '6789': n = '9'+n; kind = 'Celular'
    elif len(n) == 8 and n[0] in '2345': kind = 'Fixo'
    else: return None
    if len(set(n[-8:])) == 1: return None
    fmt = f'({ddd}) {n[:-4]}-{n[-4:]}'
    return dict(ddd=ddd, num=n, fmt=fmt, kind=kind, wa=f'https://wa.me/55{ddd}{n}')
cnae_nome = {'4771701':'Farmácia/drogaria','4771702':'Farmácia de manipulação','4771703':'Farmácia homeopática'}
data = []
EXC={'63503007','06626253','61585865','04899316'}  # Globo, Pague Menos, Raia Drogasil, Extrafarma
for r in rows:
    if r[11] != '4771701' or r[0] in EXC: continue
    cnpj = r[0]+r[1]+r[2]
    fant = r[4].strip(); razao = emp.get(r[0], '').strip()
    ts = [t for t in (tel(r[21], r[22]), tel(r[23], r[24])) if t]
    ts = list({t['num']:t for t in ts}.values())
    ts.sort(key=lambda t: t['kind'] != 'Celular')
    cn = r[11] if r[11] in cnae_nome else next(c for c in r[12].split(',') if c in cnae_nome)
    end = ' '.join(x for x in [r[13], r[14]] if x).strip()
    if r[15] and r[15] != 'S/N': end += ', ' + r[15]
    elif r[15]: end += ', S/N'
    if r[16].strip(): end += ' - ' + re.sub(r'\s+',' ',r[16].strip())
    d = r[10]
    data.append(dict(nome=fant or razao or '(sem nome)', razao=razao, basico=r[0],
        cnpj=f'{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}',
        tipo='Matriz' if r[3]=='1' else 'Filial', cidade=mun.get(r[20], r[20]).title(),
        bairro=re.sub(r'\s+',' ',r[17]).strip().title() or '(não informado)', end=end.title(),
        cep=f'{r[18][:5]}-{r[18][5:]}' if len(r[18])==8 else r[18], email=r[27].lower(),
        ativ=f'{d[6:]}/{d[4:6]}/{d[:4]}' if len(d)==8 else '', cnae=cnae_nome[cn] if r[11]==cn else cnae_nome[cn]+' (secundária)',
        ts=ts))
import json, os
pil = json.load(open(f'{S}/data/piloto.json')) if os.path.exists(f'{S}/data/piloto.json') else {}
for x in data:
    if x['cnpj'] in pil: x.update(pil[x['cnpj']])
rede = Counter(x['basico'] for x in data)
num_count = Counter(t['num'] for x in data for t in x['ts'])
data.sort(key=lambda x: (x['cidade'], x['bairro'], x['nome']))

wb = Workbook()
H = ['Nº','Nome da farmácia','Razão social','CNPJ','Matriz/Filial','Unidades da rede no PI','Cidade','Bairro','Endereço','CEP',
     'Telefone principal','Tipo','WhatsApp (clique)','Telefone 2','Tipo 2','WhatsApp 2','Alerta do telefone','E-mail','Atividade','Aberta em',
     'Buscar Instagram','Ver no Google Maps','Instagram (@)','WhatsApp da bio / redes','Status do contato','Data do contato','Responsável','Observações']
ST = ['Não contatado','Mensagem enviada','Respondeu','Interessado','Reunião marcada','Cliente fechado','Sem interesse','Número inválido / sem WhatsApp']
def write_sheet(ws, data, tname):
    ws.append(H)
    for i, x in enumerate(data, 1):
        t1 = x['ts'][0] if x['ts'] else None; t2 = x['ts'][1] if len(x['ts'])>1 else None
        al = []
        if not x['ts']: al.append('Sem telefone válido')
        else:
            if any(num_count[t['num']] > 1 for t in x['ts']): al.append(f"Número usado por {max(num_count[t['num']] for t in x['ts'])} unidades (provável central/contabilidade)")
            if any(t['ddd'] not in ('86','89') for t in x['ts']): al.append('DDD de fora do PI')
        ws.append([i, x['nome'], x['razao'], x['cnpj'], x['tipo'], rede[x['basico']], x['cidade'], x['bairro'], x['end'], x['cep'],
            t1['fmt'] if t1 else '', t1['kind'] if t1 else '', 'Abrir conversa' if t1 else '',
            t2['fmt'] if t2 else '', t2['kind'] if t2 else '', 'Abrir conversa' if t2 else '',
            '; '.join(al), x['email'], x['cnae'], x['ativ'], 'Buscar', 'Abrir mapa', x.get('ig',''), x.get('igwa',''), 'Não contatado', None, '', ''])
        rr = ws.max_row
        if t1: ws.cell(rr, 13).hyperlink = t1['wa']; ws.cell(rr, 13).style = 'Hyperlink'
        from urllib.parse import quote_plus as q
        ws.cell(rr,21).hyperlink='https://www.google.com/search?q='+q(f'"{x["nome"]}" {x["cidade"]} PI instagram'); ws.cell(rr,21).style='Hyperlink'
        ws.cell(rr,22).hyperlink='https://www.google.com/maps/search/'+q(f'{x["nome"]} {x["bairro"]} {x["cidade"]} PI'); ws.cell(rr,22).style='Hyperlink'
        if t2: ws.cell(rr, 16).hyperlink = t2['wa']; ws.cell(rr, 16).style = 'Hyperlink'
    n = ws.max_row
    widths = [6,32,38,20,11,12,18,22,40,11,17,10,16,17,10,16,34,32,26,12,16,18,22,24,20,14,16,36]
    for c, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(c)].width = w
    tab = Table(displayName=tname, ref=f'A1:{get_column_letter(len(H))}{n}')
    tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    ws.add_table(tab); ws.freeze_panes = 'C2'
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[1].height = 32
    dv = DataValidation(type='list', formula1='"'+','.join(ST)+'"', allow_blank=True); ws.add_data_validation(dv); dv.add(f'Y2:Y{n}')
    dd = DataValidation(type='date', operator='greaterThan', formula1='DATE(2020,1,1)', allow_blank=True); ws.add_data_validation(dd); dd.add(f'Z2:Z{n}')
    for c in range(2, n+1): ws.cell(c, 26).number_format = 'DD/MM/YYYY'
    cols = {'Mensagem enviada':'FFF2CC','Respondeu':'DDEBF7','Interessado':'C6EFCE','Reunião marcada':'A9D08E','Cliente fechado':'70AD47','Sem interesse':'F4B084','Número inválido / sem WhatsApp':'D9D9D9'}
    for s, col in cols.items():
        ws.conditional_formatting.add(f'Y2:Y{n}', CellIsRule(operator='equal', formula=[f'"{s}"'], fill=PatternFill('solid', fgColor=col)))
    ws.conditional_formatting.add(f'Q2:Q{n}', FormulaRule(formula=['LEN($Q2)>0'], font=Font(color='C00000')))
    ws.conditional_formatting.add(f'L2:L{n}', CellIsRule(operator='equal', formula=['"Celular"'], font=Font(color='008000', bold=True)))


pri = [x for x in data if x['cidade']=='Teresina' and x['ts'] and x['ts'][0]['kind']=='Celular']
res = [x for x in data if x not in pri]
ws1 = wb.active; ws1.title='Teresina - Celular'; write_sheet(ws1, pri, 'TeresinaCelular')
ws2 = wb.create_sheet('Demais do PI'); write_sheet(ws2, res, 'DemaisPI')
# Painel
p = wb.create_sheet('Painel', 0)
p['A1'] = 'Farmácias ativas do Piauí: painel de prospecção'; p['A1'].font = Font(bold=True, size=16, color='1F4E78')
p['A2'] = 'Fonte: Dados Abertos CNPJ da Receita Federal, base de nov/2026. Somente drogarias ATIVAS (CNAE principal 4771-7/01). Fora: manipulação, homeopatia, Globo, Pague Menos/Extrafarma e Raia Drogasil.'
p['A2'].font = Font(italic=True, color='595959')
T1, T2 = 'TeresinaCelular', 'DemaisPI'
import os, re as _re
COLL = {h: get_column_letter(i+1) for i, h in enumerate(H)}
SN = {T1: ("'Teresina - Celular'", len(pri)+1), T2: ("'Demais do PI'", len(res)+1)}
def _rng(t, col):
    if not os.environ.get('GSHEETS'): return f'{t}[{col}]'
    sh, last = SN[t]; L = COLL[col]; return f'{sh}!${L}$2:${L}${last}'
def F(expr): return '='+'+'.join(_re.sub(r'\{R\}\[([^\]]+)\]', lambda m: _rng(t, m.group(1)), expr) for t in (T1,T2))
kp = [('Farmácias ativas', F('COUNTA({R}[CNPJ])')),
      ('Com celular (WhatsApp provável)', F('COUNTIF({R}[Tipo],"Celular")')),
      ('Só com fixo', F('COUNTIF({R}[Tipo],"Fixo")')),
      ('Sem telefone válido', F('COUNTBLANK({R}[Telefone principal])')),
      ('Já contatadas', F('COUNTA({R}[CNPJ])-COUNTIF({R}[Status do contato],"Não contatado")')),
      ('Clientes fechados', F('COUNTIF({R}[Status do contato],"Cliente fechado")'))]
for i, (k, f) in enumerate(kp):
    c = 1 + i*2
    p.cell(4, c, k).font = Font(bold=True, color='595959', size=9)
    v = p.cell(5, c, f); v.font = Font(bold=True, size=20, color='1F4E78')
    for cc in (p.cell(4,c), v): cc.fill = PatternFill('solid', fgColor='EAF1FB')
p['A7'] = 'Funil de contato'; p['A7'].font = Font(bold=True, size=12)
for i, s in enumerate(ST):
    p.cell(8+i, 1, s); p.cell(8+i, 2, F('COUNTIF({R}[Status do contato],"'+s+'")'))
    p.cell(8+i, 3, f'=IFERROR(B{8+i}/$A$5,0)').number_format = '0.0%'
r0 = 8 + len(ST) + 2
p.cell(r0, 1, 'Por cidade').font = Font(bold=True, size=12)
hdr = ['Cidade','Farmácias','Com celular','Contatadas','Fechadas']
for j, h in enumerate(hdr, 1):
    c = p.cell(r0+1, j, h); c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78')
cc = Counter(x['cidade'] for x in data)
for i, (cid, _) in enumerate(cc.most_common()):
    rr = r0+2+i
    p.cell(rr, 1, cid)
    p.cell(rr, 2, F('COUNTIF({R}[Cidade],A'+str(rr)+')'))
    p.cell(rr, 3, F('COUNTIFS({R}[Cidade],A'+str(rr)+',{R}[Tipo],"Celular")'))
    p.cell(rr, 4, '=B'+str(rr)+'-('+F('COUNTIFS({R}[Cidade],A'+str(rr)+',{R}[Status do contato],"Não contatado")')[1:]+')')
    p.cell(rr, 5, F('COUNTIFS({R}[Cidade],A'+str(rr)+',{R}[Status do contato],"Cliente fechado")'))
for c, w in zip('ABCDEFGHIJKL', [34,14,14,14,14,4,22,4,22,4,22,4]): p.column_dimensions[c].width = w
p.freeze_panes = 'A4'

g = wb.create_sheet('Como usar')
txt = ['COMO USAR ESTA PLANILHA',
 '1. Aba "Teresina - Celular" é a prioridade (Teresina com celular). Aba "Demais do PI" tem o resto. Use as setas do cabeçalho para filtrar por Cidade, Bairro, Tipo (Celular/Fixo) ou Status.',
 '2. Clique em "Abrir conversa" para abrir o WhatsApp direto com o número (wa.me). Funciona no celular e no WhatsApp Web.',
 '3. Depois de cada contato, mude a coluna "Status do contato" (lista suspensa) e preencha a data. A linha muda de cor e o Painel atualiza sozinho.',
 '4. Comece pelos números "Celular" sem alerta: são os com maior chance de ser WhatsApp da própria loja.',
 '',
 'SOBRE OS TELEFONES',
 '- "Válido" aqui significa formato válido (DDD existente + 8 ou 9 dígitos, sem números falsos como 0000). Não dá para garantir que o número tem WhatsApp sem testar.',
 '- Celulares antigos com 8 dígitos receberam o 9 na frente automaticamente.',
 '- Fixo pode ter WhatsApp Business: vale testar o link também.',
 '- Alerta "Número usado por X unidades" = geralmente telefone de contabilidade ou da sede de rede. Para redes grandes (Pague Menos, Raia, etc.) o melhor é falar com o marketing da sede, não loja a loja.',
 '- Colunas Instagram (@) e WhatsApp da bio: links "Buscar" e "Abrir mapa" abrem a pesquisa pronta. As linhas do piloto já vêm preenchidas.',
 '- Os telefones são os que a empresa declarou à Receita e podem estar desatualizados.',
 '',
 'BOAS PRÁTICAS NO WHATSAPP (para não ter o número bloqueado)',
 '- Envie em lotes pequenos (20 a 40 por dia no começo) e personalize com o nome da farmácia e o bairro.',
 '- Não dispare a mesma mensagem idêntica em massa. Ofereça sempre a opção de não receber mais mensagens.',
 '- LGPD: são dados públicos de empresas, use só para contato comercial B2B e respeite quem pedir para sair da lista.',
]
for t in txt: g.append([t])
g['A1'].font = Font(bold=True, size=14, color='1F4E78')
for r in (7, 14): g.cell(r, 1).font = Font(bold=True)
g.column_dimensions['A'].width = 140
wb.move_sheet('Painel', -10) if False else None
wb.save(OUT)
print(len(pri),'Teresina celular |',len(data), 'farmácias', Counter(bool(x['ts']) for x in data), Counter(x['ts'][0]['kind'] for x in data if x['ts']))
