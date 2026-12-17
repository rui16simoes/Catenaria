# -*- coding: utf-8 -*-
"""Gera os mapas mensais (dia 20 ao dia 20 do mes seguinte) a partir do mapa
Novembro/Dezembro original, mantendo folhas, nomes, formulas e formatacao."""
import copy, datetime as dt, os, sys
from collections import Counter
import openpyxl
from openpyxl.utils import get_column_letter as gl

TPL, OUTDIR, ANO = sys.argv[1], sys.argv[2], int(sys.argv[3])

MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho',
         'Agosto','Setembro','Outubro','Novembro','Dezembro']
DIAS_SEM = ['Segunda-Feira','Terça-Feira','Quarta-Feira','Quinta-Feira',
            'Sexta-Feira','Sábado','Domingo']

S_RES, S_EQ, S_PROD, S_ENQ = 'Resumo', 'IC-0019 EQ ', 'IC-0019 MO Prod', 'IC-0019 MO Enquad.'
TPL_DAYS, TPL_D0 = 31, dt.date(2026, 11, 20)

GEO = {  # first = 1a coluna de dia, step = colunas por dia, tail = 1a coluna fixa a direita
    S_EQ:   dict(first=4, step=2, tail=66, rows=11, tailn=4),
    S_PROD: dict(first=5, step=3, tail=98, rows=13, tailn=16),
    S_ENQ:  dict(first=7, step=1, tail=38, rows=11, tailn=2),
}

def daytype(d):
    w = d.weekday()
    return 'sat' if w == 5 else ('sun' if w == 6 else 'wd')

TPL_BY_TYPE = {'wd': [], 'sat': [], 'sun': []}
for _i in range(TPL_DAYS):
    TPL_BY_TYPE[daytype(TPL_D0 + dt.timedelta(days=_i))].append(_i)

NORMAL = openpyxl.styles.cell_style.StyleArray()

def eff_width(ws, col):
    """Largura efetiva de uma coluna, resolvendo os grupos min..max do template."""
    for cd in ws.column_dimensions.values():
        if cd.min is not None and cd.max is not None and cd.min <= col <= cd.max and cd.width:
            return round(cd.width, 4)
    return None

# --------------------------------------------------------------- snapshot --
def snapshot(ws, sheet):
    g = GEO[sheet]
    snap = {'day': {}, 'tail': {}, 'left': {}, 'w_day': [], 'w_tail': [], 'merge_left': []}
    for r in range(1, g['rows'] + 1):
        for col in range(1, g['first']):
            s = ws.cell(row=r, column=col)._style
            snap['left'][(r, col)] = copy.copy(s) if s is not None else None
        for off in range(g['tailn']):
            s = ws.cell(row=r, column=g['tail'] + off)._style
            snap['tail'][(r, off)] = copy.copy(s) if s is not None else None
        for pos in range(g['step']):
            for t in ('wd', 'sat', 'sun'):
                cands = [ws.cell(row=r, column=g['first'] + i * g['step'] + pos)._style
                         for i in TPL_BY_TYPE[t]]
                keys = [tuple(s) if s is not None else None for s in cands]
                best = Counter(keys).most_common(1)[0][0]
                pick = cands[keys.index(best)]
                snap['day'][(r, pos, t)] = copy.copy(pick) if pick is not None else None
            # estilo da ULTIMA coluna do template (moldura exterior)
            s = ws.cell(row=r, column=g['first'] + (TPL_DAYS - 1) * g['step'] + pos)._style
            snap['day'][(r, pos, 'last')] = copy.copy(s) if s is not None else None
    for pos in range(g['step']):
        vals = [w for w in (eff_width(ws, g['first'] + i * g['step'] + pos)
                            for i in range(TPL_DAYS)) if w]
        snap['w_day'].append(Counter(vals).most_common(1)[0][0] if vals else None)
    for off in range(g['tailn']):
        cd = ws.column_dimensions.get(gl(g['tail'] + off))
        snap['w_tail'].append((cd.width, cd.hidden) if cd is not None else (None, False))
    return snap

def limpar(ws, sheet, max_col):
    """Apaga valores/estilos/merges de todas as colunas de grelha e da direita."""
    g = GEO[sheet]
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    for r in range(1, g['rows'] + 1):
        for col in range(g['first'], max_col + 1):
            c = ws.cell(row=r, column=col)
            c.value = None
            c._style = copy.copy(NORMAL)
    for col in range(g['first'], max_col + 1):
        letra = gl(col)
        if letra in ws.column_dimensions:
            del ws.column_dimensions[letra]

def est(ws, r, c, style):
    if style is not None:
        ws.cell(row=r, column=c)._style = copy.copy(style)

def ultimo(snap, r, pos, t):
    """Estilo do ultimo dia: moldura do template + preenchimento/fonte/formato do tipo de dia."""
    base, tipo = snap['day'].get((r, pos, 'last')), snap['day'].get((r, pos, t))
    if base is None or tipo is None:
        return tipo
    s = copy.copy(base)
    s.fillId, s.fontId, s.numFmtId = tipo.fillId, tipo.fontId, tipo.numFmtId
    return s

# -------------------------------------------------------------------- EQ ---
def build_eq(ws, snap, datas, rotulo):
    g, n = GEO[S_EQ], len(datas)
    nomes = [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value,
              ws.cell(row=r, column=3).value) for r in range(4, 12)]
    limpar(ws, S_EQ, 200)
    last = g['first'] + n * g['step'] - 1
    gap, quant, inact, valor = last + 1, last + 2, last + 3, last + 4

    for i in range(n):
        for pos in range(g['step']):
            if snap['w_day'][pos]:
                ws.column_dimensions[gl(g['first'] + i * g['step'] + pos)].width = snap['w_day'][pos]
    for off, dst in enumerate([gap, quant, inact, valor]):
        w, h = snap['w_tail'][off]
        cd = ws.column_dimensions[gl(dst)]
        if w: cd.width = w
        cd.hidden = bool(h)

    for r in range(1, g['rows'] + 1):
        for off, dst in enumerate([gap, quant, inact, valor]):
            est(ws, r, dst, snap['tail'][(r, off)])
        for i, d in enumerate(datas):
            t = daytype(d)
            for pos in range(g['step']):
                col = g['first'] + i * g['step'] + pos
                est(ws, r, col, ultimo(snap, r, pos, t) if i == n - 1 else snap['day'][(r, pos, t)])

    for i, d in enumerate(datas):
        base = g['first'] + i * g['step']
        ws.cell(row=2, column=base).value = dt.datetime(d.year, d.month, d.day)
        ws.cell(row=3, column=base).value = 'D'
        ws.cell(row=3, column=base + 1).value = 'I'
        ws.merge_cells(start_row=2, start_column=base, end_row=2, end_column=base + 1)
    for rng in ('A2:A3', 'B2:B3', 'C2:C3'):
        ws.merge_cells(rng)
    ws.cell(row=2, column=quant).value = 'Quant'
    ws.merge_cells(start_row=2, start_column=quant, end_row=2, end_column=inact)
    ws.cell(row=2, column=valor).value = 'Valor'
    ws.cell(row=3, column=quant).value = 'Diário'
    ws.cell(row=3, column=inact).value = 'Inactivo'
    ws.cell(row=3, column=valor).value = rotulo

    L1, L2 = gl(g['first']), gl(last)
    for k, r in enumerate(range(4, 12)):
        a, b, c = nomes[k]
        ws.cell(row=r, column=1).value = a
        ws.cell(row=r, column=2).value = b
        ws.cell(row=r, column=3).value = c
        ws.cell(row=r, column=quant).value = '=SUMIF($%s$3:$%s$3,"D",%s%d:%s%d)' % (L1, L2, L1, r, L2, r)
        ws.cell(row=r, column=inact).value = '=SUMIF($%s$3:$%s$3,"I",%s%d:%s%d)' % (L1, L2, L1, r, L2, r)
        ws.cell(row=r, column=valor).value = '=%s%d*B%d+%s%d*C%d' % (gl(quant), r, r, gl(inact), r, r)
    return gl(valor)

# ------------------------------------------------------------------ PROD ---
def build_prod(ws, snap, datas, rotulo):
    g, n = GEO[S_PROD], len(datas)
    NM = ['CU','CV','CW','CX','CY','CZ','DA','DB','DC','DD','DE','DF','DG','DH','DI']
    pess = {r: [ws.cell(row=r, column=c).value for c in range(1, 5)] for r in range(4, 12)}
    taxas = {}
    for r in range(4, 12):
        taxas[r] = {nm: ws.cell(row=r, column=g['tail'] + 1 + NM.index(nm)).value
                    for nm in ('DB','DC','DD','DE','DF','DG')}
    limpar(ws, S_PROD, 250)

    last = g['first'] + n * g['step'] - 1
    gap1 = last + 1
    col = {nm: gap1 + 1 + k for k, nm in enumerate(NM)}

    for i in range(n):
        for pos in range(g['step']):
            if snap['w_day'][pos]:
                ws.column_dimensions[gl(g['first'] + i * g['step'] + pos)].width = snap['w_day'][pos]
    w, h = snap['w_tail'][0]
    cd = ws.column_dimensions[gl(gap1)]
    if w: cd.width = w
    cd.hidden = bool(h)
    for k, nm in enumerate(NM):
        w, h = snap['w_tail'][1 + k]
        cd = ws.column_dimensions[gl(col[nm])]
        if w: cd.width = w
        cd.hidden = bool(h)

    for r in range(1, g['rows'] + 1):
        est(ws, r, gap1, snap['tail'][(r, 0)])
        for k, nm in enumerate(NM):
            est(ws, r, col[nm], snap['tail'][(r, 1 + k)])
        for i, d in enumerate(datas):
            t = daytype(d)
            for pos in range(g['step']):
                c2 = g['first'] + i * g['step'] + pos
                est(ws, r, c2, ultimo(snap, r, pos, t) if i == n - 1 else snap['day'][(r, pos, t)])

    tot = {'wd': [], 'sat': [], 'sun': []}
    for i, d in enumerate(datas):
        base = g['first'] + i * g['step']
        ws.cell(row=1, column=base).value = (dt.datetime(d.year, d.month, d.day) if i == 0
                                             else '=%s1+1' % gl(base - g['step']))
        ws.cell(row=2, column=base).value = DIAS_SEM[d.weekday()]
        for pos, txt in enumerate(('ENT', 'SAI', 'TOT.')):
            ws.cell(row=3, column=base + pos).value = txt
        ws.merge_cells(start_row=1, start_column=base, end_row=1, end_column=base + 2)
        ws.merge_cells(start_row=2, start_column=base, end_row=2, end_column=base + 2)
        tot[daytype(d)].append(gl(base + 2))

    for rng in ('A2:A3', 'B2:B3', 'C2:C3', 'D2:D3'):
        ws.merge_cells(rng)
    for a, txt, b in (('CU','Dia Util','CV'), ('CW','Sábados e Feriados','CX'), ('CY','Domingos','CZ'),
                      ('DB','Dia Util','DC'), ('DD','Sábados e Feriados','DE'), ('DF','Domingos','DG')):
        ws.cell(row=1, column=col[a]).value = txt
        ws.merge_cells(start_row=1, start_column=col[a], end_row=1, end_column=col[b])
    for nm in ('CU','CW','CY','DB','DD','DF'):
        ws.cell(row=2, column=col[nm]).value = 'H Diurnas'
    for nm in ('CV','CX','CZ','DC','DE','DG'):
        ws.cell(row=2, column=col[nm]).value = 'H Nocturnas'
    for nm in ('CW','CX','CY','CZ','DD','DE','DF','DG'):
        ws.merge_cells(start_row=2, start_column=col[nm], end_row=3, end_column=col[nm])
    ws.cell(row=2, column=col['DI']).value = 'TOTAL'
    ws.cell(row=3, column=col['DI']).value = rotulo

    soma = {k: ('+'.join('%s{r}' % c for c in v) if v else '0') for k, v in tot.items()}
    for r in range(4, 12):
        for c2, v in zip(range(1, 5), pess[r]):
            ws.cell(row=r, column=c2).value = v
        for nm, tipo, diurno in (('CU','wd',1), ('CV','wd',0), ('CW','sat',1),
                                 ('CX','sat',0), ('CY','sun',1), ('CZ','sun',0)):
            e = soma[tipo].format(r=r)
            ws.cell(row=r, column=col[nm]).value = ('=IF(D%d="Diurno",%s,0)' % (r, e) if diurno
                                                    else '=IF(D%d="Diurno",0,%s)' % (r, e))
        for nm in ('DB','DC','DD','DE','DF','DG'):
            v = taxas[r][nm]
            if isinstance(v, str) and v.startswith('='):
                for velho in ('DB','DC','DD','DE','DF','DG'):
                    v = v.replace(velho, '@%s@' % velho)
                for velho in ('DB','DC','DD','DE','DF','DG'):
                    v = v.replace('@%s@' % velho, gl(col[velho]))
            ws.cell(row=r, column=col[nm]).value = v
        ws.cell(row=r, column=col['DI']).value = '=+' + '+'.join(
            '%s%d*%s%d' % (gl(col[a]), r, gl(col[b]), r)
            for a, b in (('DB','CU'), ('DC','CV'), ('DD','CW'), ('DE','CX'), ('DF','CY'), ('DG','CZ')))
    ws.cell(row=13, column=col['DI']).value = '=SUBTOTAL(109,%s4:%s11)' % (gl(col['DI']), gl(col['DI']))
    ws.freeze_panes = 'E1'
    return gl(col['DI'])

# ------------------------------------------------------------------- ENQ ---
def build_enq(ws, snap, datas, rotulo):
    g, n = GEO[S_ENQ], len(datas)
    pess = {r: [ws.cell(row=r, column=c).value for c in range(1, 7)] for r in range(4, 9)}
    limpar(ws, S_ENQ, 200)
    last = g['first'] + n - 1
    gap, tot = last + 1, last + 2

    for i in range(n):
        if snap['w_day'][0]:
            ws.column_dimensions[gl(g['first'] + i)].width = snap['w_day'][0]
    for off, dst in enumerate([gap, tot]):
        w, h = snap['w_tail'][off]
        cd = ws.column_dimensions[gl(dst)]
        if w: cd.width = w
        cd.hidden = bool(h)

    for r in range(1, g['rows'] + 1):
        for off, dst in enumerate([gap, tot]):
            est(ws, r, dst, snap['tail'][(r, off)])
        for i, d in enumerate(datas):
            t = daytype(d)
            c2 = g['first'] + i
            est(ws, r, c2, ultimo(snap, r, 0, t) if i == n - 1 else snap['day'][(r, 0, t)])

    for i, d in enumerate(datas):
        c2 = g['first'] + i
        ws.cell(row=2, column=c2).value = '=%s3' % gl(c2)
        ws.cell(row=3, column=c2).value = dt.datetime(d.year, d.month, d.day)
    for rng in ('A2:A3', 'B2:B3', 'C2:C3', 'D2:D3'):
        ws.merge_cells(rng)
    ws.cell(row=3, column=tot).value = rotulo

    L1, L2 = gl(g['first']), gl(last)
    for r in range(4, 9):
        for c2, v in zip(range(1, 7), pess[r]):
            ws.cell(row=r, column=c2).value = v
        ws.cell(row=r, column=tot).value = '=SUM(%s%d:%s%d)*E%d' % (L1, r, L2, r, r)
    ws.cell(row=10, column=tot).value = '=SUM(%s4:%s8)' % (gl(tot), gl(tot))
    return gl(tot)

# ----------------------------------------------------------------- Resumo --
def build_resumo(ws, rotulo, eq, prod, enq):
    ws['C3'] = rotulo
    ws['C4'] = "='%s'!%s13" % (S_PROD, prod)
    ws['C5'] = "='%s'!%s10" % (S_ENQ, enq)
    ws['C6'] = "=SUM('%s'!%s4:%s11)" % (S_EQ, eq, eq)

# ------------------------------------------------------------------- main --
def gerar(mes):
    fim = dt.date(ANO, mes, 20)
    ini = dt.date(ANO - 1, 12, 20) if mes == 1 else dt.date(ANO, mes - 1, 20)
    datas = [ini + dt.timedelta(days=k) for k in range((fim - ini).days + 1)]
    rotulo = '%s/%s' % (MESES[ini.month - 1], MESES[fim.month - 1])

    wb = openpyxl.load_workbook(TPL)
    snaps = {s: snapshot(wb[s], s) for s in (S_EQ, S_PROD, S_ENQ)}
    eq = build_eq(wb[S_EQ], snaps[S_EQ], datas, rotulo)
    prod = build_prod(wb[S_PROD], snaps[S_PROD], datas, rotulo)
    enq = build_enq(wb[S_ENQ], snaps[S_ENQ], datas, rotulo)
    build_resumo(wb[S_RES], rotulo, eq, prod, enq)
    wb.active = wb.index(wb[S_PROD])

    nome = '%02d Mapa pessoal_Equip. Consorcio %s-%s %d.xlsx' % (
        mes, MESES[ini.month - 1], MESES[fim.month - 1], ANO)
    caminho = os.path.join(OUTDIR, nome)
    wb.save(caminho)
    return caminho, len(datas), rotulo, ini, fim

os.makedirs(OUTDIR, exist_ok=True)
for m in range(1, 13):
    p, nd, rot, a, b = gerar(m)
    print('%-66s %2d dias  %-21s %s -> %s' % (os.path.basename(p), nd, rot, a, b))
