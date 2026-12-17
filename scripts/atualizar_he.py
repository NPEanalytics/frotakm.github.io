"""Atualiza horas-extras.json a partir do relatório de marcações (PONR060) em planilha/horas-extras/*.xlsx.

Padrão do relatório (sempre vem uma planilha nova, no mesmo modelo):
- aba "Parametros": "Data Inicial ?" e "Data Final ?" = período do relatório (dd/mm/aaaa);
- aba "Marcações" (2ª aba): cabeçalho com Matricula, Nome, C.Custo, Descricao, ..., Data (dd/mm), Cod, Descricao, Horas (HHH:MM);
- evento com "100%" = HE 100%; com "70%" = HE 70%; evento que termina em "NA" é excluído das contas;
- linhas sem evento/horas (colaborador sem HE) são ignoradas.
Histórico: a planilha nova substitui os lançamentos do mesmo período e dos mesmos centros de custo; o resto fica.
Mesma regra da leitura no navegador (index.html, função lerHE).
"""
import datetime as dt, glob, json, os, re, sys, zipfile
import openpyxl

APP_ID = 'npe-frotakm'
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARQ = os.path.join(RAIZ, 'horas-extras.json')
PASTA = os.path.join(RAIZ, 'planilha', 'horas-extras')


def norm(v):
    t = str(v if v is not None else '').strip().lower()
    for a, b in (('ã', 'a'), ('á', 'a'), ('â', 'a'), ('ç', 'c'), ('é', 'e'), ('ê', 'e'), ('í', 'i'), ('ó', 'o'), ('ô', 'o'), ('õ', 'o'), ('ú', 'u')):
        t = t.replace(a, b)
    return t


def data_br(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', str(v or ''))
    if not m:
        return None
    y = int(m[3]) + (2000 if int(m[3]) < 100 else 0)
    try:
        return dt.date(y, int(m[2]), int(m[1]))
    except ValueError:
        return None


def horas(v):
    """'008:07' -> 8.1167; aceita também número (fração de dia do Excel ou horas) e hora do Excel."""
    if v is None or v == '':
        return None
    if isinstance(v, dt.time):
        return v.hour + v.minute / 60 + v.second / 3600
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 3600
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v * 24 if v < 1 else float(v)
    m = re.fullmatch(r'\s*(\d+):(\d{1,2})(?::\d{1,2})?\s*', str(v))
    if m:
        return int(m[1]) + int(m[2]) / 60
    t = str(v).strip().replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return None


def periodo(wb):
    ws = next((w for w in wb.worksheets if norm(w.title).startswith('parametro')), None)
    ini = fim = None
    if ws is not None:
        for r in ws.iter_rows(values_only=True):
            p = norm(r[0] if r else '')
            if 'data inicial' in p:
                ini = data_br(r[1] if len(r) > 1 else None)
            elif 'data final' in p:
                fim = data_br(r[1] if len(r) > 1 else None)
    return ini, fim


def data_do_dia(v, ini, fim):
    """'09/12' -> data completa; o ano sai do período do relatório."""
    d = data_br(v)
    if d:
        return d
    m = re.search(r'(\d{1,2})/(\d{1,2})', str(v or ''))
    if not m:
        return None
    anos = sorted({x.year for x in (ini, fim) if x}) or [dt.date.today().year]
    cand = []
    for y in anos:
        try:
            cand.append(dt.date(y, int(m[2]), int(m[1])))
        except ValueError:
            pass
    if not cand:
        return None
    if ini and fim:
        dentro = [c for c in cand if ini <= c <= fim]
        if dentro:
            return dentro[0]
    return cand[-1]


def ler(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ini, fim = periodo(wb)
    ws = next((w for w in wb.worksheets if norm(w.title).startswith('marca')), None)
    if ws is None:
        ws = wb.worksheets[1] if len(wb.worksheets) > 1 else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows) if any(norm(c) == 'matricula' for c in r)), None)
    if hi is None:
        raise ValueError('não encontrei o cabeçalho com "Matricula" na aba ' + ws.title)
    H = [norm(c) for c in rows[hi]]
    ix = lambda nome, depois=-1: next((i for i, h in enumerate(H) if i > depois and h == nome), -1)
    cM, cN, cC = ix('matricula'), ix('nome'), ix('c.custo')
    cCD = ix('descricao', cC)
    cD, cCod = ix('data'), ix('cod')
    cE = ix('descricao', cCod)
    cH = ix('horas')
    if min(cM, cD, cE, cH) < 0:
        raise ValueError('colunas esperadas: Matricula, Data, Descricao (evento) e Horas')
    lanc, ccs = [], set()
    for r in rows[hi + 1:]:
        cel = lambda c: r[c] if 0 <= c < len(r) else None
        mat = str(cel(cM) or '').strip()
        if not mat:
            continue
        cc = str(cel(cC) or '').strip()
        if cc:
            ccs.add(cc)
        ev, h = str(cel(cE) or '').strip(), horas(cel(cH))
        if not ev or not h:
            continue
        d = data_do_dia(cel(cD), ini, fim)
        if not d:
            continue
        e = ev.upper()
        na = bool(re.search(r'\bNA$', e))
        cem = '100' in e
        lanc.append({'data': d.isoformat(), 'mat': mat, 'nome': str(cel(cN) or '').strip(), 'cc': cc,
                     'ccd': str(cel(cCD) or '').strip(), 'cod': str(cel(cCod) or '').strip(), 'ev': ev,
                     'h70': 0 if cem else round(h, 4), 'h100': round(h, 4) if cem else 0, **({'na': True} if na else {})})
    if not lanc:
        raise ValueError('nenhum lançamento de hora extra na planilha')
    ds = sorted(l['data'] for l in lanc)
    return {'ini': (ini.isoformat() if ini else ds[0]), 'fim': (fim.isoformat() if fim else ds[-1]),
            'ccs': sorted(ccs), 'lancamentos': lanc}


def juntar(base, novo):
    """tira do histórico o período e os centros de custo da planilha nova e põe os lançamentos novos."""
    ccs = set(novo['ccs'])
    fica = [l for l in base.get('lancamentos', [])
            if not (novo['ini'] <= l['data'] <= novo['fim'] and (not ccs or l.get('cc') in ccs))]
    tudo = fica + novo['lancamentos']
    tudo.sort(key=lambda l: (l['data'], l.get('nome', ''), l.get('ev', '')))
    per = [p for p in base.get('periodos', []) if not (p['ini'] == novo['ini'] and p['fim'] == novo['fim'] and p.get('ccs') == novo['ccs'])]
    per.append({'ini': novo['ini'], 'fim': novo['fim'], 'ccs': novo['ccs']})
    per.sort(key=lambda p: (p['ini'], p['fim']))
    return tudo, per


def main():
    base = {}
    if os.path.exists(ARQ):
        with open(ARQ, encoding='utf-8') as f:
            base = json.load(f)
    if base.get('app') not in (None, APP_ID):
        sys.exit('horas-extras.json é de outro painel: ' + str(base.get('app')))
    arqs = [a for a in glob.glob(os.path.join(PASTA, '*.xlsx')) if not os.path.basename(a).startswith('~$')]
    validos = [a for a in arqs if zipfile.is_zipfile(a)]
    for a in sorted(set(arqs) - set(validos)):
        print(f'::warning::{os.path.basename(a)} não é uma planilha do Excel de verdade (parece um atalho). Ignorado.')
    if not validos:
        print('Nenhuma planilha de horas extras em planilha/horas-extras/. Nada a fazer.')
        return
    lidos = []
    for a in validos:
        try:
            lidos.append(ler(a))
        except Exception as e:  # uma planilha fora do padrão não derruba as outras
            print(f'::warning::{os.path.basename(a)}: {e}')
    lidos.sort(key=lambda x: (x['ini'], x['fim']))  # a mais nova por último: ela vale
    lanc, per = base.get('lancamentos', []), base.get('periodos', [])
    for x in lidos:
        lanc, per = juntar({'lancamentos': lanc, 'periodos': per}, x)
        n = len(x['lancamentos'])
        print(f"período {x['ini']} a {x['fim']}: {n} lançamentos ({sum(1 for l in x['lancamentos'] if l.get('na'))} NA)")
    if lanc == base.get('lancamentos') and per == base.get('periodos'):
        print('Nada mudou no horas-extras.json.')
        return
    out = {'app': APP_ID, 'tipo': 'horas-extras', 'fonte': 'Relatório de marcações (PONR060)',
           'atualizado': dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'),
           'periodos': per, 'lancamentos': lanc}
    with open(ARQ, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, separators=(',', ':'))
        f.write('\n')
    print('horas-extras.json atualizado.')


if __name__ == '__main__':
    main()
