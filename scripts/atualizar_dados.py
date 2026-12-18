"""Atualiza dados.json a partir das planilhas em planilha/*.xlsx (painel npe-frotakm).

Mesma regra do botão "Atualizar dados" do dashboard:
- aba "Acompanhamento KM" (ou a primeira), linha de cabeçalho com a coluna "Placa";
- semana de cada linha: colunas "DATA INICIAL"/"DATA FINAL" ou "Semana (início)"/"SEMANA (FINAL)"
  (uma planilha pode ter várias semanas); sem essas datas: datas escritas nos títulos "KM inicial DATA: dd/mm/aa" e "KM final DATA dd/mm/aa"
  (sem data no título: coluna "SEMANA (FINAL)" como início e +6 dias como fim);
- aba DADOS = cadastro (placa, motorista, KM franquia), gravado em "cadastro";
- a semana nova entra no histórico; a mesma semana (mesma data de início) é substituída.
"""
import datetime as dt, glob, json, os, re, sys
import zipfile
import openpyxl

APP_ID, APP_VERSAO = 'npe-frotakm', '1.25.0'
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARQ = os.path.join(RAIZ, 'dados.json')


def data_titulo(v):
    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', str(v or ''))
    if not m:
        return None
    y = int(m[3]) + (2000 if int(m[3]) < 100 else 0)
    return dt.date(y, int(m[2]), int(m[1])).isoformat()


def data_celula(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return data_titulo(v)


def numero(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    t = str(v or '').strip().replace('.', '').replace(',', '.')
    try:
        return float(t) if t else None
    except ValueError:
        return None


def cabecalho(rows):
    hi = next((i for i, r in enumerate(rows) if any(isinstance(c, str) and c.strip().lower() == 'placa' for c in r)), None)
    H = [str(c or '').strip().lower() for c in rows[hi]] if hi is not None else []
    col = lambda k: next((i for i, h in enumerate(H) if (k in h if isinstance(k, str) else k.search(h))), -1)
    return hi, H, col


def txt(v):
    return str(v if v is not None else '').strip()


def mat_norm(v):
    """matrícula sem zeros à esquerda ('007581' e 7581 são a mesma)."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = txt(v)
    return t.lstrip('0') or ('0' if t else '')


def unicos(vals, sep):
    out = []
    for v in vals:
        for p in str(v or '').split(sep.strip()):
            p = p.strip()
            if p and p.upper() not in (x.upper() for x in out):
                out.append(p)
    return sep.join(out)


KM_SALTO = 100  # salto maior que isso entre motoristas da mesma placa = conferir


def juntar_placa(regs):
    """motoristas que dividem a mesma placa ficam juntos: uma linha por veículo
    (nomes juntos; KM inicial = o menor, KM final = o maior)."""
    m = {}
    for r in regs:
        o = m.get(r['placa'])
        if o is None:
            m[r['placa']] = dict(r)
            continue
        if None not in (o['ki'], o['kf'], r['ki'], r['kf']) and (r['ki'] - o['kf'] > KM_SALTO or o['ki'] - r['kf'] > KM_SALTO):
            o['div'] = True  # KM dos motoristas não se encaixam: o painel mostra "Verificar KM"
            o['obs'] = unicos([o['obs'], 'KM diferentes entre os motoristas desta placa: confira a planilha'], ' | ')
        ki = [x for x in (o['ki'], r['ki']) if x is not None]
        kf = [x for x in (o['kf'], r['kf']) if x is not None]
        o['ki'] = min(ki) if ki else None
        o['kf'] = max(kf) if kf else None
        o['resp'] = unicos([o['resp'], r['resp']], ' / ')
        o['obs'] = unicos([o['obs'], r['obs']], ' | ')
        o['conf'] = unicos([o['conf'], r['conf']], ' / ')
        o['fq'] = o.get('fq') or r.get('fq')
    return list(m.values())


def ler_cadastro(wb):
    """Aba DADOS: motorista, placa, KM franquia e matrícula. Placa repetida = motoristas do mesmo veículo."""
    ws = next((w for w in wb.worksheets if w.title.strip().lower() == 'dados'), None)
    if ws is None:
        return []
    rows = list(ws.iter_rows(values_only=True))
    hi, H, col = cabecalho(rows)
    if hi is None:
        return []
    cP, cM, cQ, cMat = col('placa'), col(re.compile('motorista|respons')), col('franquia'), col('matr')
    cad = []
    for r in rows[hi + 1:]:
        cel = lambda c: r[c] if 0 <= c < len(r) else None
        p = txt(cel(cP)).upper()
        if not p:
            continue
        q = numero(cel(cQ)) if cQ >= 0 else None
        mt = mat_norm(cel(cMat)) if cMat >= 0 else ''
        cad.append({'placa': p, 'resp': txt(cel(cM)) if cM >= 0 else '', 'fq': q if q and q > 0 else None,
                    'mats': [mt] if mt else []})
    por = {}
    for c in cad:  # uma entrada por placa
        o = por.get(c['placa'])
        if o is None:
            por[c['placa']] = dict(c, mats=list(c['mats']))
        else:
            o['resp'] = unicos([o['resp'], c['resp']], ' / ')
            o['fq'] = o['fq'] or c['fq']
            o['mats'] += [m for m in c['mats'] if m not in o['mats']]
    for o in por.values():
        if not o['mats']:
            del o['mats']
    return list(por.values()), cad


def ler(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    cadastro, linhas_cad = ler_cadastro(wb)
    por_resp = {c['resp'].strip().upper(): c for c in linhas_cad if c['resp']}  # nome de cada motorista -> placa
    por_placa = {c['placa']: c for c in cadastro}
    ws = next((w for w in wb.worksheets if 'acompanhamento' in w.title.lower()), wb.worksheets[0])
    rows = list(ws.iter_rows(values_only=True))
    hi, H, col = cabecalho(rows)
    if hi is None:
        raise ValueError('não encontrei a coluna "Placa"')
    cP, cR, cI, cF, cO, cC, cQ = (col('placa'), col('respons'), col('km inicial'), col('km final'),
                                  col('observa'), col('conferido'), col('franquia'))
    cS, cSI = col(re.compile(r'semana.*final')), col(re.compile(r'semana.*in[ií]cio'))
    cDI = H.index('data inicial') if 'data inicial' in H else -1
    cDF = H.index('data final') if 'data final' in H else -1
    if cI < 0 or cF < 0:
        raise ValueError('não encontrei as colunas "KM inicial" e "KM final"')
    ini_cab, fim_cab = data_titulo(rows[hi][cI]), data_titulo(rows[hi][cF])
    mais = lambda iso, n: (dt.date.fromisoformat(iso) + dt.timedelta(days=n)).isoformat()
    grupos = {}
    for r in rows[hi + 1:]:
        cel = lambda c: r[c] if 0 <= c < len(r) else None
        resp = txt(cel(cR)) if cR >= 0 else ''
        cad = por_resp.get(resp.upper())
        p = txt(cel(cP)).upper()
        if (not p or p.startswith('#')) and cad:
            p = cad['placa']  # placa vem do PROCV da aba DADOS
        if not p or p.startswith('#'):
            continue
        ki, kf = numero(cel(cI)), numero(cel(cF))
        s_fim = data_celula(cel(cS)) if cS >= 0 else None
        if ki is None and kf is None and not s_fim and cSI >= 0:
            continue  # linha-modelo no fim da tabela
        ini = data_celula(cel(cDI)) if cDI >= 0 else None
        fim = data_celula(cel(cDF)) if ini and cDF >= 0 else None
        if ini:
            fim = fim or mais(ini, 6)
        else:
            s_ini = data_celula(cel(cSI)) if cSI >= 0 else None
            if s_ini and s_fim and s_ini <= s_fim <= mais(s_ini, 13):
                ini, fim = s_ini, s_fim  # Semana (início) -> SEMANA (FINAL)
            else:
                ini, fim = ini_cab, fim_cab
                if not ini and s_fim:
                    ini, fim = s_fim, mais(s_fim, 6)
        fq = numero(cel(cQ)) if cQ >= 0 else None
        if not (fq and fq > 0):
            fq = (por_placa.get(p) or {}).get('fq')
        g = grupos.setdefault(ini or '', {'ini': ini, 'fim': fim, 'registros': []})
        g['registros'].append({'placa': p, 'resp': resp or (por_placa.get(p) or {}).get('resp', ''),
                               'ki': ki, 'kf': kf, 'obs': txt(cel(cO)) if cO >= 0 else '',
                               'conf': txt(cel(cC)) if cC >= 0 else '', 'fq': fq})
    if not grupos:
        raise ValueError('nenhuma placa preenchida')
    for g in grupos.values():
        g['registros'] = juntar_placa(g['registros'])
    return list(grupos.values()), cadastro


def main():
    base = {'semanas': []}
    if os.path.exists(ARQ):
        with open(ARQ, encoding='utf-8') as f:
            base = json.load(f)
    if base.get('app') not in (None, APP_ID):
        sys.exit('dados.json é de outro painel: ' + str(base.get('app')))
    semanas = {s.get('ini') or '': s for s in base.get('semanas', [])}
    arquivos = sorted(glob.glob(os.path.join(RAIZ, 'planilha', '*.xlsx')), key=os.path.getmtime)
    arquivos = [a for a in arquivos if not os.path.basename(a).startswith('~$')]  # ignora arquivo temporário do Excel
    validos = [a for a in arquivos if zipfile.is_zipfile(a)]
    for a in sorted(set(arquivos) - set(validos)):
        print(f"::warning::{os.path.basename(a)} não é uma planilha do Excel de verdade (parece um atalho do OneDrive/SharePoint). Ignorado; o dados.json não mudou.")
    arquivos = validos
    if not arquivos:
        print('Nenhuma planilha válida em planilha/. Nada a fazer.')
        return
    cadastro = base.get('cadastro') or []
    for a in arquivos:
        sems, cad = ler(a)
        if cad:
            cadastro = cad
        for s in sems:
            semanas[s['ini'] or ''] = s
            print(f"{os.path.basename(a)}: semana {s['ini']} a {s['fim']}, {len(s['registros'])} veículos")
    novas = sorted(semanas.values(), key=lambda s: s.get('ini') or '')
    if novas == base.get('semanas') and cadastro == (base.get('cadastro') or []):
        print('Nada mudou no dados.json.')
        return
    out = {'app': APP_ID, 'versao': APP_VERSAO,
           'atualizado': dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'),
           'cadastro': cadastro, 'semanas': novas}
    with open(ARQ, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
        f.write('\n')
    print('dados.json atualizado.')


if __name__ == '__main__':
    main()
