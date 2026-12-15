"""Atualiza dados.json a partir das planilhas em planilha/*.xlsx (painel npe-frotakm).

Mesma regra do botão "Atualizar dados" do dashboard:
- aba "Acompanhamento KM" (ou a primeira), linha de cabeçalho com a coluna "Placa";
- semana = colunas "DATA INICIAL" e "DATA FINAL" de cada linha (modelo novo; uma planilha pode ter várias semanas);
  sem essas datas: datas escritas nos títulos "KM inicial DATA: dd/mm/aa" e "KM final DATA dd/mm/aa"
  (sem data no título: coluna "SEMANA (FINAL)" como início e +6 dias como fim);
- a semana nova entra no histórico; a mesma semana (mesma data de início) é substituída.
"""
import datetime as dt, glob, json, os, re, sys
import zipfile
import openpyxl

APP_ID, APP_VERSAO = 'npe-frotakm', '1.15.0'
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


def ler(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = next((w for w in wb.worksheets if 'acompanhamento' in w.title.lower()), wb.worksheets[0])
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows) if any(isinstance(c, str) and c.strip().lower() == 'placa' for c in r)), None)
    if hi is None:
        raise ValueError('não encontrei a coluna "Placa"')
    H = [str(c or '').strip().lower() for c in rows[hi]]
    col = lambda k: next((i for i, h in enumerate(H) if k in h), -1)
    cP, cR, cI, cF, cO, cC = col('placa'), col('respons'), col('km inicial'), col('km final'), col('observa'), col('conferido')
    cDI = H.index('data inicial') if 'data inicial' in H else -1
    cDF = H.index('data final') if 'data final' in H else -1
    cS = next((i for i, h in enumerate(H) if re.search(r'semana.*final', h)), -1)
    if cI < 0 or cF < 0:
        raise ValueError('não encontrei as colunas "KM inicial" e "KM final"')
    ini_cab, fim_cab = data_titulo(rows[hi][cI]), data_titulo(rows[hi][cF])
    grupos = {}
    for r in rows[hi + 1:]:
        p = r[cP] if cP < len(r) else None
        if p is None or not str(p).strip():
            continue
        cel = lambda c: r[c] if 0 <= c < len(r) else None
        ini = data_celula(cel(cDI)) if cDI >= 0 else None
        fim = data_celula(cel(cDF)) if ini and cDF >= 0 else None
        if ini and not fim:
            fim = (dt.date.fromisoformat(ini) + dt.timedelta(days=6)).isoformat()
        if not ini:
            ini, fim = ini_cab, fim_cab
        if not ini and cS >= 0:
            ini = data_celula(r[cS])
            fim = (dt.date.fromisoformat(ini) + dt.timedelta(days=6)).isoformat() if ini else None
        txt = lambda c: str(cel(c) if cel(c) is not None else '').strip()
        g = grupos.setdefault(ini or '', {'ini': ini, 'fim': fim, 'registros': []})
        g['registros'].append({'placa': str(p).strip().upper(), 'resp': txt(cR), 'ki': numero(r[cI]),
                               'kf': numero(r[cF]), 'obs': txt(cO), 'conf': txt(cC)})
    if not grupos:
        raise ValueError('nenhuma placa preenchida')
    return list(grupos.values())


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
    for a in arquivos:
        for s in ler(a):
            semanas[s['ini'] or ''] = s
            print(f"{os.path.basename(a)}: semana {s['ini']} a {s['fim']}, {len(s['registros'])} veículos")
    novas = sorted(semanas.values(), key=lambda s: s.get('ini') or '')
    if novas == base.get('semanas'):
        print('Nada mudou no dados.json.')
        return
    out = {'app': APP_ID, 'versao': APP_VERSAO,
           'atualizado': dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'),
           'semanas': novas}
    with open(ARQ, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
        f.write('\n')
    print('dados.json atualizado.')


if __name__ == '__main__':
    main()
