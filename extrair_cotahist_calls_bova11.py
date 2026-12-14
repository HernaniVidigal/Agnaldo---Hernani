#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extrai dos arquivos COTAHIST da B3 os dados para replicar em 2020–2025 o TCC de Santos (2022),
"Derivativos: a operação de venda coberta de opções de compra durante a pandemia" (calls de BOVA11).

O que faz
  1. Lê os arquivos anuais COTAHIST_A2019.ZIP ... COTAHIST_A2025.ZIP (ou os .TXT). São os mesmos do caso Debona.
  2. Separa o fechamento diário do BOVA11 (mercado à vista, TPMERC 010) de 01/07/2019 a 31/12/2025.
  3. Monta o calendário a partir dos pregões reais:
       - vencimento mensal: 3ª segunda-feira até abr/2021 (sem pregão -> pregão seguinte);
         3ª sexta-feira a partir de mai/2021 (sem pregão -> pregão anterior); fev/2021 = 22/02/2021;
         se o DATVEN das calls do mês for outro, usa o DATVEN;
       - venda inicial: 1º pregão de 2020;
       - rolagem: último pregão antes de cada vencimento (recompra a série que vence e vende a do mês seguinte);
       - fim de ano: último pregão de cada ano (marcação da call em aberto).
  4. Separa as calls mensais de BOVA11 (TPMERC 070, letras A a L, sem as semanais W1–W5) nessas datas:
       - série que vence: strikes entre FAIXA_MIN e FAIXA_MAX do BOVA11 na data em que foi vendida;
       - série a vender: strikes entre FAIXA_MIN e FAIXA_MAX do BOVA11 no dia.
     Também guarda a série que vence nos 2 pregões anteriores a cada rolagem (para quando a call vendida não negocia no dia).
  5. Grava "dados_para_colar_tcc.xlsx" com as abas BOVA11, Calls, Calls dias anteriores e Datas, na ordem de colunas
     da planilha de coleta. Opcional (--cdi): baixa o CDI diário do Banco Central.

Uso
  python3 extrair_cotahist_calls_bova11.py --pasta "C:/dados/cotahist"
  python3 extrair_cotahist_calls_bova11.py COTAHIST_A2019.ZIP ... COTAHIST_A2025.ZIP --cdi --faixa-max 1.40

Requer Python 3.8+ e, para gravar .xlsx, o pacote openpyxl (pip install openpyxl). Sem openpyxl, grava .csv (";" e vírgula decimal).
"""
import argparse, csv, datetime as dt, glob, io, json, os, re, sys, urllib.request, zipfile

INICIO_BOVA = dt.date(2019, 7, 1)
INICIO_CALLS = dt.date(2019, 12, 1)
FIM = dt.date(2025, 12, 31)
ANOS = range(2020, 2026)
EXCECOES = {(2021, 2): dt.date(2021, 2, 22)}
LETRAS = 'ABCDEFGHIJKL'
MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez']
CAB_CALLS = ['Data', 'Código', 'Strike', 'Vencimento', 'Fechamento', 'Preço médio', 'Melhor oferta de compra',
             'Melhor oferta de venda', 'Nº de negócios', 'Quantidade', 'Volume (R$)']


def linhas_cotahist(caminho):
    if caminho.lower().endswith('.zip'):
        with zipfile.ZipFile(caminho) as z:
            for nome in z.namelist():
                with z.open(nome) as f:
                    for linha in io.TextIOWrapper(f, encoding='latin-1'):
                        yield linha
    else:
        with open(caminho, encoding='latin-1') as f:
            for linha in f:
                yield linha


def num(txt, dec=2):
    txt = txt.strip()
    return int(txt) / (10 ** dec) if txt else 0.0


def data8(txt):
    txt = txt.strip()
    return dt.date(int(txt[:4]), int(txt[4:6]), int(txt[6:8])) if txt and txt != '99991231' else None


def semanal(codigo):
    return re.search(r'W\d$', codigo) is not None


def janela(d):
    """Datas que podem ser de coleta: dias 7 a 24 (vencimentos e véspera), fim de dezembro e início de 2020."""
    return 7 <= d.day <= 24 or (d.month == 12 and d.day >= 20) or (d.year == 2020 and d.month == 1)


def ler(arquivos):
    bova, calls = {}, []
    for arq in arquivos:
        print(f'Lendo {os.path.basename(arq)} ...', flush=True)
        for ln in linhas_cotahist(arq):
            if not ln.startswith('01'):
                continue
            codneg = ln[12:24].strip()
            if not codneg.startswith('BOVA'):
                continue
            d = data8(ln[2:10])
            if d is None or d < INICIO_BOVA or d > FIM:
                continue
            tpmerc = ln[24:27]
            if tpmerc == '010' and codneg == 'BOVA11':
                bova[d] = num(ln[108:121])
            elif tpmerc == '070' and d >= INICIO_CALLS and janela(d) and codneg[4:5] in LETRAS and not semanal(codneg):
                calls.append((d, codneg, num(ln[188:201]), data8(ln[202:210]), num(ln[108:121]), num(ln[95:108]),
                              num(ln[121:134]), num(ln[134:147]), int(ln[147:152] or 0), int(ln[152:170] or 0), num(ln[170:188])))
    return bova, calls


def terceira(y, m, wd):
    d = dt.date(y, m, 1)
    while d.weekday() != wd:
        d += dt.timedelta(days=1)
    return d + dt.timedelta(days=14)


def calendario(pregoes, calls):
    pregoes = sorted(pregoes)
    conj = set(pregoes)
    datven = {}
    for c in calls:
        if c[3]:
            chave = (c[3].year, c[3].month)
            if LETRAS[c[3].month - 1] == c[1][4]:
                datven.setdefault(chave, {}).setdefault(c[3], 0)
                datven[chave][c[3]] += 1
    ajustes = []

    def venc(y, m):
        if terceira(y, m, 4) > pregoes[-1]:
            # mês posterior ao último pregão dos arquivos (ex.: jan/2026): usa o DATVEN das calls ou a 3ª sexta-feira
            if (y, m) in datven:
                return max(datven[(y, m)].items(), key=lambda x: x[1])[0]
            return terceira(y, m, 4)
        if (y, m) in EXCECOES:
            d = EXCECOES[(y, m)]
        elif (y, m) < (2021, 5):
            d = terceira(y, m, 0)
            while d not in conj and d <= pregoes[-1]:
                d += dt.timedelta(days=1)
        else:
            d = terceira(y, m, 4)
            while d not in conj and d >= pregoes[0]:
                d -= dt.timedelta(days=1)
        if (y, m) in datven:
            moda = max(datven[(y, m)].items(), key=lambda x: x[1])[0]
            if moda != d:
                ajustes.append(f'vencimento de {MESES[m-1]}/{y}: regra {d:%d/%m/%Y}, DATVEN das calls {moda:%d/%m/%Y} (usado)')
                d = moda
        return d

    def anterior(d):
        ant = [p for p in pregoes if p < d]
        return ant[-1] if ant else None

    linhas = []
    ini = min(p for p in pregoes if p.year == 2020)
    linhas.append(dict(tipo='Venda inicial', data=ini, rec=None, venc_rec=None, vendida_em=None, ven=(2020, 1), venc_ven=venc(2020, 1)))
    venda_ant = ini
    for y in ANOS:
        for m in range(1, 13):
            v = venc(y, m)
            r = anterior(v)
            y2, m2 = (y + 1, 1) if m == 12 else (y, m + 1)
            v2 = venc(y2, m2)
            linhas.append(dict(tipo='Rolagem', data=r, rec=(y, m), venc_rec=v, vendida_em=venda_ant, ven=(y2, m2), venc_ven=v2))
            venda_ant = r
            if m == 12:
                fim_ano = max(p for p in pregoes if p.year == y)
                linhas.append(dict(tipo='Fim de ano', data=fim_ano, rec=(y2, m2), venc_rec=v2, vendida_em=r, ven=None, venc_ven=None))
    for i, l in enumerate(linhas, start=1):
        l['n'] = i
    return linhas, ajustes, anterior


def rotulo(ym):
    if not ym:
        return '—'
    y, m = ym
    return f'BOVA{LETRAS[m-1]}… ({MESES[m-1]}/{str(y)[2:]})'


def baixar_cdi(inicio, fim):
    url = ('https://api.bcb.gov.br/dados/serie/bcdata.sgs.12/dados?formato=json'
           f'&dataInicial={inicio:%d/%m/%Y}&dataFinal={fim:%d/%m/%Y}')
    print('Baixando CDI (SGS 12) do Banco Central ...', flush=True)
    with urllib.request.urlopen(url, timeout=60) as r:
        dados = json.load(r)
    return [(dt.datetime.strptime(x['data'], '%d/%m/%Y').date(), float(x['valor'])) for x in dados]


def selecionar(linhas, bova, calls, fmin, fmax, anterior, n_ant):
    por_data = {}
    for c in calls:
        por_data.setdefault(c[0], []).append(c)
    sel, extras = [], []
    for l in linhas:
        s_dia = bova.get(l['data'])
        s_venda = bova.get(l['vendida_em']) if l['vendida_em'] else None
        l['s_dia'], l['s_venda'] = s_dia, s_venda
        l['n_rec'] = l['n_ven'] = 0
        do_dia = por_data.get(l['data'], [])
        if l['rec'] and s_venda:
            kmin, kmax = s_venda * fmin, s_venda * fmax
            l['faixa_rec'] = (kmin, kmax)
            esc = [c for c in do_dia if c[3] == l['venc_rec'] and kmin <= c[2] <= kmax]
            l['n_rec'] = len(esc); sel += esc
            if l['tipo'] == 'Rolagem':
                d = l['data']
                for k in range(n_ant):
                    d = anterior(d)
                    if d is None:
                        break
                    ex = [c for c in por_data.get(d, []) if c[3] == l['venc_rec'] and kmin <= c[2] <= kmax]
                    extras += [(l['data'],) + c for c in ex]
        if l['ven'] and s_dia:
            kmin, kmax = s_dia * fmin, s_dia * fmax
            l['faixa_ven'] = (kmin, kmax)
            esc = [c for c in do_dia if c[3] == l['venc_ven'] and kmin <= c[2] <= kmax]
            l['n_ven'] = len(esc); sel += esc
    sel.sort(key=lambda c: (c[0], c[3], c[2], c[1]))
    extras.sort(key=lambda c: (c[0], c[1], c[3], c[2]))
    return sel, extras


def gravar(saida, bova, sel, extras, linhas, ajustes, cdi):
    cab_dat = ['Nº', 'Tipo', 'Data', 'Série que vence', 'Vencimento', 'Vendida em', 'BOVA11 na venda', 'Strike mín.', 'Strike máx.',
               'Série a vender', 'Vencimento', 'BOVA11 no dia', 'Strike mín.', 'Strike máx.', 'Calls série que vence', 'Calls série a vender']
    reg_dat = []
    for l in linhas:
        fr, fv = l.get('faixa_rec'), l.get('faixa_ven')
        reg_dat.append([l['n'], l['tipo'], l['data'], rotulo(l['rec']), l['venc_rec'], l['vendida_em'], l['s_venda'],
                        round(fr[0], 2) if fr else None, round(fr[1], 2) if fr else None, rotulo(l['ven']), l['venc_ven'], l['s_dia'],
                        round(fv[0], 2) if fv else None, round(fv[1], 2) if fv else None,
                        l['n_rec'] if l['rec'] else None, l['n_ven'] if l['ven'] else None])
    abas = [('BOVA11', ['Data', 'Fechamento'], [[d, bova[d]] for d in sorted(bova)]),
            ('Calls', CAB_CALLS, [list(c) for c in sel]),
            ('Calls dias anteriores', ['Data de rolagem'] + CAB_CALLS, [list(c) for c in extras]),
            ('Datas', cab_dat, reg_dat)]
    if cdi:
        abas.append(('CDI', ['Data', 'CDI (% a.d.)'], [[d, v] for d, v in cdi]))
    if ajustes:
        abas.append(('Avisos', ['Aviso'], [[a] for a in ajustes]))
    try:
        from openpyxl import Workbook
        wb = Workbook()
        for i, (nome, cab, regs) in enumerate(abas):
            ws = wb.active if i == 0 else wb.create_sheet()
            ws.title = nome
            ws.append(cab)
            for r in regs:
                ws.append(r)
            for col in ws.iter_cols(min_row=2):
                for cel in col:
                    if isinstance(cel.value, dt.date):
                        cel.number_format = 'dd/mm/yyyy'
            for c in range(1, len(cab) + 1):
                ws.column_dimensions[chr(64 + c)].width = 15
        wb.save(saida)
        print(f'Arquivo gravado: {saida}')
    except ImportError:
        base = os.path.splitext(saida)[0]
        def fmt(v):
            if isinstance(v, dt.date): return v.strftime('%d/%m/%Y')
            if isinstance(v, float): return f'{v:.6f}'.rstrip('0').rstrip('.').replace('.', ',')
            return '' if v is None else str(v)
        for nome, cab, regs in abas:
            with open(f'{base}_{nome.replace(" ", "_")}.csv', 'w', newline='', encoding='utf-8-sig') as f:
                w = csv.writer(f, delimiter=';')
                w.writerow(cab)
                for r in regs: w.writerow([fmt(v) for v in r])
            print(f'Arquivo gravado: {base}_{nome}.csv (openpyxl não instalado)')


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('arquivos', nargs='*', help='arquivos COTAHIST (.ZIP ou .TXT)')
    ap.add_argument('--pasta', help='pasta com os arquivos COTAHIST')
    ap.add_argument('--saida', default='dados_para_colar_tcc.xlsx')
    ap.add_argument('--faixa-min', type=float, default=1.00, help='strike mínimo em fração do BOVA11 (padrão 1,00)')
    ap.add_argument('--faixa-max', type=float, default=1.35, help='strike máximo em fração do BOVA11 (padrão 1,35)')
    ap.add_argument('--dias-anteriores', type=int, default=2, help='pregões anteriores a cada rolagem para a série que vence (padrão 2)')
    ap.add_argument('--cdi', action='store_true', help='baixar também o CDI diário (SGS 12) do Banco Central')
    a = ap.parse_args()
    arquivos = list(a.arquivos)
    if a.pasta:
        arquivos += sorted(glob.glob(os.path.join(a.pasta, 'COTAHIST*')))
    if not arquivos:
        ap.error('informe os arquivos COTAHIST ou a pasta (--pasta)')
    bova, calls = ler(arquivos)
    if not bova:
        sys.exit('Nenhuma cotação do BOVA11 encontrada. Confira os arquivos.')
    linhas, ajustes, anterior = calendario(bova.keys(), calls)
    sel, extras = selecionar(linhas, bova, calls, a.faixa_min, a.faixa_max, anterior, a.dias_anteriores)
    cdi = []
    if a.cdi:
        try:
            cdi = baixar_cdi(dt.date(2020, 1, 1), FIM)
        except Exception as e:
            print(f'Não foi possível baixar o CDI ({e}). Baixe pelo link indicado na planilha.')
    gravar(a.saida, bova, sel, extras, linhas, ajustes, cdi)
    falta = [l for l in linhas if (l['rec'] and not l['n_rec']) or (l['ven'] and not l['n_ven'])]
    print(f'BOVA11: {len(bova)} pregões | datas de coleta: {len(linhas)} | calls selecionadas: {len(sel)} | '
          f'dias anteriores: {len(extras)} | datas incompletas: {len(falta)}')
    for t in ajustes:
        print('  aviso:', t)
    for l in falta:
        print(f'  data {l["data"]:%d/%m/%Y} ({l["tipo"]}): série que vence {l["n_rec"]}, série a vender {l["n_ven"]}')


if __name__ == '__main__':
    main()
