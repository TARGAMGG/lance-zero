"""Atualiza a base do Lance Zero (data/*.json).

Ordem de prioridade:
1. API da administradora (quando EMBRACON_API_URL e EMBRACON_API_TOKEN estiverem configurados como secrets no GitHub).
2. Arquivos do mês colocados na pasta entrada/ (planilha do simulador .xlsx, relatório de assembleias .html,
   simulador de contempladas .html). Ninguém edita fórmula: basta subir o arquivo e o robô converte.

Roda todo dia pelo GitHub Actions (.github/workflows/atualizar.yml) e o Vercel publica sozinho.
"""
import json, os, re, sys, glob, urllib.request

DATA = os.path.join(os.path.dirname(__file__), '..', 'data')
ENTRADA = os.path.join(os.path.dirname(__file__), '..', 'entrada')


def salvar(nome, obj):
    with open(os.path.join(DATA, nome), 'w', encoding='utf-8') as f:
        json.dump(obj, f, ensure_ascii=False, separators=(',', ':'))
    print('atualizado', nome)


def via_api():
    url, tok = os.environ.get('EMBRACON_API_URL'), os.environ.get('EMBRACON_API_TOKEN')
    if not (url and tok):
        return False
    def get(path):
        req = urllib.request.Request(url.rstrip('/') + path, headers={'Authorization': 'Bearer ' + tok})
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    # Os caminhos abaixo serão ajustados quando a documentação da API chegar (kit do parceiro).
    grupos = get('/grupos')
    assembleias = get('/assembleias')
    salvar('grupos.json', normalizar_grupos_api(grupos))
    salvar('assembleias.json', {'fonte': 'API Embracon', 'grupos': assembleias})
    return True


def normalizar_grupos_api(lista):
    return lista  # placeholder: mapeia os campos da API para o formato de data/grupos.json


def via_planilha(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb['Guia de Opções']
    tipo = {'Imóvel': 'I', 'Auto': 'A', 'Pesados': 'P'}
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or r[0] not in tipo:
            continue
        try:
            out.append({'t': tipo[r[0]], 'g': str(r[1]), 'fx': r[2] or '', 'pz': int(r[3]), 'pr': int(r[4]), 'pl': r[6] or '',
                        'adm': round(float(r[8]), 4), 'fr': round(float(r[9]), 4), 'lm': round(float(r[10] or 0), 4),
                        'cr': round(float(r[13])), 'pcs': round(float(r[17]), 2), 'pss': round(float(r[18]), 2),
                        'red': float(r[20] or 1), 'emb': float(r[21] or 0), 'lf': float(r[23] or 0)})
        except (TypeError, ValueError):
            continue
    salvar('grupos.json', out)


def via_relatorio(path):
    html = open(path, encoding='utf-8', errors='ignore').read()
    m = re.search(r'<script[^>]*>\s*(\[\s*\{\s*"grupo".*?\])\s*;?\s*</script>', html, re.S)
    if not m:
        print('relatório sem dados de grupos'); return
    n = lambda s: None if s in ('—', '-', None, '') else float(str(s).replace(',', '.'))
    i = lambda s: int(float(str(s).replace('.', ''))) if s not in (None, '', '—') else 0
    G = []
    for g in json.loads(m.group(1)):
        G.append({'g': g['grupo'], 'p': g['produto'], 'fx': g['faixa_credito'], 'part': i(g['participantes']), 'pr': i(g['prazo_restante']),
                  'm': [[x['rotulo'], x['ofertas_ll'], x['contempl_ll'], n(x['menor_ll']), n(x['maior_ll']), x['ofertas_lf'], x['contempl_lf'],
                         x['ofertas_ls'], x['contempl_ls']] for x in g['meses']]})
    titulo = re.search(r'<title>(.*?)</title>', html)
    salvar('assembleias.json', {'fonte': titulo.group(1) if titulo else 'Relatório de assembleias', 'grupos': G})


def via_contempladas(path):
    html = open(path, encoding='utf-8', errors='ignore').read()
    i = html.find('[{"id":1,')
    if i < 0:
        print('simulador de contempladas sem lista'); return
    dep = 0
    for j in range(i, len(html)):
        if html[j] == '[': dep += 1
        elif html[j] == ']':
            dep -= 1
            if dep == 0: break
    L = [c for c in json.loads(html[i:j + 1]) if c.get('credito')]
    salvar('contempladas.json', {'fonte': os.path.basename(path), 'cartas': [
        {'id': c['id'], 't': c['categoria'], 'cr': c['credito'], 'en': c['entrada'], 'n': c['parcelas'], 'vp': c['valorParcela'].replace('\xa0', ' '),
         'sd': c['saldo'], 'adm': c['administradora'], 'st': c['status'], 'tt': c.get('taxaTransf', 0)} for c in L]})


if __name__ == '__main__':
    if via_api():
        sys.exit(0)
    for f in glob.glob(os.path.join(ENTRADA, '*')):
        low = f.lower()
        if low.endswith('.xlsx'): via_planilha(f)
        elif 'contemplad' in low or 'secund' in low: via_contempladas(f)
        elif low.endswith('.html'): via_relatorio(f)
