import os
import time
from datetime import datetime
import re

DASHBOARD_HTML = 'dashboard.html'
STATUS_AB = '../STATUS AB.xlsx'
BBOG = '../BBOG6616 - SPE Historico.xlsx'

# Função para obter a data de modificação formatada
def get_mod_date(path):
    if not os.path.exists(path):
        return 'Arquivo não encontrado'
    dt = datetime.fromtimestamp(os.path.getmtime(path))
    return dt.strftime('%d/%m/%Y %H:%M')

def atualiza_html(status_ab_data, bbog_data):
    with open(DASHBOARD_HTML, 'r', encoding='utf-8') as f:
        html = f.read()
    html_novo = re.sub(
        r'(<span style="font-size:10px;color:var\(--muted\);">)[^<]*(</span>)',
        fr'\1STATUS AB: {status_ab_data} | BBOG: {bbog_data}\2',
        html,
        count=1
    )
    with open(DASHBOARD_HTML, 'w', encoding='utf-8') as f:
        f.write(html_novo)
    print(f"Dashboard atualizado: STATUS AB: {status_ab_data} | BBOG: {bbog_data}")

last_status_ab = None
last_bbog = None

print('Monitorando datas dos arquivos... (Ctrl+C para parar)')
while True:
    status_ab_data = get_mod_date(STATUS_AB)
    bbog_data = get_mod_date(BBOG)
    if status_ab_data != last_status_ab or bbog_data != last_bbog:
        atualiza_html(status_ab_data, bbog_data)
        last_status_ab = status_ab_data
        last_bbog = bbog_data
    else:
        print(f'Nenhuma alteração detectada. STATUS AB: {status_ab_data} | BBOG: {bbog_data}')
    time.sleep(600)  # 10 minutos
