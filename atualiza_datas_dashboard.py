import os
from datetime import datetime

# Caminhos dos arquivos
DASHBOARD_HTML = 'dashboard.html'
STATUS_AB = '../STATUS AB.xlsx'
BBOG = '../BBOG6616 - SPE Historico.xlsx'

# Função para obter a data de modificação formatada
def get_mod_date(path):
    if not os.path.exists(path):
        return 'Arquivo não encontrado'
    dt = datetime.fromtimestamp(os.path.getmtime(path))
    return dt.strftime('%d/%m/%Y %H:%M')

# Datas dos arquivos
status_ab_data = get_mod_date(STATUS_AB)
bbog_data = get_mod_date(BBOG)

# Lê o HTML
with open(DASHBOARD_HTML, 'r', encoding='utf-8') as f:
    html = f.read()

# Atualiza apenas a linha das datas na barra superior
import re
html_novo = re.sub(
    r'(<span style="font-size:10px;color:var\(--muted\);">)[^<]*(</span>)',
    fr'\1STATUS AB: {status_ab_data} | BBOG: {bbog_data}\2',
    html,
    count=1
)

# Salva o HTML atualizado
with open(DASHBOARD_HTML, 'w', encoding='utf-8') as f:
    f.write(html_novo)

print(f"Datas atualizadas: STATUS AB: {status_ab_data} | BBOG: {bbog_data}")
