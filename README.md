# ALERTA · EMBARQUES — Dashboard

## Como abrir no VS Code

1. Extraia o arquivo ZIP em uma pasta de sua preferência
2. Abra o VS Code
3. Vá em **File → Open Folder** e selecione a pasta extraída
4. Instale a extensão **"Live Server"** (se não tiver):
   - Clique no ícone de extensões (Ctrl+Shift+X)
   - Pesquise "Live Server" (por Ritwick Dey)
   - Clique em Install
5. Com o arquivo `dashboard.html` aberto, clique em **"Go Live"** no canto inferior direito
6. O dashboard abre automaticamente no navegador

---

## Estrutura do projeto

```
dashboard/
├── dashboard.html    ← arquivo principal (tudo em um só arquivo)
└── README.md         ← este arquivo
```

---

## Como funciona o Dashboard

### Filtros no topo

| Filtro | Função |
|--------|--------|
| **Criticidade** | Clique em "Urgente Max", "Urgente", "Crítico" ou "Estoque OK" para filtrar. Clique em "Todos" para voltar ao geral |
| **Destino** | Dropdown com múltipla seleção — marque/desmarque um ou mais destinos |
| **Botão ✕** | Limpa **todos** os filtros de uma vez |

> Todos os filtros funcionam juntos: você pode combinar Criticidade + Destino + Busca.

---

### Cards de KPI (linha superior)

Mostra a contagem de cada criticidade **dentro do filtro ativo**.

---

### Painel esquerdo — Top Origem / Motivos de Atraso

- **Unidade com mais cargas** (coluna ORIGEM) sempre aparece em destaque
- **Motivos de Atraso** listados em ordem decrescente com barra proporcional
- Se um filtro estiver ativo, reflete só os dados filtrados

---

### Painel direito — Ranking por Responsável

- Baseado na coluna **PROGRAMADOR**
- Tags coloridas mostram quantos embarques de cada criticidade cada responsável tem
- Clique em um card para filtrar a tabela por aquele responsável

---

### SPES — Visão Completa (tabela)

- Exibe todas as colunas da planilha no estilo do dashboard da referência
- **Campo de busca**: busca em todos os campos (SPE, origem, destino, transportadora, OBS…)
- **Colunas clicáveis**: clique no cabeçalho para ordenar crescente/decrescente
- **Paginação**: 20 registros por página

---

## Como atualizar os dados

O arquivo HTML contém os dados embarcados diretamente no JavaScript (variável `RAW` na linha ~370).

Para atualizar com uma nova versão da planilha:

1. Gere o JSON com o script Python abaixo (ou peça ao Claude novamente)
2. Substitua o conteúdo entre `const RAW = [` e `];` no HTML

### Script de atualização (Python)

```python
import openpyxl, json, datetime

def exportar_json(caminho_xlsx, saida_json="data.json"):
    wb = openpyxl.load_workbook(caminho_xlsx, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    data = []
    for row in rows[2:]:  # pula linha 1 (título) e linha 2 (cabeçalho)
        if not row[0]:
            continue
        embarque = row[8]
        if isinstance(embarque, datetime.datetime):
            embarque_str = embarque.strftime('%Y-%m-%d')
        else:
            embarque_str = str(embarque) if embarque else ''
        data.append({
            'programador':    str(row[0]) if row[0] else '',
            'criticidade':    str(row[1]) if row[1] else '',
            'origem':         str(row[2]) if row[2] else '',
            'destino':        str(row[3]) if row[3] else '',
            'spe':            str(row[4]) if row[4] else '',
            'ravex':          str(row[5]) if row[5] else '',
            'km':             str(row[6]) if row[6] else '',
            'status_fabrica': str(row[7]) if row[7] else '',
            'embarque':       embarque_str,
            'motivo_atraso':  str(row[9]) if row[9] else '',
            'obs':            str(row[10]) if row[10] else '',
            'transporte':     str(row[11]) if row[11] else '',
        })
    with open(saida_json, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False)
    print(f"Exportados {len(data)} registros para {saida_json}")
    return data

# Uso:
exportar_json("STATUS_AB_-_21_05.xlsx")
```

---

## Cores por criticidade

| Criticidade | Cor |
|-------------|-----|
| URGENTE MAX | 🔴 Vermelho vivo |
| URGENTE | 🟠 Laranja |
| CRITICO | 🟡 Amarelo |
| ESTOQUE OK | 🟢 Verde |

---

## Requisitos

Nenhum servidor necessário — é um arquivo HTML puro. Funciona com:
- Live Server (VS Code)
- Qualquer navegador moderno (Chrome, Edge, Firefox)
- Conexão com internet apenas para carregar as fontes Google Fonts (opcional)

---

## Datas dos Arquivos

| Arquivo         | Última Modificação    |
|-----------------|----------------------|
| atualizar_dash  | 26/05/2026 11:39:27  |
| dashboard.html  | 26/05/2026 12:22:41  |
| backup_25-05    | 25/05/2026 11:35:30  |
| fix.py          | 26/05/2026 11:42:42  |
| historico_spe   | 26/05/2026 02:06:27  |
| README.md       | 21/05/2026 16:06:06  |
