import re
from pathlib import Path

f = Path(r'C:\Users\bolivei2\Desktop\PASTAS\PLANTAO\DASHBOARD\CHAT_BOT_STATUS\dashboard\dashboard.html')
c = f.read_text(encoding='utf-8')

# Remove TODOS os blocos RAW declarados (const ou let)
c2 = re.sub(r'(const|let) RAW=\[.*?\];', '', c, flags=re.DOTALL)
c2 = re.sub(r"(const|let) TODAY='[^']*';", '', c2)

lines = c2.split('\n')
raws = [(i+1, l[:80]) for i,l in enumerate(lines) if 'RAW=' in l and ('const ' in l or 'let ' in l)]
print('RAW restantes:', raws)
f.write_text(c2, encoding='utf-8')
print('Salvo. Tamanho:', len(c2))