from pathlib import Path
from bs4 import BeautifulSoup
from email import policy
from email.parser import BytesParser

path = Path('Compilado') / 'Pedido.eml'
msg = BytesParser(policy=policy.default).parsebytes(path.read_bytes())
html = None
for part in msg.walk():
    if part.get_content_type() == 'text/html':
        html = part.get_content()
        break
soup = BeautifulSoup(html, 'lxml')
tabelas = soup.find_all('table')
print('tables', len(tabelas))
for idx, tabela in enumerate(tabelas[:10]):
    linhas = tabela.find_all('tr')
    print('TABLE', idx, 'rows', len(linhas))
    for j, tr in enumerate(linhas[:10]):
        cells = tr.find_all(['td','th'])
        print('row', j, [c.get_text(' ', strip=True) for c in cells])
    print('---')
