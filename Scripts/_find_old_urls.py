f = open(r'C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\netlify-site\blogpost.html', encoding='utf-8')
s = f.read()
f.close()
import re
matches = [(m.start(), s[max(0,m.start()-80):m.end()+80]) for m in re.finditer(r'fastidious-kitsune[^\s"\'<]+', s)]
for pos, ctx in matches:
    print(f'pos {pos}:', repr(ctx))
print('total:', len(matches))
