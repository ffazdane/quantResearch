import re
s = open(r'C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\netlify-site\blogpost.html', encoding='utf-8').read()
hits = re.findall(r'fastidious-kitsune[^\s"\'<]+', s)
print(hits)
print('count:', len(hits))
# Also do the fix and save
new_s = s.replace('https://fastidious-kitsune-12bc8a.netlify.app/', 'https://fazdane-research.netlify.app/dashboard')
new_s = new_s.replace('https://fastidious-kitsune-12bc8a.netlify.app', 'https://fazdane-research.netlify.app/dashboard')
new_s = new_s.replace('fastidious-kitsune-12bc8a.netlify.app', 'fazdane-research.netlify.app/dashboard')
open(r'C:\Users\KP9MWT\OneDrive - SPX Technologies\Desktop\Admin\Vibe Coding\Tickers\netlify-site\blogpost.html', 'w', encoding='utf-8').write(new_s)
# verify
remaining = re.findall(r'fastidious-kitsune[^\s"\'<]+', new_s)
print('remaining after fix:', remaining)
print('Done.')
