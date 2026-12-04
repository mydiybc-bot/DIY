"""平板外語食譜「📍 8號店專用」凍結版的讀寫小工具（2026-12-04 經營者「走方案 A」：不在門市食譜後台管理，改由 Claude Code 改）

用法（通行碼從 secrets.env 讀，不印出）：
  python3 s8.py list                         列出 8號店專用全部食譜
  python3 s8.py get  <id 或前 8 碼>           內容存到 暫存/i18n_claude/s8/<前8碼>.json
  python3 s8.py put  <id 或前 8 碼> <檔> "說明"  寫回（舊版自動存進 i18n_s8_hist）
  python3 s8.py new  <檔> "說明"               新增一支（名稱要以「8號店專用｜」開頭）
  python3 s8.py hist <id 或前 8 碼>            看舊版
  python3 s8.py restore <id 或前 8 碼> <row>   還原到某一版
  python3 s8.py off|on <id 或前 8 碼>          平板下架／重新上架
寫完要立刻推平板：python3 s8.py push
內容格式＝i18n_src 的原文 JSON（name、pres、cover、slides[{t 標題, h 內文 HTML, ings 食材…}]），改前先 get 一份看清楚。"""
import json, os, sys
from common import call, key, WORK

D = os.path.join(WORK, 's8'); os.makedirs(D, exist_ok=True)

def k():
    return key('I18N_PUT_KEY')

def full(x):
    if len(x) > 8:
        return x
    its = call('i18nS8', wkey=k(), op='list')['data']['items']
    hit = [i['id'] for i in its if i['id'].startswith(x.lower())]
    if len(hit) != 1:
        raise SystemExit('對不到唯一一支：%s' % x)
    return hit[0]

def out(r):
    if not r.get('ok'):
        raise SystemExit('失敗：%s' % (r.get('msg') or r))
    return r['data']

a = sys.argv[1:]
if not a or a[0] == 'list':
    for i in out(call('i18nS8', wkey=k(), op='list'))['items']:
        print(i['id'][:8], i['state'], i['slides'], i['name'])
elif a[0] == 'get':
    d = out(call('i18nS8', wkey=k(), op='get', id=full(a[1])))
    d['src'].pop('fp', None)
    p = os.path.join(D, d['id'][:8] + '.json'); json.dump(d['src'], open(p, 'w'), ensure_ascii=False, indent=1); print(p)
elif a[0] == 'put':
    print(out(call('i18nS8', wkey=k(), op='put', id=full(a[1]), src=json.load(open(a[2])), note=a[3] if len(a) > 3 else '', timeout=200)))
elif a[0] == 'new':
    print(out(call('i18nS8', wkey=k(), op='new', src=json.load(open(a[1])), note=a[2] if len(a) > 2 else '新增', timeout=200)))
elif a[0] == 'hist':
    for i in out(call('i18nS8', wkey=k(), op='hist', id=full(a[1])))['items']:
        print(i['row'], i['at'], i['note'])
elif a[0] == 'restore':
    print(out(call('i18nS8', wkey=k(), op='restore', id=full(a[1]), row=int(a[2]), timeout=200)))
elif a[0] in ('off', 'on'):
    print(out(call('i18nS8', wkey=k(), op='off', id=full(a[1]), on=1 if a[0] == 'on' else 0)))
elif a[0] == 'push':
    print(out(call('i18nSnapSet', wkey=k(), push=1, timeout=330))['push'])
else:
    print(__doc__)
