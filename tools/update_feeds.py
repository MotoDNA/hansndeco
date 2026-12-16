"""유튜브 쇼츠·인스타그램 최신 목록을 data/*.json 으로 갱신 (GitHub Actions 가 매시간 실행).
- 유튜브: 공개 RSS (로그인 불필요)
- 인스타그램: 저장소 Secret IG_TOKEN(인스타그램 API 액세스 토큰)이 있을 때만 갱신. 없으면 기존 목록 유지.
"""
import json, os, re, urllib.request, xml.etree.ElementTree as ET

CH = 'UCgYlxmfBTRQOOHpkGVNFS5Q'  # 한스앤데코 유튜브 채널
UA = {'User-Agent': 'Mozilla/5.0 (feed-updater)'}

def get(url):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=30) as r:
        return r.read()

def save(path, items):
    old = None
    if os.path.exists(path):
        try: old = json.load(open(path, encoding='utf-8')).get('items')
        except Exception: pass
    if items and items != old:
        json.dump({'items': items}, open(path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        print('updated', path, len(items))

def youtube():
    ns = {'a': 'http://www.w3.org/2005/Atom', 'yt': 'http://www.youtube.com/xml/schemas/2015'}
    root = ET.fromstring(get(f'https://www.youtube.com/feeds/videos.xml?channel_id={CH}'))
    items = []
    for e in root.findall('a:entry', ns):
        vid = e.find('yt:videoId', ns).text
        t = (e.find('a:title', ns).text or '').strip()
        items.append({'id': vid, 't': t})
    save('data/youtube.json', items)

def instagram():
    tok = os.environ.get('IG_TOKEN', '').strip()
    if not tok:
        print('IG_TOKEN 없음: 인스타그램 목록은 그대로 둠'); return
    try:  # 토큰 유효기간 연장 (60일). 실패해도 계속
        get('https://graph.instagram.com/refresh_access_token?grant_type=ig_refresh_token&access_token=' + tok)
    except Exception as ex:
        print('refresh skip', ex)
    d = json.loads(get('https://graph.instagram.com/me/media?fields=permalink,media_type&limit=12&access_token=' + tok))
    items = []
    for m in d.get('data', []):
        mt = re.search(r'instagram\.com/((?:p|reel|tv)/[A-Za-z0-9_-]+)', m.get('permalink', ''))
        if mt: items.append(mt.group(1))
    save('data/instagram.json', items)

if __name__ == '__main__':
    for f in (youtube, instagram):
        try: f()
        except Exception as ex: print(f.__name__, 'error', ex)
