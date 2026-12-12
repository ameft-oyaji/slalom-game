# Sends a picture announcement (a flyer image and a short text) to the LINE Official Account's friends.
# Runs on GitHub Actions when news/line-send.json changes. That file names the picture (inside news/, served by
# GitHub Pages) and the text. Before sending it waits until the picture can be opened on the site, so LINE can fetch it.
# The channel access token is the repository secret LINE_TOKEN; without it nothing is sent.
import json, os, sys, time, urllib.request

SITE = 'https://ameft-oyaji.github.io/slalom-game/'


def reachable(url):
    try:
        with urllib.request.urlopen(urllib.request.Request(url, method='HEAD'), timeout=20) as r:
            return r.status == 200
    except Exception:
        return False


def main():
    token = os.environ.get('LINE_TOKEN', '').strip()
    d = json.load(open('news/line-send.json', encoding='utf-8'))
    img, pre = SITE + 'news/' + d['image'], SITE + 'news/' + d.get('preview', d['image'])
    for _ in range(40):                       # GitHub Pages can take a few minutes to publish the picture
        if reachable(img) and reachable(pre): break
        time.sleep(15)
    else:
        print('::error::picture not on the site yet: ' + img); sys.exit(1)
    messages = [{'type': 'image', 'originalContentUrl': img, 'previewImageUrl': pre}]
    if d.get('text'): messages.append({'type': 'text', 'text': d['text']})
    print(json.dumps(messages, ensure_ascii=False, indent=1))
    if not token:
        print('LINE_TOKEN is not set: nothing sent'); return
    # how many messages are left this month (shown on the run's page, which can be read without signing in)
    for path in ('quota', 'quota/consumption'):
        try:
            with urllib.request.urlopen(urllib.request.Request('https://api.line.me/v2/bot/message/' + path, headers={'Authorization': 'Bearer ' + token}), timeout=20) as r:
                print(f'::warning::LINE {path}: ' + r.read().decode('utf-8'))
        except urllib.error.HTTPError as e:
            print(f'::warning::LINE {path} error {e.code}: ' + e.read().decode('utf-8', 'replace')[:300])
    req = urllib.request.Request('https://api.line.me/v2/bot/message/broadcast',
                                 data=json.dumps({'messages': messages}).encode('utf-8'),
                                 headers={'Content-Type': 'application/json', 'Authorization': 'Bearer ' + token}, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            print('sent:', r.status)
    except urllib.error.HTTPError as e:
        print('::error::LINE error ' + str(e.code) + ': ' + e.read().decode('utf-8', 'replace')[:400]); sys.exit(1)


if __name__ == '__main__':
    main()
