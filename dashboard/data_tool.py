"""Extract or re-embed the dashboard's data.

  python3 data_tool.py extract market-snapshot.html data.json
  python3 data_tool.py inject  market-snapshot.html data.json   # writes data back, refreshes the build id
"""
import hashlib, json, re, sys

PAT = re.compile(r'(<script id="dash-data" type="application/json">)(.*?)(</script>)', re.S)

def main(cmd, html_path, json_path):
    html = open(html_path, encoding='utf-8').read()
    m = PAT.search(html)
    if not m:
        sys.exit('dash-data block not found')
    if cmd == 'extract':
        json.dump(json.loads(m.group(2)), open(json_path, 'w', encoding='utf-8'), ensure_ascii=False)
    elif cmd == 'inject':
        d = json.load(open(json_path, encoding='utf-8'))
        d.pop('build', None)
        d['build'] = hashlib.sha1(json.dumps(d, ensure_ascii=False, separators=(',', ':')).encode()).hexdigest()[:12]
        body = json.dumps(d, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
        open(html_path, 'w', encoding='utf-8').write(html[:m.start(2)] + body + html[m.end(2):])
    else:
        sys.exit(__doc__)

if __name__ == '__main__':
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
