# -*- coding: utf-8 -*-
"""Сервер загрузки источников по ТСП: файлы складываются в
«Источники/Тактико-специальная подготовка/».
Запуск: python3 tools/tsp_upload.py [порт]
"""
import html
import os
import sys
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                    'Источники', 'Тактико-специальная подготовка')
PORT = int(sys.argv[1]) if len(sys.argv) > 1 else 8000

PAGE = """<!doctype html>
<html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Источники по ТСП — загрузка</title>
<style>
 body{{font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;margin:0;background:#f5f6f8;color:#16181d}}
 .wrap{{max-width:860px;margin:0 auto;padding:28px 20px 60px}}
 h1{{font-size:22px;margin:0 0 6px}}
 p.hint{{color:#5b6270;font-size:14px;margin:0 0 22px}}
 #drop{{border:2px dashed #b9c0cc;border-radius:12px;background:#fff;padding:34px 20px;text-align:center;cursor:pointer;transition:.15s}}
 #drop.over{{border-color:#2f6fed;background:#eef3ff}}
 #drop b{{font-size:16px}}
 #drop small{{display:block;color:#6b7280;margin-top:8px}}
 .row{{display:flex;justify-content:space-between;gap:12px;font-size:14px;padding:9px 2px;border-bottom:1px solid #e6e8ee}}
 .bar{{height:6px;background:#e6e8ee;border-radius:3px;overflow:hidden;margin-top:5px}}
 .bar>i{{display:block;height:100%;width:0;background:#2f6fed;transition:width .15s}}
 .name{{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}}
 .ok{{color:#12805c;font-size:13px}} .err{{color:#c02b2b;font-size:13px}}
 h2{{font-size:15px;margin:26px 0 6px;color:#3d434f;text-transform:uppercase;letter-spacing:.04em}}
 .list{{background:#fff;border:1px solid #e6e8ee;border-radius:12px;padding:4px 14px}}
 .muted{{color:#8a90a0}}
</style></head><body><div class="wrap">
<h1>Источники по ТСП</h1>
<p class="hint">Презентации, учебники, методички — любые файлы (pptx, pdf, docx, xlsx, jpg…).
Складываются в репозиторий: «Источники / Тактико-специальная подготовка». Дубликаты потом уберу.</p>
<div id="drop"><b>Перетащите файлы сюда</b><small>или нажмите, чтобы выбрать (можно сразу много)</small>
<input id="pick" type="file" multiple hidden></div>
<h2>Загрузка</h2><div class="list" id="queue"><div class="row muted">Пока ничего не загружено</div></div>
<h2>Уже в папке</h2><div class="list" id="files"><div class="row muted">Пусто</div></div>
</div>
<script>
const drop=document.getElementById('drop'),pick=document.getElementById('pick'),
      queue=document.getElementById('queue'),filesBox=document.getElementById('files');
drop.onclick=()=>pick.click();
pick.onchange=()=>{send([...pick.files]);pick.value='';};
['dragenter','dragover'].forEach(e=>drop.addEventListener(e,ev=>{{ev.preventDefault();drop.classList.add('over')}}));
['dragleave','drop'].forEach(e=>drop.addEventListener(e,ev=>{{ev.preventDefault();drop.classList.remove('over')}}));
drop.addEventListener('drop',ev=>send([...ev.dataTransfer.files]));
function human(n){{return n>1048576?(n/1048576).toFixed(1)+' МБ':(n/1024).toFixed(0)+' КБ';}}
function send(list){{
  if(!list.length) return;
  if(queue.dataset.empty){{queue.innerHTML='';delete queue.dataset.empty;}}
  list.forEach(f=>{{
    const row=document.createElement('div');row.className='row';
    row.innerHTML=`<div style="flex:1;min-width:0"><div class="name">${{f.name}}</div>
      <div class="bar"><i></i></div><div class="st muted">${{human(f.size)}}</div></div>`;
    queue.appendChild(row);
    const bar=row.querySelector('.bar>i'),st=row.querySelector('.st');
    const xhr=new XMLHttpRequest();
    xhr.open('POST','/upload?name='+encodeURIComponent(f.name));
    xhr.upload.onprogress=e=>{{if(e.lengthComputable){{bar.style.width=(e.loaded/e.total*100)+'%';
      st.textContent=human(e.loaded)+' / '+human(e.total);}}}};
    xhr.onload=()=>{{if(xhr.status===200){{bar.style.width='100%';st.className='ok';st.textContent='загружено';
      st.textContent='загружено';load();}}else{{st.className='err';st.textContent='ошибка '+xhr.status;}}}};
    xhr.onerror=()=>{{st.className='err';st.textContent='ошибка сети';}};
    xhr.send(f);
  }});
}}
function load(){{
  fetch('/files.json').then(r=>r.json()).then(d=>{{
    if(!d.files.length){{filesBox.innerHTML='<div class="row muted">Пусто</div>';return;}}
    filesBox.innerHTML=d.files.map(x=>`<div class="row"><div class="name">${{x.name}}</div>
      <div class="muted">${{human(x.size)}}</div></div>`).join('');
  }});
}}
load();setInterval(load,5000);
</script></body></html>"""


class Handler(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'

    def log_message(self, fmt, *args):
        sys.stderr.write('%s - %s\n' % (self.address_string(), fmt % args))

    def _send(self, code, body, ctype='text/html; charset=utf-8'):
        data = body.encode('utf-8') if isinstance(body, str) else body
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ('/', '/index.html'):
            return self._send(200, PAGE)
        if path == '/files.json':
            items = []
            for name in sorted(os.listdir(ROOT)):
                full = os.path.join(ROOT, name)
                if os.path.isfile(full):
                    items.append({'name': name, 'size': os.path.getsize(full)})
            payload = '{"files":[' + ','.join(
                '{"name":"%s","size":%d}' % (html.escape(i['name']).replace('"', '\\"'), i['size'])
                for i in items) + ']}'
            return self._send(200, payload, 'application/json; charset=utf-8')
        return self._send(404, 'не найдено')

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path != '/upload':
            return self._send(404, 'не найдено')
        qs = urllib.parse.parse_qs(parsed.query)
        name = os.path.basename((qs.get('name') or ['file.bin'])[0].replace('\\', '/'))
        name = name.strip() or 'file.bin'
        length = int(self.headers.get('Content-Length') or 0)

        base, ext = os.path.splitext(name)
        target = os.path.join(ROOT, name)
        i = 1
        while os.path.exists(target):
            target = os.path.join(ROOT, f'{base} ({i}){ext}')
            i += 1

        remaining = length
        tmp = target + '.part'
        with open(tmp, 'wb') as fh:
            while remaining > 0:
                chunk = self.rfile.read(min(1 << 20, remaining))
                if not chunk:
                    break
                fh.write(chunk)
                remaining -= len(chunk)
        os.replace(tmp, target)
        sys.stderr.write(f'получено: {os.path.basename(target)} — {os.path.getsize(target)} байт\n')
        return self._send(200, '{"ok":true}', 'application/json; charset=utf-8')


if __name__ == '__main__':
    os.makedirs(ROOT, exist_ok=True)
    srv = ThreadingHTTPServer(('0.0.0.0', PORT), Handler)
    print(f'сервер загрузки: http://0.0.0.0:{PORT}  -> {ROOT}', flush=True)
    srv.serve_forever()
