# -*- coding: utf-8 -*-
"""Cервер загрузки источников по ТСП.

Файлы складываются в «Источники/Тактико-специальная подготовка/».
Загрузка идёт кусками по 4 МБ с повторами — большие презентации дойдут целиком.
Одинаковые файлы (совпадение SHA-256) отбрасываются.

Запуск: python3 tools/tsp_upload.py [порт]
"""
import hashlib
import json
import os
import shutil
import sys
import threading
import urllib.parse
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.join(BASE, 'Источники', 'Тактико-специальная подготовка')
SPOOL = os.path.join(ROOT, '.uploads')
PORT = int(sys.argv[1]) if len(sys.argv) > 1 else 8000

_lock = threading.Lock()
_sessions = {}


# ---------------------------------------------------------------- страница
PAGE = r"""<!doctype html>
<html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Источники по ТСП</title>
<style>
*{box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;
     margin:0;background:#f4f5f7;color:#15181f}
.wrap{max-width:900px;margin:0 auto;padding:26px 18px 70px}
h1{font-size:22px;margin:0 0 6px}
.hint{color:#5b6270;font-size:14px;line-height:1.5;margin:0 0 18px}
#status{display:inline-block;font-size:13px;padding:4px 10px;border-radius:20px;
        background:#e7f6ee;color:#12724f;margin-bottom:18px}
#drop{border:2px dashed #b7bfcc;border-radius:14px;background:#fff;padding:38px 18px;
      text-align:center;cursor:pointer;transition:.15s;user-select:none}
#drop.over{border-color:#2f6fed;background:#eaf1ff}
#drop b{font-size:16px}
#drop small{display:block;color:#6b7280;margin-top:8px;font-size:13px}
h2{font-size:13px;margin:26px 0 8px;color:#4a515f;text-transform:uppercase;letter-spacing:.05em}
.box{background:#fff;border:1px solid #e4e7ee;border-radius:12px;padding:6px 14px}
.row{display:flex;gap:12px;justify-content:space-between;align-items:center;
     padding:9px 0;border-bottom:1px solid #eef0f4;font-size:14px}
.row:last-child{border-bottom:0}
.nm{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.sz{color:#8b91a1;font-size:13px;white-space:nowrap}
.bar{height:6px;background:#e9ecf2;border-radius:4px;overflow:hidden;margin-top:6px}
.bar>i{display:block;height:100%;width:0;background:#2f6fed;transition:width .2s}
.ok{color:#12724f;font-size:13px}
.err{color:#c02b2b;font-size:13px}
.dup{color:#9a6a00;font-size:13px}
.muted{color:#8b91a1}
</style></head><body><div class="wrap">
<h1>Источники по ТСП</h1>
<p class="hint">Презентации, учебники, методички — любые файлы: pptx, pdf, docx, xls, jpg, zip.
Загрузка идёт кусками по 4 МБ, поэтому большие файлы доходят целиком; одинаковые файлы
сервер отбрасывает сам. Всё попадает в репозиторий: «Источники / Тактико-специальная подготовка».</p>
<div id="status">сервер работает</div>
<div id="drop"><b>Перетащите файлы сюда</b>
<small>или нажмите, чтобы выбрать — можно сразу много</small>
<input id="pick" type="file" multiple hidden></div>
<h2>Загрузка</h2>
<div class="box" id="queue"><div class="row muted">пока пусто</div></div>
<h2>Уже в папке</h2>
<div class="box" id="files"><div class="row muted">пусто</div></div>
</div>
<script>
var CHUNK = 4 * 1024 * 1024, TRIES = 6;
var drop = document.getElementById('drop'), pick = document.getElementById('pick'),
    queue = document.getElementById('queue'), filesBox = document.getElementById('files'),
    statusEl = document.getElementById('status'), busy = 0;

function human(n){
  if (n >= 1073741824) return (n/1073741824).toFixed(2) + ' ГБ';
  if (n >= 1048576) return (n/1048576).toFixed(1) + ' МБ';
  if (n >= 1024) return Math.round(n/1024) + ' КБ';
  return n + ' Б';
}

function post(url, body){
  return new Promise(function(resolve, reject){
    var xhr = new XMLHttpRequest();
    xhr.open('POST', url);
    if (body) xhr.setRequestHeader('Content-Type', 'application/octet-stream');
    xhr.onload = function(){
      if (xhr.status === 200) { try { resolve(JSON.parse(xhr.responseText)); }
                                catch(e) { resolve({ok:true}); } }
      else reject(new Error('HTTP ' + xhr.status));
    };
    xhr.onerror = function(){ reject(new Error('сеть')); };
    xhr.send(body || null);
  });
}

function retry(fn){
  var n = 0;
  function attempt(){
    return fn().catch(function(e){
      n++;
      if (n >= TRIES) throw e;
      return new Promise(function(r){ setTimeout(r, 400 * n); }).then(attempt);
    });
  }
  return attempt();
}

function uploadFile(file, row, bar, st){
  var id = null, sent = 0, total = file.size, chunks = Math.max(1, Math.ceil(total / CHUNK));
  function step(){
    if (sent >= chunks) return Promise.resolve();
    var start = sent * CHUNK, end = Math.min(start + CHUNK, total);
    var blob = file.slice(start, end);
    return retry(function(){
      return post('/chunk?id=' + encodeURIComponent(id) + '&i=' + sent, blob);
    }).then(function(){
      sent++;
      var pct = Math.round(sent / chunks * 100);
      bar.style.width = pct + '%';
      st.className = 'sz';
      st.textContent = pct + '%  ·  ' + human(Math.min(sent * CHUNK, total)) + ' из ' + human(total);
      return step();
    });
  }
  return retry(function(){ return post('/init?name=' + encodeURIComponent(file.name) +
                                        '&size=' + total); })
    .then(function(r){ id = r.id; return step(); })
    .then(function(){ return retry(function(){
        return post('/finish?id=' + encodeURIComponent(id) +
                    '&name=' + encodeURIComponent(file.name));
      }); })
    .then(function(r){
      bar.style.width = '100%';
      if (r.duplicate) {
        st.className = 'dup';
        st.textContent = 'дубликат — уже есть как «' + r.of + '», пропущен';
      } else {
        st.className = 'ok';
        st.textContent = 'готово  ·  ' + human(r.size);
      }
      load();
    })
    .catch(function(e){
      st.className = 'err';
      st.textContent = 'ошибка: ' + e.message + ' — попробуйте ещё раз';
    })
    .then(function(){ busy--; if (!busy) statusEl.textContent = 'всё загружено'; });
}

function send(list){
  if (!list.length) return;
  if (queue.dataset.empty !== '0') { queue.innerHTML = ''; queue.dataset.empty = '0'; }
  [].forEach.call(list, function(file){
    var row = document.createElement('div');
    row.className = 'row';
    row.innerHTML = '<div class="nm" style="flex:1;min-width:0">' +
      file.name.replace(/[<>&]/g, '') + '<div class="bar"><i></i></div>' +
      '<div class="sz">' + human(file.size) + '</div></div>';
    queue.appendChild(row);
    busy++;
    statusEl.textContent = 'идёт загрузка…';
    uploadFile(file, row, row.querySelector('.bar>i'), row.querySelector('.sz'));
  });
}

drop.onclick = function(){ pick.click(); };
pick.onchange = function(){ send([].slice.call(pick.files)); pick.value = ''; };
['dragenter','dragover'].forEach(function(e){
  drop.addEventListener(e, function(ev){ ev.preventDefault(); drop.classList.add('over'); });
});
['dragleave','drop'].forEach(function(e){
  drop.addEventListener(e, function(ev){ ev.preventDefault(); drop.classList.remove('over'); });
});
drop.addEventListener('drop', function(ev){ send([].slice.call(ev.dataTransfer.files)); });

function load(){
  fetch('/files.json', {cache:'no-store'}).then(function(r){ return r.json(); }).then(function(d){
    if (!d.files.length) { filesBox.innerHTML = '<div class="row muted">пусто</div>'; return; }
    var html = '';
    d.files.forEach(function(f){
      html += '<div class="row"><div class="nm">' + f.name.replace(/</g,'&lt;') +
              '</div><div class="sz">' + human(f.size) + '</div></div>';
    });
    filesBox.innerHTML = html;
  }).catch(function(){});
}
load();
setInterval(load, 5000);
</script></body></html>"""


# ---------------------------------------------------------------- сервер
def sha256_of(path):
    h = hashlib.sha256()
    with open(path, 'rb') as fh:
        for block in iter(lambda: fh.read(1 << 20), b''):
            h.update(block)
    return h.hexdigest()


def existing_hashes():
    """sha256 -> имя файла уже в папке (для отбрасывания дубликатов)."""
    out = {}
    for name in os.listdir(ROOT):
        full = os.path.join(ROOT, name)
        if os.path.isfile(full) and not name.startswith('.'):
            try:
                out.setdefault(sha256_of(full), name)
            except OSError:
                pass
    return out


def unique_name(name):
    base, ext = os.path.splitext(name)
    target = os.path.join(ROOT, name)
    i = 1
    while os.path.exists(target):
        target = os.path.join(ROOT, '%s (%d)%s' % (base, i, ext))
        i += 1
    return target


class Handler(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'
    timeout = 900
    disable_nagle_algorithm = True

    def log_message(self, fmt, *args):
        sys.stderr.write('%s - %s\n' % (self.address_string(), fmt % args))

    def _send(self, code, body, ctype='application/json; charset=utf-8'):
        data = body.encode('utf-8') if isinstance(body, str) else body
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(data)

    def do_HEAD(self):
        self.do_GET()

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ('/', '/index.html'):
            return self._send(200, PAGE, 'text/html; charset=utf-8')
        if path == '/health':
            return self._send(200, '{"ok":true}')
        if path == '/files.json':
            files = []
            for name in sorted(os.listdir(ROOT)):
                full = os.path.join(ROOT, name)
                if os.path.isfile(full) and not name.startswith('.'):
                    files.append({'name': name, 'size': os.path.getsize(full)})
            return self._send(200, json.dumps({'files': files}, ensure_ascii=False))
        return self._send(404, '{"error":"not found"}')

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        qs = {k: v[0] for k, v in urllib.parse.parse_qs(parsed.query).items()}
        try:
            if parsed.path == '/init':
                return self.on_init(qs)
            if parsed.path == '/chunk':
                return self.on_chunk(qs)
            if parsed.path == '/finish':
                return self.on_finish(qs)
        except Exception as exc:                                  # noqa: BLE001
            sys.stderr.write('ошибка: %r\n' % (exc,))
            return self._send(500, json.dumps({'error': str(exc)}, ensure_ascii=False))
        return self._send(404, '{"error":"not found"}')

    # -- шаги загрузки -------------------------------------------------
    def _body_len(self):
        return int(self.headers.get('Content-Length') or 0)

    def on_init(self, qs):
        name = os.path.basename((qs.get('name') or 'file.bin').replace('\\', '/')).strip()
        size = int(qs.get('size') or 0)
        uid = uuid.uuid4().hex[:16]
        d = os.path.join(SPOOL, uid)
        os.makedirs(d, exist_ok=True)
        with open(os.path.join(d, 'meta.json'), 'w', encoding='utf-8') as fh:
            json.dump({'name': name or 'file.bin', 'size': size}, fh, ensure_ascii=False)
        with _lock:
            _sessions[uid] = {'name': name or 'file.bin', 'size': size, 'dir': d}
        return self._send(200, json.dumps({'ok': True, 'id': uid}))

    def _session(self, uid):
        sess = _sessions.get(uid)
        if sess:
            return sess
        d = os.path.join(SPOOL, uid)
        meta = os.path.join(d, 'meta.json')
        if uid and os.path.isdir(d) and os.path.isfile(meta):
            with open(meta, encoding='utf-8') as fh:
                info = json.load(fh)
            sess = {'name': info.get('name', 'file.bin'),
                    'size': int(info.get('size', 0)), 'dir': d}
            with _lock:
                _sessions[uid] = sess
            return sess
        return None

    def on_chunk(self, qs):
        uid = qs.get('id') or ''
        idx = int(qs.get('i') or 0)
        sess = self._session(uid)
        if not sess:
            return self._send(410, '{"error":"session expired"}')
        remaining = self._body_len()
        target = os.path.join(sess['dir'], 'chunk-%06d' % idx)
        with open(target, 'wb') as fh:
            while remaining > 0:
                block = self.rfile.read(min(1 << 20, remaining))
                if not block:
                    break
                fh.write(block)
                remaining -= len(block)
        return self._send(200, json.dumps({'ok': True, 'got': os.path.getsize(target)}))

    def on_finish(self, qs):
        uid = qs.get('id') or ''
        sess = self._session(uid)
        if not sess:
            return self._send(410, '{"error":"session expired"}')
        d, name = sess['dir'], sess['name']
        chunks = sorted(f for f in os.listdir(d) if f.startswith('chunk-'))
        assembled = os.path.join(d, 'assembled.bin')
        with open(assembled, 'wb') as out:
            for c in chunks:
                with open(os.path.join(d, c), 'rb') as src:
                    shutil.copyfileobj(src, out, 1 << 20)
        digest = sha256_of(assembled)
        size = os.path.getsize(assembled)
        with _lock:
            known = existing_hashes()
            if digest in known:
                shutil.rmtree(d, ignore_errors=True)
                _sessions.pop(uid, None)
                return self._send(200, json.dumps(
                    {'ok': True, 'duplicate': True, 'of': known[digest], 'size': size},
                    ensure_ascii=False))
            target = unique_name(name)
            shutil.move(assembled, target)
            shutil.rmtree(d, ignore_errors=True)
            _sessions.pop(uid, None)
        sys.stderr.write('принят: %s — %d байт\n' % (os.path.basename(target),
                                                    os.path.getsize(target)))
        return self._send(200, json.dumps({'ok': True, 'duplicate': False,
                                           'name': os.path.basename(target),
                                           'size': os.path.getsize(target)},
                                          ensure_ascii=False))


if __name__ == '__main__':
    os.makedirs(ROOT, exist_ok=True)
    os.makedirs(SPOOL, exist_ok=True)
    srv = ThreadingHTTPServer(('0.0.0.0', PORT), Handler)
    srv.daemon_threads = True
    print('сервер загрузки: http://0.0.0.0:%d  ->  %s' % (PORT, ROOT), flush=True)
    srv.serve_forever()
