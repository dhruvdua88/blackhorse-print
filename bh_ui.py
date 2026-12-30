#!/usr/bin/env python3
"""Black Horse Print — the staff front end.

A page in the default browser, served from this computer only (127.0.0.1, random free port).
It calls bhprint.main() exactly as the command line does; there is no second way of building a pack.
Nothing is sent anywhere: no external requests, no CDN assets. The server stops when the page is
closed or after a long idle spell.

    python bh_ui.py [--no-browser] [--port N]
"""
import contextlib
import io
import json
import os
import re
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bhprint

WORK = HERE / ".cache" / "ui"
IDLE_EXIT = 30 * 60          # seconds without any request
CLOSED_EXIT = 150            # seconds without a heartbeat once a page has been open (background tabs tick about once a minute)
S = dict(upload=None, info=None, job=None, log=[], result=None, last=time.time(), seen_page=False, closing=None)
LOCK = threading.Lock()


def default_out(entity):
    safe = re.sub(r'[\\/:*?"<>|]+', " ", entity or "Pack").strip() or "Pack"
    return str(Path.home() / "Documents" / "Black Horse Print" / safe)


def sentence(code, res):
    """What happened, as a sentence a clerk can act on."""
    err = (res.get("error") or "").strip()
    err = re.sub(r"^(error:|STOPPED:)\s*", "", err)
    if code == bhprint.EXIT_OK:
        return ""
    if code == bhprint.EXIT_CHECKS:
        return "Some financial checks failed, so the final pack was not created. The failed checks are listed below."
    if code == bhprint.EXIT_ENGINE:
        return "The PDF engine (WeasyPrint) is not installed on this computer. Ask whoever set up the tool to run the setup steps in the README. " + err
    if code == bhprint.EXIT_FIT and res.get("files", {}).get("pdf"):
        return "The pack was created, but the automatic layout check found something to look at. Open the validation summary before using it."
    return err[:1].upper() + err[1:] if err else "The pack could not be created."


def run_job(args):
    buf = io.StringIO()

    class Tee(io.TextIOBase):
        def write(self, s):
            buf.write(s)
            for line in s.splitlines():
                if line.strip():
                    S["log"].append(line.strip())
            return len(s)
    try:
        with contextlib.redirect_stdout(Tee()), contextlib.redirect_stderr(Tee()):
            code = bhprint.main(args)
        res = dict(bhprint.RESULT)
        res["exit"] = code
        res["message"] = sentence(code, res)
    except SystemExit as e:
        res = dict(exit=2, files={}, checks=[], message="The request was not understood by the tool. " + str(e))
    except Exception as e:      # never a stack trace on screen; the detail goes to a file for whoever maintains the tool
        WORK.mkdir(parents=True, exist_ok=True)
        (WORK / "last_error.txt").write_text(traceback.format_exc() + "\n" + buf.getvalue(), encoding="utf-8")
        res = dict(exit=9, files=dict(bhprint.RESULT.get("files") or {}), checks=bhprint.RESULT.get("checks") or [],
                   message=f"The tool hit a problem it did not expect ({type(e).__name__}: {e}). Nothing in the utility workbook was changed. "
                           f"Please pass the file {WORK / 'last_error.txt'} to whoever maintains the tool.")
    if res.get("files", {}).get("validation"):
        try:
            res["summary"] = Path(res["files"]["validation"]).read_text(encoding="utf-8")
        except OSError:
            pass
    res["names"] = {k: Path(v).name for k, v in (res.get("files") or {}).items()}
    if res.get("files", {}).get("pdf"):
        try:
            res["preview"] = render_preview(res)
        except Exception as e:
            res["preview"] = dict(n=0, error=f"The page preview could not be made ({type(e).__name__}: {e}). Use Open PDF to look through the pack.")
    S["result"] = res
    S["job"] = None


def render_preview(res):
    """Every page of the PDF just made, as PNG files beside the outputs. Old images go first, so the
    screen can never show pages of an earlier run."""
    import pymupdf as fitz
    pdf = Path(res["files"]["pdf"])
    d = pdf.parent / "preview"; d.mkdir(exist_ok=True)
    for old in d.glob("*.png"):
        old.unlink()
    doc = fitz.open(pdf)
    files = []
    for i, page in enumerate(doc, 1):
        f = d / f"{pdf.stem}-{i:03d}.png"
        page.get_pixmap(dpi=110).save(f)
        files.append(str(f))
    doc.close()
    names = {"bs": "Balance Sheet", "pl": "Profit and Loss", "cfs": "Cash Flow"}
    at = {v: names[k] for k, v in (res.get("face_pages") or {}).items() if v}
    notes = res.get("notes_page")
    labels = [at.get(i) or ("Notes" if notes and i >= notes else "") for i in range(1, len(files) + 1)]
    jump = [(names[k], v) for k, v in (res.get("face_pages") or {}).items() if v] + ([("Notes", notes)] if notes else [])
    return dict(n=len(files), files=files, labels=labels, jump=jump, stamp=int(pdf.stat().st_mtime * 1000), pdf=pdf.name)


def open_path(p):
    p = str(p)
    if sys.platform == "darwin":
        subprocess.Popen(["open", p])
    elif os.name == "nt":
        os.startfile(p)        # noqa: only exists on Windows
    else:
        subprocess.Popen(["xdg-open", p])


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, body, ctype="application/json", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body).encode()
        elif isinstance(body, str):
            body = body.encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def local_only(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        if self.client_address[0] not in ("127.0.0.1", "::1") or host not in ("127.0.0.1", "localhost"):
            self.send(403, {"error": "local use only"})
            return False
        S["last"] = time.time()
        return True

    def do_GET(self):
        if not self.local_only():
            return
        u = urlparse(self.path)
        if u.path == "/":
            S["seen_page"] = True; S["closing"] = None
            return self.send(200, PAGE, "text/html; charset=utf-8")
        if u.path == "/status":
            return self.send(200, dict(running=S["job"] is not None, log=S["log"][-1:] or [""], info=S["info"],
                                       result=S["result"] if S["job"] is None else None))
        if u.path == "/file":
            k = parse_qs(u.query).get("k", [""])[0]
            f = ((S["result"] or {}).get("files") or {}).get(k)       # only files of the last run, by key: never a path from the page
            if not f or not Path(f).is_file():
                return self.send(404, {"error": "not available"})
            ctype = {"pdf": "application/pdf"}.get(k, "application/octet-stream")
            disp = "inline" if k == "pdf" else "attachment"
            return self.send(200, Path(f).read_bytes(), ctype, {"Content-Disposition": f'{disp}; filename="{Path(f).name}"'})
        if u.path == "/page":
            pv = (S["result"] or {}).get("preview") or {}
            try:
                f = Path(pv["files"][int(parse_qs(u.query).get("n", ["0"])[0]) - 1])     # by number, from the last run only
            except (KeyError, IndexError, ValueError):
                return self.send(404, {"error": "not available"})
            if int(parse_qs(u.query).get("n", ["0"])[0]) < 1 or not f.is_file():
                return self.send(404, {"error": "not available"})
            return self.send(200, f.read_bytes(), "image/png")
        self.send(404, {"error": "not found"})

    def do_POST(self):
        if not self.local_only():
            return
        u = urlparse(self.path)
        n = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(n) if n else b""
        if u.path == "/ping":
            S["closing"] = None
            return self.send(200, {})
        if u.path == "/bye":
            S["closing"] = time.time()
            return self.send(200, {})
        if u.path == "/upload":
            name = Path(re.sub(r"[^\w .()&\-]", "_", unquote(self.headers.get("X-Filename", "utility.xlsb")))).name or "utility.xlsb"
            if not name.lower().endswith(".xlsb"):
                return self.send(200, {"error": "Please choose the utility workbook itself: a file ending in .xlsb."})
            d = WORK / time.strftime("%Y%m%d_%H%M%S"); d.mkdir(parents=True, exist_ok=True)
            p = d / name; p.write_bytes(body)
            try:
                info = bhprint.inspect(str(p))
            except Exception as e:
                info = {"error": f"The file could not be read as a utility workbook ({type(e).__name__}: {e})."}
            if info.get("error"):
                info["error"] = info["error"][:1].upper() + info["error"][1:]
                return self.send(200, info)
            info["out"] = default_out(info["entity"]); info["file"] = name
            S["upload"] = str(p); S["info"] = info; S["result"] = None
            return self.send(200, info)
        if u.path == "/run":
            if S["job"] is not None:
                return self.send(200, {"error": "A pack is already being created. Please wait for it to finish."})
            if not S["upload"]:
                return self.send(200, {"error": "Choose the utility workbook first."})
            q = json.loads(body or b"{}")
            out = (q.get("out") or "").strip() or S["info"]["out"]
            args = [S["upload"], "--out", out]
            if q.get("units") in ("rupees", "thousands", "lakhs") and S["info"]["units"] == "rupees":
                args += ["--units", q["units"]]
            if q.get("draft"):
                args.append("--draft")
            if not q.get("docx", True):
                args.append("--no-docx")
            if not q.get("xlsx", True):
                args.append("--no-xlsx")
            if q.get("force"):
                args.append("--force")
            S["info"]["out"] = out
            S["log"] = ["Reading the workbook…"]; S["result"] = None
            S["job"] = threading.Thread(target=run_job, args=(args,), daemon=True)
            S["job"].start()
            return self.send(200, {"started": True})
        if u.path == "/open":
            k = json.loads(body or b"{}").get("k")
            files = dict((S["result"] or {}).get("files") or {})
            if (S["result"] or {}).get("out"):
                files["folder"] = S["result"]["out"]
            f = files.get(k)
            if not f or not Path(f).exists():
                return self.send(200, {"error": "That file has not been created yet."})
            try:
                open_path(f)
            except Exception as e:
                return self.send(200, {"error": f"The file is at {f} but could not be opened automatically ({e})."})
            return self.send(200, {"ok": True})
        self.send(404, {"error": "not found"})


def watchdog(server):
    while True:
        time.sleep(3)
        if S["job"] is not None:
            continue
        now = time.time()
        if (S["closing"] and now - S["closing"] > 8) or (S["seen_page"] and now - S["last"] > CLOSED_EXIT) or now - S["last"] > IDLE_EXIT:
            threading.Thread(target=server.shutdown, daemon=True).start()
            return


PAGE = r"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Black Horse Print</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
*{box-sizing:border-box}body{font:16px/1.45 -apple-system,"Segoe UI",Arial,sans-serif;margin:0;background:#f4f5f7;color:#1b1f24}
main{max-width:980px;margin:0 auto;padding:22px 20px 60px}h1{font-size:24px;margin:4px 0 2px}
.lead{color:#444;margin:0 0 16px}.card{background:#fff;border:1px solid #d9dce1;border-radius:10px;padding:18px 20px;margin:14px 0}
h2{font-size:17px;margin:0 0 10px}.step{display:inline-block;background:#1b1f24;color:#fff;border-radius:50%;width:26px;height:26px;text-align:center;line-height:26px;font-size:14px;margin-right:8px}
#drop{border:2px dashed #8a93a0;border-radius:10px;padding:26px;text-align:center;background:#fafbfc;cursor:pointer}
#drop.over{background:#e8f1ff;border-color:#1a5fd0}#drop b{font-size:17px}
label.opt{display:inline-block;margin:4px 18px 4px 0}label.opt.off{color:#8a93a0}
input[type=text]{width:100%;padding:8px 10px;font:inherit;border:1px solid #b8bec7;border-radius:6px}
button{font:inherit;padding:9px 16px;border-radius:7px;border:1px solid #9aa2ad;background:#fff;cursor:pointer;margin:4px 6px 4px 0}
button:hover{background:#eef1f5}button:disabled{color:#9aa2ad;cursor:default;background:#f4f5f7}
#go{background:#14532d;color:#fff;border-color:#14532d;font-size:19px;font-weight:600;padding:14px 30px}
#go:disabled{background:#9db5a5;border-color:#9db5a5;color:#fff}
.note{color:#555;font-size:14px}.why{color:#8a4b00;font-size:14px}
.msg{padding:12px 14px;border-radius:8px;margin:10px 0}.msg.bad{background:#fdecec;border:1px solid #e0a3a3;color:#7a1414}
.msg.ok{background:#e9f7ee;border:1px solid #9fd0b0;color:#14532d}.msg.warn{background:#fff6e0;border:1px solid #e3c779;color:#6b4a00}
table.ck{width:100%;border-collapse:collapse;margin-top:8px}table.ck td{padding:7px 8px;border-top:1px solid #e3e6ea;vertical-align:top}
.st{font-weight:700;white-space:nowrap}.PASS{color:#14693a}.FAIL{color:#b01818}.WARN{color:#9a6200}.INFO,.NOT{color:#51606f}
details{margin-top:4px}details li{font-size:14px;margin:3px 0;word-break:break-word}summary{cursor:pointer;color:#1a5fd0;font-size:14px}
.pv{background:#e9ebef;border:1px solid #c9ced6;border-radius:8px;padding:14px;margin-top:10px}
.pv figure{margin:0 auto 18px;max-width:820px}.pv img{display:block;width:100%;height:auto;background:#fff;border:1px solid #b8bec7;box-shadow:0 1px 4px rgba(0,0,0,.18);cursor:zoom-in}
.pv figcaption{text-align:center;font-size:14px;color:#333;margin-top:5px}.jump{position:sticky;top:0;background:#fff;padding:6px 0;z-index:2;border-bottom:1px solid #e3e6ea}
.jump button{padding:5px 11px;font-size:14px}.draftbar{background:#b01818;color:#fff;font-weight:700;padding:9px 14px;border-radius:8px;margin-top:10px}
#zoom{display:none;position:fixed;inset:0;background:rgba(20,22,26,.86);overflow:auto;z-index:9;cursor:zoom-out;text-align:center;padding:14px}
#zoom img{width:min(1400px,170vw);max-width:none;background:#fff}#zoom.on{display:block}
#prog{font-size:15px;color:#333;margin-top:10px;min-height:22px}.fig{font-variant-numeric:tabular-nums}
</style></head><body><main>
<h1>Black Horse Print</h1>
<p class="lead">Turns the final utility workbook into the print pack. <b>Figures can only be changed in the utility workbook</b>; nothing here changes a figure.</p>

<div class="card"><h2><span class="step">1</span>The utility workbook</h2>
<div id="drop"><b>Drop the final utility .xlsb here</b><br>or click to choose it<input id="file" type="file" accept=".xlsb" hidden></div>
<div id="finfo" class="note" style="margin-top:10px"></div>
<div id="outrow" style="display:none;margin-top:10px"><label for="out"><b>Save the pack in</b></label><input id="out" type="text">
<div class="note">The workbook you dropped is copied to a working area on this computer and is never changed.</div></div></div>

<div class="card"><h2><span class="step">2</span>Settings</h2>
<div><b>Amounts in</b><br>
<label class="opt"><input type="radio" name="units" value="rupees" checked> Rupees</label>
<label class="opt"><input type="radio" name="units" value="thousands"> Thousands</label>
<label class="opt"><input type="radio" name="units" value="lakhs"> Lakhs</label>
<div id="uwhy" class="why"></div></div>
<div style="margin-top:10px"><b>Create</b><br>
<label class="opt"><input type="checkbox" checked disabled> PDF (always)</label>
<label class="opt"><input id="docx" type="checkbox" checked> Word file</label>
<label class="opt"><input id="xlsx" type="checkbox" checked> Excel statements workbook (printable)</label></div>
<div style="margin-top:10px"><label class="opt"><input id="draft" type="checkbox"> <b>Draft</b> — every page marked DRAFT; allowed even if a check fails</label></div>
<div style="margin-top:8px"><button id="edit" disabled>Edit print settings (opens in Excel)</button>
<span class="note">Labels, hide/show, order, bold, page breaks, margins. Created the first time a pack is made; save it in Excel, then press Re-create.</span></div></div>

<div class="card"><h2><span class="step">3</span>Create</h2>
<button id="go" disabled>Create print pack</button>
<div id="prog"></div><div id="res"></div></div>
</main><div id="zoom" onclick="this.classList.remove('on')"></div>
<script>
const $=id=>document.getElementById(id);let info=null,timer=null,t0=0,made=false;
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
async function post(u,b,h){const r=await fetch(u,{method:'POST',body:b,headers:h||{}});return r.json()}
const drop=$('drop');drop.onclick=()=>$('file').click();$('file').onchange=e=>e.target.files[0]&&upload(e.target.files[0]);
['dragover','dragenter'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add('over')}));
['dragleave','drop'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove('over')}));
drop.addEventListener('drop',e=>e.dataTransfer.files[0]&&upload(e.dataTransfer.files[0]));
window.addEventListener('dragover',e=>e.preventDefault());window.addEventListener('drop',e=>e.preventDefault());
async function upload(f){$('finfo').textContent='Reading '+f.name+' … (this takes up to a minute for a large workbook)';$('go').disabled=true;$('res').innerHTML='';
 let r;try{r=await post('/upload',f,{'X-Filename':encodeURIComponent(f.name).replace(/%20/g,' ')})}catch(e){r={error:'The file could not be sent to the tool. Is the Black Horse Print window still running?'}}
 if(r.error){$('finfo').innerHTML='<div class="msg bad">'+esc(r.error)+'</div>';info=null;return}
 made=false;$('go').textContent='Create print pack';$('edit').disabled=true;setInfo(r)}
function setInfo(r){info=r;
 $('finfo').innerHTML='<b>'+esc(r.entity)+'</b> — '+esc(r.file)+' (utility version '+esc(r.version||'not found')+'; the workbook shows amounts '+esc(r.caption)+')';
 $('out').value=r.out;$('outrow').style.display='block';
 const rounded=r.units!=='rupees';document.querySelectorAll('input[name=units]').forEach(x=>{x.disabled=rounded;x.parentNode.classList.toggle('off',rounded);if(!rounded&&x.value==='rupees')x.checked=true;if(rounded)x.checked=false});
 $('uwhy').textContent=rounded?'This workbook is already rounded by the utility ('+r.caption+'), so it prints as it stands. To print in another unit, set the Master sheet to "In Rs" in the utility, save, and drop the file again.':'';
 $('go').disabled=false}
function ask(){const u=document.querySelector('input[name=units]:checked');return {units:u?u.value:null,docx:$('docx').checked,xlsx:$('xlsx').checked,draft:$('draft').checked,out:$('out').value}}
$('go').onclick=()=>start(ask());
async function start(q){$('go').disabled=true;$('res').innerHTML='';t0=Date.now();const r=await post('/run',JSON.stringify(q));
 if(r.error){$('res').innerHTML='<div class="msg bad">'+esc(r.error)+'</div>';$('go').disabled=false;return}
 timer=setInterval(poll,1200);poll()}
async function poll(){let s;try{s=await (await fetch('/status')).json()}catch(e){return}
 if(s.running){$('prog').textContent='Working… '+Math.round((Date.now()-t0)/1000)+' s — '+(s.log[0]||'').replace(/^\[(\w+)\]/,'$1:').slice(0,150);return}
 clearInterval(timer);$('prog').textContent='';$('go').disabled=false;if(s.result)show(s.result)}
const WORD={PASS:'Passed',FAIL:'FAILED',WARN:'Warning',INFO:'Note','NOT PERFORMED':'Not done'};
function checks(list,only){let h='<table class="ck">';for(const c of list){if(only&&c.status!==only)continue;
 h+='<tr><td class="st '+c.status.split(' ')[0]+'">'+WORD[c.status]+'</td><td><b>'+esc(c.name)+'</b><br><span class="fig">'+esc(c.detail)+'</span>';
 if(c.items&&c.items.length){h+='<details'+(c.status==='FAIL'?' open':'')+'><summary>'+c.items.length+' item(s)</summary><ul>'+c.items.map(i=>'<li class="fig">'+esc(i)+'</li>').join('')+'</ul></details>'}
 h+='</td></tr>'}return h+'</table>'}
function show(r){let h='';const f=r.names||{},fails=(r.checks||[]).filter(c=>c.status==='FAIL');
 if(r.exit===1){h+='<div class="msg bad"><b>'+fails.length+' check(s) failed, so the final pack was not created.</b> Fix the workbook in the utility and drop it again — or create the pack marked DRAFT to review it.</div>'
  +'<button id="asdraft">Create as DRAFT</button>'+checks(r.checks,'FAIL')+'<details><summary>All checks</summary>'+checks(r.checks)+'</details>'}
 else if(!f.pdf){h+='<div class="msg bad">'+esc(r.message||'The pack could not be created.')+'</div>'+(r.checks&&r.checks.length?checks(r.checks):'')}
 else{made=true;$('go').textContent='Re-create';$('edit').disabled=false;
  h+=(r.exit===0?'<div class="msg ok"><b>The print pack is ready'+(r.draft?' (marked DRAFT)':'')+'.</b> '+r.pages+' pages. Look through every page before it goes out.</div>'
     :'<div class="msg warn"><b>'+esc(r.message)+'</b></div>');
  if(r.draft&&fails.length)h+='<div class="msg warn">'+fails.length+' check(s) failed; this is a DRAFT and is not for signature.</div>';
  h+='<div><button data-k="pdf">Open PDF</button>'+(f.docx?'<button data-k="docx">Open Word file</button>':'')+(f.xlsx?'<button data-k="xlsx">Open Excel workbook</button>':'')
   +'<button data-k="folder">Open the folder</button><button data-k="settings">Open print settings</button></div>'
   +'<div class="note">Saved in '+esc(r.out)+'</div><h2 style="margin-top:16px">Checks</h2>'+checks(r.checks)
   +'<details><summary>Full validation summary (text)</summary><pre style="white-space:pre-wrap;font-size:13px">'+esc(r.summary||'')+'</pre></details>'
   +preview(r,f)}
 $('res').innerHTML=h;const d=$('asdraft');if(d)d.onclick=()=>{$('draft').checked=true;start(ask())};
 document.querySelectorAll('#res button[data-k]').forEach(b=>b.onclick=()=>openf(b.dataset.k));wire()}
function preview(r,f){const p=r.preview||{};let h='<h2 style="margin-top:16px" id="pvtop">Preview: every page of the PDF</h2>';
 if(r.draft)h+='<div class="draftbar">DRAFT — every page below is marked DRAFT; this pack is not for signature.</div>';
 if(!p.n)return h+'<div class="msg warn">'+esc(p.error||'No preview is available. Use Open PDF.')+'</div>';
 h+='<div class="note">These are the pages of '+esc(p.pdf)+' as just created ('+p.n+' pages). Click a page to see it larger.</div>';
 h+='<div class="jump">Jump to: '+p.jump.map(j=>'<button data-j="'+j[1]+'">'+esc(j[0])+' (page '+j[1]+')</button>').join('')+'</div><div class="pv">';
 for(let i=1;i<=p.n;i++)h+='<figure id="pg'+i+'"><img width="909" height="1286" alt="Page '+i+'" src="/page?n='+i+'&t='+p.stamp+'"><figcaption>Page '+i+' of '+p.n+(p.labels[i-1]?' — '+esc(p.labels[i-1]):'')+'</figcaption></figure>';
 h+='</div>';
 if(f.docx||f.xlsx)h+='<div class="msg ok">The '+[f.docx?'Word file':'',f.xlsx?'Excel workbook':''].filter(Boolean).join(' and the ')+' made in this run hold'+(f.docx&&f.xlsx?'':'s')+' the same figures as these pages. '
  +(f.docx?'<button data-k="docx">Open Word file</button>':'')+(f.xlsx?'<button data-k="xlsx">Open Excel workbook</button>':'')+'<button data-k="pdf">Open PDF</button></div>';
 return h}
function wire(){document.querySelectorAll('#res button[data-j]').forEach(b=>b.onclick=()=>$('pg'+b.dataset.j).scrollIntoView({behavior:'smooth'}));
 document.querySelectorAll('#res .pv img').forEach(im=>im.onclick=()=>{$('zoom').innerHTML='<img src="'+im.src+'" alt="">';$('zoom').classList.add('on')})}
async function openf(k){const r=await post('/open',JSON.stringify({k}));if(r.error)alert(r.error)}
$('edit').onclick=()=>openf('settings');
fetch('/status').then(r=>r.json()).then(s=>{if(s.info)setInfo(s.info);if(s.running){t0=Date.now();$('go').disabled=true;timer=setInterval(poll,1200)}else if(s.result)show(s.result)}).catch(()=>{});
setInterval(()=>fetch('/ping',{method:'POST'}).catch(()=>{}),5000);
window.addEventListener('pagehide',()=>navigator.sendBeacon('/bye'));
</script></body></html>"""


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="Black Horse Print staff front end (local browser page)")
    ap.add_argument("--no-browser", action="store_true"); ap.add_argument("--port", type=int, default=0)
    a = ap.parse_args(argv)
    server = ThreadingHTTPServer(("127.0.0.1", a.port), H)
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    print(f"Black Horse Print is running at {url}\nKeep this window open while you use it. It closes by itself after the page is closed.", flush=True)
    threading.Thread(target=watchdog, args=(server,), daemon=True).start()
    if not a.no_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    server.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
