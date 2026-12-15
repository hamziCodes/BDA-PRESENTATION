#!/usr/bin/env python3
"""Generate a faithful, self-contained HTML version of the final PPTX.
Reads every shape/text run from Group8-bda-presentation.pptx and renders it
as absolutely-positioned HTML on a 1600x900 stage, plus presentation controls
and click-only speaker notes. Output: index.html (Vercel-ready, no build).
"""
import html, json, math, os
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

SRC = "/home/hatch/workspace/your_files/Group8-bda-presentation.pptx"
OUT_DIR = "/home/hatch/workspace/presentations/telecom/html"
SCALE = 120.0  # px per inch -> 1600x900 stage

prs = Presentation(SRC)

def color_of(fill):
    try:
        if fill is None or fill.type is None:
            return None
        rgb = fill.fore_color.rgb
        if rgb is None:
            return None
        alpha = 1.0
        srgb = fill._xPr.find(qn('a:solidFill'))
        if srgb is not None:
            clr = srgb.find(qn('a:srgbClr'))
            if clr is not None:
                a = clr.find(qn('a:alpha'))
                if a is not None:
                    alpha = int(a.get('val')) / 100000.0
        r, g, b = int(str(rgb)[0:2], 16), int(str(rgb)[2:4], 16), int(str(rgb)[4:6], 16)
        return f"rgba({r},{g},{b},{alpha:.3f})"
    except Exception:
        return None

def line_color(sh):
    try:
        if sh.line is None or sh.line.fill.type is None:
            return None, 0
        c = color_of(sh.line.fill)
        w = (sh.line.width.pt if sh.line.width else 1.0) * SCALE / 72.0
        return c, max(1.0, w)
    except Exception:
        return None, 0

def esc(t):
    return html.escape(t).replace("\n", "<br>")

slides_html = []
notes = []
titles = []
for idx, slide in enumerate(prs.slides, 1):
    bg = "#061625"
    try:
        c = color_of(slide.background.fill)
        if c:
            bg = c
    except Exception:
        pass
    parts = [f'<section class="slide" data-slide="{idx}" style="background:{bg}">']
    title = ""
    for sh in slide.shapes:
        x, y = sh.left / 914400 * SCALE, sh.top / 914400 * SCALE
        w, h = sh.width / 914400 * SCALE, sh.height / 914400 * SCALE
        rot = sh.rotation or 0
        stype = str(sh.shape_type)
        # connectors -> rotated line div
        if "CONNECTOR" in stype or "LINE" in stype:
            lc, lw = line_color(sh)
            if lc is None:
                lc, lw = "#24506E", 2
            length = math.hypot(w, h)
            ang = math.degrees(math.atan2(h, w))
            # flip handling: pptx connector flip via element attrs
            flip_h = sh._element.spPr.xfrm.get('flipH') if sh._element.spPr is not None and sh._element.spPr.xfrm is not None else None
            flip_v = sh._element.spPr.xfrm.get('flipV') if sh._element.spPr is not None and sh._element.spPr.xfrm is not None else None
            if flip_v:
                ang = -ang
            if flip_h:
                ang = 180 - ang
            dash = ""
            try:
                ln = sh.line._get_or_add_ln()
                d = ln.find(qn('a:prstDash'))
                if d is not None and d.get('val') == 'dash':
                    dash = "background:repeating-linear-gradient(90deg,%s 0 8px,transparent 8px 14px);" % lc
            except Exception:
                pass
            bgcss = dash if dash else f"background:{lc};"
            parts.append(
                f'<div class="shape line" style="left:{x:.1f}px;top:{y:.1f}px;width:{length:.1f}px;height:{lw:.1f}px;'
                f'{bgcss}transform:rotate({ang:.2f}deg);transform-origin:0 50%"></div>')
            continue
        fill = color_of(sh.fill) if hasattr(sh, 'fill') else None
        lc, lw = line_color(sh)
        auto = ""
        try:
            auto = str(sh.auto_shape_type)
        except Exception:
            pass
        radius = "0"
        clip = ""
        if "OVAL" in auto:
            radius = "50%"
        elif "ROUNDED_RECTANGLE" in auto:
            try:
                radius = f"{max(6, min(w, h) * float(sh.adjustments[0])):.0f}px"
            except Exception:
                radius = "12px"
        elif "ISOSCELES_TRIANGLE" in auto:
            clip = "clip-path:polygon(50% 0,100% 100%,0 100%);"
        border = f"border:{lw:.1f}px solid {lc};" if lc and not clip else ""
        bgcss = f"background:{fill};" if fill else ""
        transform = f"transform:rotate({rot}deg);" if rot else ""
        inner = ""
        if sh.has_text_frame and sh.text.strip():
            if not title and idx > 1 and sh.name == "title":
                title = sh.text.strip()
            paras = []
            for p in sh.text_frame.paragraphs:
                align = {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right"}.get(p.alignment, "left")
                ls = p.line_spacing if p.line_spacing else 1.08
                sb = (p.space_after.pt * SCALE / 72.0) if p.space_after else 4 * SCALE / 72.0
                runs = []
                for r in p.runs:
                    f = r.font
                    size = (f.size.pt if f.size else 14) * SCALE / 72.0
                    col = "#F7FAFC"
                    try:
                        if f.color and f.color.rgb:
                            col = "#" + str(f.color.rgb)
                    except Exception:
                        pass
                    fam = f.name or "Calibri"
                    fam = {"Consolas": "'Consolas','SF Mono',monospace"}.get(
                        fam, "'Calibri','Carlito','Segoe UI',Arial,sans-serif")
                    runs.append(
                        f'<span style="font-size:{size:.1f}px;color:{col};'
                        f'font-weight:{700 if f.bold else 400};font-style:{"italic" if f.italic else "normal"};'
                        f'font-family:{fam}">{esc(r.text)}</span>')
                if runs:
                    paras.append(f'<p style="text-align:{align};line-height:{ls};margin:0 0 {sb:.1f}px 0">{"".join(runs)}</p>')
            anchor = str(sh.text_frame.vertical_anchor or "")
            justify = "center" if "MIDDLE" in anchor else "flex-start"
            inner = f'<div class="tx" style="justify-content:{justify}">{"".join(paras)}</div>'
        parts.append(
            f'<div class="shape" style="left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;'
            f'{bgcss}{border}border-radius:{radius};{clip}{transform}">{inner}</div>')
    parts.append("</section>")
    slides_html.append("\n".join(parts))
    titles.append(title or f"Slide {idx}")
    note = ""
    if slide.has_notes_slide:
        note = slide.notes_slide.notes_text_frame.text.strip()
    notes.append(note)

data = {"notes": notes, "titles": titles, "count": len(slides_html)}

page = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Big Data Analytics in Telecom — Group 8</title>
<meta name="description" content="Group 8 CS 7B: customer churn prediction and network optimization.">
<style>
*{box-sizing:border-box}html,body{margin:0;height:100%;background:#030b14;color:#f7fafc;
font-family:'Calibri','Carlito','Segoe UI',Arial,sans-serif;overflow:hidden}
#wrap{position:fixed;inset:0;display:flex;align-items:center;justify-content:center}
#stage{position:relative;width:1600px;height:900px;flex:0 0 auto;transform-origin:center center;
box-shadow:0 30px 90px rgba(0,0,0,.55);border-radius:6px;overflow:hidden;background:#061625}
.slide{position:absolute;inset:0;opacity:0;pointer-events:none;transition:opacity .45s ease,transform .45s ease;transform:translateX(26px)}
.slide.active{opacity:1;pointer-events:auto;transform:none;z-index:2}
.slide.prev{transform:translateX(-26px)}
.shape{position:absolute}
.tx{position:absolute;inset:0;display:flex;flex-direction:column;overflow:visible}
.tx p{white-space:pre-wrap;word-wrap:break-word}
.slide.active .shape{animation:rise .5s ease both}
@keyframes rise{from{opacity:0;translate:0 8px}to{opacity:1;translate:0 0}}
@media (prefers-reduced-motion:reduce){.slide{transition:none}.slide.active .shape{animation:none}}
/* controls */
#bar{position:fixed;left:50%;bottom:calc(14px + env(safe-area-inset-bottom));transform:translateX(-50%);
display:flex;gap:6px;align-items:center;background:rgba(6,22,37,.88);border:1px solid #24506e;
border-radius:999px;padding:7px 10px;z-index:50;backdrop-filter:blur(8px);transition:opacity .3s}
#bar.hidden{opacity:0;pointer-events:none}
#bar button{background:#0e2c44;color:#f7fafc;border:1px solid #24506e;border-radius:999px;
min-width:42px;height:42px;padding:0 13px;font-size:15px;cursor:pointer;font-family:inherit}
#bar button:hover{background:#123650}#bar button.on{background:#5eead4;color:#061625;font-weight:700}
#counter{font-family:Consolas,monospace;font-size:13px;color:#b7c9d6;min-width:64px;text-align:center}
#timer{font-family:Consolas,monospace;font-size:13px;color:#ffc24b;min-width:52px;text-align:center}
.zone{position:fixed;top:0;bottom:0;width:12%;z-index:20;cursor:pointer}
#zoneL{left:0}#zoneR{right:0}
/* notes drawer: hidden until explicitly opened */
#notes{position:fixed;top:0;right:0;bottom:0;width:min(430px,92vw);background:#081c2e;
border-left:2px solid #ffc24b;z-index:60;transform:translateX(105%);transition:transform .35s ease;
padding:22px 22px 90px;overflow-y:auto}
#notes.open{transform:none}
#notes h2{margin:0 0 4px;font-size:20px}#notes .sub{color:#7e97a9;font-size:13px;margin-bottom:14px}
#notesBody{font-size:16.5px;line-height:1.55;color:#e6eef5;white-space:pre-wrap}
#notesNext{margin-top:18px;padding-top:14px;border-top:1px solid #24506e;color:#b7c9d6;font-size:14px}
#notesClose{position:absolute;top:14px;right:14px;background:#0e2c44;color:#fff;border:1px solid #24506e;
border-radius:999px;width:38px;height:38px;font-size:17px;cursor:pointer}
/* overview */
#overview{position:fixed;inset:0;background:rgba(3,11,20,.96);z-index:70;display:none;padding:34px;overflow-y:auto}
#overview.open{display:block}
#overview h2{margin:0 0 18px}
#grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:14px}
.card{background:#0e2c44;border:1px solid #24506e;border-radius:12px;padding:16px;cursor:pointer;min-height:104px}
.card:hover{border-color:#5eead4}.card.cur{border-color:#ffc24b}
.card .n{font-family:Consolas,monospace;color:#5eead4;font-size:12px}
.card .t{font-size:16px;font-weight:700;margin-top:7px;line-height:1.3}
#blackout{position:fixed;inset:0;background:#000;z-index:80;display:none}
#blackout.white{background:#fff}
#laser{position:fixed;width:18px;height:18px;border-radius:50%;background:rgba(255,60,60,.9);
box-shadow:0 0 18px 6px rgba(255,60,60,.55);z-index:90;pointer-events:none;display:none;transform:translate(-50%,-50%)}
#help{position:fixed;left:14px;bottom:calc(14px + env(safe-area-inset-bottom));z-index:50;color:#7e97a9;
font-size:12.5px;background:rgba(6,22,37,.8);padding:8px 12px;border-radius:10px;border:1px solid #173a55}
@media (max-width:760px){#help{display:none}#bar button{min-width:38px;height:38px;padding:0 9px;font-size:14px}
#timer{display:none}}
body.notes-only #stage,body.notes-only .zone{display:none}
body.notes-only #notes{transform:none;width:100vw;border-left:none}
@media print{#bar,#help,.zone,#notes{display:none!important}html,body{overflow:visible}
#wrap{position:static}#stage{transform:none!important;box-shadow:none;width:auto;height:auto}
.slide{position:relative;opacity:1;pointer-events:auto;page-break-after:always;width:1600px;height:900px}}
</style>
</head>
<body>
<div id="wrap"><div id="stage">
__SLIDES__
</div></div>
<div class="zone" id="zoneL" title="Previous"></div><div class="zone" id="zoneR" title="Next"></div>
<div id="help">← → navigate · Space next · N notes · O overview · F fullscreen · B blackout · L laser</div>
<nav id="bar" aria-label="Presentation controls">
<button id="btnPrev" title="Previous (←)">‹</button>
<span id="counter">1 / __COUNT__</span>
<button id="btnNext" title="Next (→ / Space)">›</button>
<button id="btnNotes" title="Speaker notes (N)">Notes</button>
<button id="btnOverview" title="All slides (O)">Slides</button>
<button id="btnTimer" title="Start/pause timer">⏱</button><span id="timer">00:00</span>
<button id="btnFull" title="Fullscreen (F)">⛶</button>
</nav>
<aside id="notes" aria-label="Speaker notes">
<button id="notesClose" title="Close notes">×</button>
<h2 id="notesTitle">Speaker notes</h2><div class="sub" id="notesSub"></div>
<div id="notesBody"></div><div id="notesNext"></div>
</aside>
<div id="overview"><h2>All slides</h2><div id="grid"></div></div>
<div id="blackout"></div><div id="laser"></div>
<script>
const DATA=__DATA__;
const slides=[...document.querySelectorAll('.slide')];
let cur=0, laserOn=false, timerOn=false, elapsed=0, tick=null, hideT=null;
const $=id=>document.getElementById(id);
function fit(){const s=Math.min(innerWidth/1600,innerHeight/900);
  $('stage').style.transform=`scale(${s})`;}
addEventListener('resize',fit);fit();
function show(n,push=true){
  cur=Math.max(0,Math.min(slides.length-1,n));
  slides.forEach((el,i)=>{el.classList.toggle('active',i===cur);
    el.classList.toggle('prev',i<cur);});
  $('counter').textContent=(cur+1)+' / '+slides.length;
  document.title=(cur+1)+'. '+DATA.titles[cur]+' — Group 8';
  if(push)history.replaceState(null,'','#'+(cur+1));
  renderNotes(); markGrid();
}
const next=()=>show(cur+1), prev=()=>show(cur-1);
function renderNotes(){
  $('notesTitle').textContent='Slide '+(cur+1)+' — speaker notes';
  $('notesSub').textContent=DATA.titles[cur];
  $('notesBody').textContent=DATA.notes[cur]||'(No notes for this slide.)';
  $('notesNext').textContent=cur+1<slides.length?('Next: '+(cur+2)+'. '+DATA.titles[cur+1]):'Last slide.';
}
function toggleNotes(force){
  const open=force!==undefined?force:!$('notes').classList.contains('open');
  $('notes').classList.toggle('open',open);
  $('btnNotes').classList.toggle('on',open);
  if(open)renderNotes();
}
const grid=$('grid');
DATA.titles.forEach((t,i)=>{const d=document.createElement('div');d.className='card';
  d.innerHTML='<div class="n">SLIDE '+(i+1)+'</div><div class="t"></div>';
  d.querySelector('.t').textContent=t;
  d.onclick=()=>{show(i);$('overview').classList.remove('open')};grid.appendChild(d);});
function markGrid(){[...grid.children].forEach((c,i)=>c.classList.toggle('cur',i===cur));}
function toggleOverview(){$('overview').classList.toggle('open');markGrid();}
function toggleFull(){document.fullscreenElement?document.exitFullscreen():
  document.documentElement.requestFullscreen().catch(()=>{});}
function fmt(s){return String(Math.floor(s/60)).padStart(2,'0')+':'+String(s%60).padStart(2,'0');}
function toggleTimer(){timerOn=!timerOn;$('btnTimer').classList.toggle('on',timerOn);
  if(timerOn){tick=setInterval(()=>{elapsed++;$('timer').textContent=fmt(elapsed);},1000);}
  else clearInterval(tick);}
$('btnNext').onclick=next;$('btnPrev').onclick=prev;
$('zoneR').onclick=next;$('zoneL').onclick=prev;
$('btnNotes').onclick=()=>toggleNotes();
$('notesClose').onclick=()=>toggleNotes(false);
$('btnOverview').onclick=toggleOverview;
$('btnFull').onclick=toggleFull;
$('btnTimer').onclick=toggleTimer;
$('btnTimer').ondblclick=()=>{elapsed=0;$('timer').textContent='00:00';};
$('overview').onclick=e=>{if(e.target.id==='overview')toggleOverview();};
$('blackout').onclick=()=>$('blackout').style.display='none';
addEventListener('keydown',e=>{
  const k=e.key;
  if(['ArrowRight','ArrowDown','PageDown',' '].includes(k)){e.preventDefault();next();}
  else if(['ArrowLeft','ArrowUp','PageUp'].includes(k)){e.preventDefault();prev();}
  else if(k==='Home')show(0); else if(k==='End')show(slides.length-1);
  else if(k==='n'||k==='N')toggleNotes();
  else if(k==='o'||k==='O'||k==='Escape')toggleOverview();
  else if(k==='f'||k==='F')toggleFull();
  else if(k==='b'||k==='B'){const b=$('blackout');b.className='';b.style.display=b.style.display==='block'?'none':'block';}
  else if(k==='w'||k==='W'){const b=$('blackout');b.className='white';b.style.display=b.style.display==='block'?'none':'block';}
  else if(k==='l'||k==='L'){laserOn=!laserOn;$('laser').style.display=laserOn?'block':'none';
    document.body.style.cursor=laserOn?'none':'';}
  else if(/^[0-9]$/.test(k)){const n=parseInt(k);if(n>=1&&n<=slides.length)show(n-1);}
});
let tx=null;
addEventListener('touchstart',e=>{tx=e.touches[0].clientX;},{passive:true});
addEventListener('touchend',e=>{if(tx===null)return;const dx=e.changedTouches[0].clientX-tx;
  if(Math.abs(dx)>55){dx<0?next():prev();}tx=null;},{passive:true});
addEventListener('mousemove',e=>{
  if(laserOn){$('laser').style.left=e.clientX+'px';$('laser').style.top=e.clientY+'px';}
  $('bar').classList.remove('hidden');clearTimeout(hideT);
  hideT=setTimeout(()=>{if(!$('notes').classList.contains('open'))$('bar').classList.add('hidden');},3500);
});
const q=new URLSearchParams(location.search);
if(q.has('notes')){document.body.classList.add('notes-only');toggleNotes(true);}
const start=parseInt(location.hash.replace('#',''));
show(Number.isFinite(start)?start-1:0,false);
</script>
</body>
</html>
"""

page = page.replace("__SLIDES__", "\n".join(slides_html))
page = page.replace("__COUNT__", str(len(slides_html)))
page = page.replace("__DATA__", json.dumps(data, ensure_ascii=False))
os.makedirs(OUT_DIR, exist_ok=True)
out = os.path.join(OUT_DIR, "index.html")
with open(out, "w", encoding="utf-8") as f:
    f.write(page)
print(out, len(page), "bytes,", len(slides_html), "slides")
