"""Turns Dutch_Vocabulary.xlsx into one HTML page per level that looks like the Excel file:
same sheets (as tabs at the bottom), same colours, merged cells, links and sound buttons.

Run on its own:  python3 _build/to_html.py
(build.py also calls it automatically after saving the workbook.)
"""
import html
import json
import os
import re
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
XLSX = os.path.join(ROOT, "Dutch_Vocabulary.xlsx")
CHAR_PX = 7.6  # Excel column width unit -> pixels (Arial 11)


def sheet_id(name):
    return "s-" + re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def color(c):
    if c is None or c.type != "rgb" or not isinstance(c.rgb, str):
        return None
    rgb = c.rgb[-6:]
    return None if rgb.upper() == "000000" and c.rgb.startswith("00") and False else "#" + rgb


def cell_style(cell):
    st = []
    fl = cell.fill
    if fl is not None and fl.fill_type == "solid":
        bg = color(fl.start_color)
        if bg:
            st.append(f"background:{bg}")
    ft = cell.font
    if ft is not None:
        if ft.sz:
            st.append(f"font-size:{float(ft.sz):g}pt")
        if ft.b:
            st.append("font-weight:700")
        if ft.i:
            st.append("font-style:italic")
        if ft.u:
            st.append("text-decoration:underline")
        fc = color(ft.color) if ft.color is not None else None
        if fc:
            st.append(f"color:{fc}")
    al = cell.alignment
    if al is not None:
        if al.horizontal == "center":
            st.append("text-align:center")
        if al.vertical == "center":
            st.append("vertical-align:middle")
        if al.indent:
            st.append(f"padding-left:{6 + al.indent * 9:g}px")
    b = cell.border
    if b is not None and b.left is not None and b.left.style:
        st.append("border:1px solid #BDBDBD")
    return ";".join(st)


def render_sheet(ws, where, here, audio_text):
    cols = [c for c in "ABCDEFGHI"]
    widths = [ws.column_dimensions[c].width or 10 for c in cols]
    merged = {}
    covered = set()
    for rng in ws.merged_cells.ranges:
        r1, c1, r2, c2 = rng.min_row, rng.min_col, rng.max_row, rng.max_col
        merged[(r1, c1)] = (r2 - r1 + 1, c2 - c1 + 1)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    covered.add((r, c))

    out = [f'<table class="grid"><colgroup>']
    out += [f'<col style="width:{w * CHAR_PX:.0f}px">' for w in widths]
    out.append("</colgroup><tbody>")
    for r in range(1, ws.max_row + 1):
        row_cells = []
        empty = True
        for c in range(1, len(cols) + 1):
            if (r, c) in covered:
                continue
            cell = ws.cell(r, c)
            rs, cs = merged.get((r, c), (1, 1))
            attrs = ""
            if cs > 1:
                attrs += f' colspan="{cs}"'
            if rs > 1:
                attrs += f' rowspan="{rs}"'
            val = cell.value
            text = "" if val is None else str(val)
            if text or (cell.fill is not None and cell.fill.fill_type == "solid"):
                empty = False
            inner = html.escape(text).replace("\n", "<br>")
            link = cell.hyperlink.target if cell.hyperlink is not None else None
            if link is None and cell.hyperlink is not None and cell.hyperlink.location:
                link = "#" + cell.hyperlink.location
            if link:
                if link.startswith("audio/"):
                    say = html.escape(audio_text.get(link, ""), quote=True)
                    inner = (f'<button class="play" data-src="{html.escape(link, quote=True)}" '
                             f'data-say="{say}" title="{say}">🔊 Play</button>')
                elif link.startswith("#"):
                    target = link[1:].split("!")[0].strip("'")
                    if target in where:
                        f_ = where[target]
                        pre = "" if f_ == here else f_
                        inner = f'<a href="{pre}#{sheet_id(target)}" class="sheetlink">{inner}</a>'
                else:
                    inner = f'<a href="{html.escape(link, quote=True)}">{inner}</a>'
            style = cell_style(cell)
            row_cells.append(f'<td{attrs} style="{style}">{inner}</td>')
        h = ws.row_dimensions[r].height
        if empty:
            out.append('<tr class="gap"><td colspan="9"></td></tr>')
        else:
            mh = f' style="height:{h * 1.0:.0f}px"' if h and h >= 26 else ""
            out.append(f"<tr{mh}>" + "".join(row_cells) + "</tr>")
    out.append("</tbody></table>")
    return "".join(out)


CSS = """

/* ---- flashcards ---- */
.fc{max-width:620px;margin:4px 0 24px;font-family:Arial,'Noto Sans Ethiopic',Kefa,sans-serif}
.fc-head{background:#2E7D32;color:#fff;font-weight:700;font-size:14pt;padding:8px 12px;border-radius:6px 6px 0 0}
.fc-help{font-size:9.5pt;color:#546E7A;padding:6px 2px 0}
.fc-bar{display:flex;flex-wrap:wrap;gap:6px;align-items:center;padding:8px 0}
.fc-bar select,.fc-bar button,.fc-nav button,.fc-judge button,.fc-end button{font:inherit;font-size:10.5pt;border:1px solid #B0BEC5;background:#fff;border-radius:6px;padding:6px 10px;cursor:pointer;color:#263238}
.fc-bar button:hover,.fc-nav button:hover,.fc-end button:hover{background:#ECEFF1}
.fc-count{margin-left:auto;font-size:10pt;color:#455A64;white-space:nowrap}
.fc-progress{height:5px;background:#E0E0E0;border-radius:3px;overflow:hidden}
.fc-progress div{height:100%;width:0;background:#43A047;transition:width .25s}
.fc-card{perspective:1200px;margin:10px 0;cursor:pointer;outline:none;-webkit-tap-highlight-color:transparent;touch-action:pan-y}
.fc-inner{position:relative;height:250px;transition:transform .45s;transform-style:preserve-3d}
.fc-card.flipped .fc-inner{transform:rotateY(180deg)}
.fc-face{position:absolute;inset:0;border:2px solid #CFD8DC;border-radius:14px;background:#fff;box-shadow:0 3px 10px rgba(0,0,0,.08);
 display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;padding:50px 56px 26px;
 -webkit-backface-visibility:hidden;backface-visibility:hidden;overflow:auto}
.fc-back{transform:rotateY(180deg);background:#FAFFF6;border-color:#A5D6A7}
.fc-card:focus-visible .fc-face{border-color:#1565C0}
.fc-side{position:absolute;top:10px;left:14px;font-size:8.5pt;font-weight:700;letter-spacing:.06em;color:#90A4AE;text-transform:uppercase}
.fc button.play.fc-snd{position:absolute;top:8px;right:10px;width:44px;height:44px;border-radius:50%;border:0;background:#E3F2FD;font-size:20px;cursor:pointer;display:flex;align-items:center;justify-content:center}
.fc button.play.fc-snd:hover{background:#BBDEFB}.fc button.play.fc-snd.playing{background:#FFCDD2}
.fc-tag{display:inline-block;font-size:10pt;font-weight:700;color:#fff;background:#78909C;border-radius:4px;padding:2px 8px;margin-bottom:8px}
.fc-tag.de{background:#1565C0}.fc-tag.het{background:#C62828}.fc-tag.hebben{background:#2E7D32}.fc-tag.zijn{background:#EF6C00}
.fc-word{font-size:26pt;font-weight:700;color:#1B5E20;line-height:1.2;overflow-wrap:anywhere}
.fc-word.long{font-size:17pt}
.fc-en{font-size:18pt;font-weight:700;color:#263238;line-height:1.25}
.fc-en.long{font-size:13pt}
.fc-en.xlong{font-size:11.5pt;font-weight:600}
.fc-word.xlong{font-size:14pt}
.fc-x{font-size:11pt;color:#424242;margin-top:8px}
.fc-say{font-size:10.5pt;color:#616161;font-style:italic;margin-top:6px}
.fc-f{font-size:12pt;color:#4E342E;margin-top:2px}
.fc-tap{position:absolute;bottom:8px;left:0;right:0;font-size:8.5pt;color:#B0BEC5}
.fc-nav,.fc-judge{display:flex;gap:8px}
.fc-nav button,.fc-judge button{flex:1;padding:10px;font-weight:700}
.fc-judge{margin-top:8px}
.fc-judge .again{border-color:#EF9A9A;color:#C62828;background:#FFF5F5}
.fc-judge .know{border-color:#A5D6A7;color:#2E7D32;background:#F5FFF5}
.fc-end{display:none;text-align:center;border:2px solid #A5D6A7;border-radius:14px;padding:22px;margin:10px 0;background:#F5FFF5}
.fc-end b{font-size:16pt;color:#2E7D32}
.fc-end p{margin:8px 0 14px;color:#37474F}
.fc-end button{margin:4px;font-weight:700}
.fc.finished .fc-card,.fc.finished .fc-nav,.fc.finished .fc-judge{display:none}
.fc.finished .fc-end{display:block}
@media (max-width:900px){
 .fc{max-width:none;margin:2px 0 18px}
 .fc-head{font-size:12.5pt}
 .fc-bar{gap:6px}
 .fc-bar label{flex:1 1 45%;display:flex;flex-direction:column;font-size:9pt;color:#546E7A}
 .fc-bar select{width:100%;padding:9px 8px;font-size:11pt}
 .fc-bar button{flex:1 1 45%;padding:10px 8px;font-size:11pt}
 .fc-count{flex:1 1 100%;margin:0;text-align:center}
 .fc-inner{height:min(62vw,280px);min-height:220px}
 .fc-face{padding:54px 16px 26px}
 .fc-word{font-size:22pt}.fc-word.long{font-size:15pt}
 .fc-en{font-size:16pt}.fc-en.long{font-size:12pt}.fc-en.xlong{font-size:10.5pt}.fc-word.xlong{font-size:13pt}
 .fc-nav button,.fc-judge button{padding:14px 6px;font-size:11.5pt}
 .fc button.play.fc-snd{width:48px;height:48px;padding:0;margin:0}
}
*{box-sizing:border-box}
html,body{margin:0;height:100%;font-family:Arial,Helvetica,'Noto Sans Ethiopic',Kefa,Nyala,sans-serif;font-size:11pt;color:#212121;background:#e9eef2}
#sheets{position:absolute;top:0;left:0;right:0;bottom:38px;overflow:auto;background:#fff}
.sheet{display:none;padding:14px 18px 60px}
.sheet.active{display:block}
table.grid{border-collapse:collapse;table-layout:fixed;width:max-content;max-width:none}
table.grid td{padding:3px 6px;vertical-align:top;line-height:1.35;overflow-wrap:anywhere}
tr.gap td{height:12px;padding:0}
a{color:inherit}
a.sheetlink{cursor:pointer}
button.play{all:unset;cursor:pointer;color:#1565C0;font-weight:700;font-size:10pt;text-decoration:underline;white-space:nowrap}
button.play:hover{color:#0D47A1}
button.play.playing{color:#C62828;background:#FFEBEE;border-radius:3px}
#tabs{position:absolute;left:0;right:0;bottom:0;height:38px;display:flex;align-items:stretch;background:#dfe3e6;border-top:1px solid #b0b8bf}
#tabnav{display:flex;align-items:center;padding:0 6px;gap:2px}
#tabnav button{border:0;background:none;font-size:14px;cursor:pointer;padding:4px 7px;color:#37474F}
#tabnav button:hover{background:#c9cfd4;border-radius:3px}
#tablist{display:flex;overflow-x:auto;scrollbar-width:thin;flex:1}
#tablist a{flex:0 0 auto;display:flex;align-items:center;padding:0 14px;font-size:10pt;text-decoration:none;color:#263238;
 border-right:1px solid #b0b8bf;border-bottom:4px solid transparent;white-space:nowrap;background:#eef1f3}
#tablist a:hover{background:#fff}
#tablist a.active{background:#fff;font-weight:700;border-bottom-color:var(--tab)}
#tablist a span{display:inline-block;width:8px;height:8px;border-radius:2px;margin-right:6px;background:var(--tab)}
#levels{display:flex;align-items:center;gap:4px;padding:0 8px;border-left:1px solid #b0b8bf;background:#d3d9dd}
#levels a{font-size:10pt;text-decoration:none;color:#263238;padding:4px 9px;border-radius:4px;white-space:nowrap}
#levels a:hover{background:#fff}
#levels a.cur{background:#263238;color:#fff;font-weight:700}
#toast{position:fixed;right:16px;bottom:50px;background:#263238;color:#fff;padding:8px 12px;border-radius:6px;font-size:10pt;display:none;max-width:360px}
@media print{#tabs{display:none}#sheets{position:static;overflow:visible}.sheet{display:block;page-break-after:always}}
/* ---- mobile (phones / small tablets only; desktop unchanged) ---- */
@media (max-width:900px){
 html{-webkit-text-size-adjust:100%;text-size-adjust:100%}
 #sheets{bottom:calc(84px + env(safe-area-inset-bottom))}
 .sheet{padding:8px 8px 40px}
 table.grid,table.grid tbody,table.grid tr,table.grid td{display:block;width:auto!important}
 table.grid{width:100%!important;max-width:100%}
 table.grid colgroup{display:none}
 table.grid tr{height:auto!important}
 table.grid td{padding:6px 10px!important;line-height:1.45;min-height:0}
 table.grid td:empty{display:none}
 table.grid tr.gap td{display:block;height:10px;padding:0!important}
 table.grid tr.mhead{display:none}
 table.grid tr.mcard{margin:6px 0;border:1px solid #BDBDBD;border-radius:8px;overflow:hidden;background:#fff}
 table.grid tr.mcard td{border:0!important;border-top:1px solid #E0E0E0!important}
 table.grid tr.mcard td:first-child{border-top:0!important}
 table.grid td[data-label]::before{content:attr(data-label);display:inline-block;width:100%;font-size:8pt;font-weight:700;font-style:normal;letter-spacing:.04em;text-transform:uppercase;color:#78909C;margin-bottom:2px;text-decoration:none}
 table.grid td[style*="font-size:22pt"]{font-size:16pt!important}
 table.grid td[style*="font-size:20pt"]{font-size:15pt!important}
 table.grid td[style*="font-size:14pt"]{font-size:12pt!important}
 button.play{display:inline-block;padding:6px 10px;margin:2px 0;font-size:11pt;background:#E3F2FD;border-radius:6px;text-decoration:none}
 button.play.playing{background:#FFEBEE}
 #tabs{height:auto;flex-wrap:wrap;align-items:stretch;padding-bottom:env(safe-area-inset-bottom)}
 #tablist{order:-1;flex:1 0 100%;height:42px;border-bottom:1px solid #b0b8bf;-webkit-overflow-scrolling:touch}
 #tablist a{padding:0 12px}
 #tabnav{flex:0 0 auto;height:42px;padding:0 2px}
 #tabnav button{font-size:17px;padding:6px 7px}
 #levels{flex:1 1 0;min-width:0;height:42px;justify-content:flex-end;overflow-x:auto;padding:0 4px;gap:2px}
 #levels a{padding:6px 6px;font-size:9.5pt}
 #toast{left:12px;right:12px;bottom:96px;max-width:none}
}
"""

JS = """
const sheets=[...document.querySelectorAll('.sheet')];
const tabs=[...document.querySelectorAll('#tablist a')];
const box=document.getElementById('sheets');
function show(id,keepScroll){
  if(!document.getElementById(id)) id=sheets[0].id;
  sheets.forEach(s=>s.classList.toggle('active',s.id===id));
  tabs.forEach(t=>{const on=t.dataset.id===id;t.classList.toggle('active',on);if(on)t.scrollIntoView({block:'nearest',inline:'nearest'});});
  if(!keepScroll) box.scrollTop=0;
  dispatchEvent(new Event('resize'));  // lets the flashcards on this sheet re-measure
  document.title=document.querySelector('#'+id).dataset.name+' — Dutch Vocabulary';
}
window.addEventListener('hashchange',()=>show(location.hash.slice(1)));
show(location.hash.slice(1)||sheets[0].id,true);
function step(d){const i=sheets.findIndex(s=>s.classList.contains('active'));const n=sheets[Math.min(sheets.length-1,Math.max(0,i+d))];location.hash=n.id;}
document.getElementById('prev').onclick=()=>step(-1);
document.getElementById('next').onclick=()=>step(1);
document.getElementById('first').onclick=()=>{location.hash=sheets[0].id};
document.getElementById('last').onclick=()=>{location.hash=sheets[sheets.length-1].id};
document.addEventListener('keydown',e=>{if(e.altKey&&e.key==='ArrowRight')step(1);if(e.altKey&&e.key==='ArrowLeft')step(-1);});

// ---- sound
const player=new Audio();let current=null;const toast=document.getElementById('toast');
function note(msg){toast.textContent=msg;toast.style.display='block';clearTimeout(note.t);note.t=setTimeout(()=>toast.style.display='none',4000);}
function speak(text){
  if(!('speechSynthesis' in window)){note('This viewer cannot play sound. Open the file in Chrome or Safari.');return;}
  const u=new SpeechSynthesisUtterance(text);u.lang='nl-NL';
  const v=speechSynthesis.getVoices().find(v=>v.lang&&v.lang.toLowerCase().startsWith('nl'));if(v)u.voice=v;
  speechSynthesis.cancel();speechSynthesis.speak(u);
}
function done(){if(current){current.classList.remove('playing');current=null;}}
player.addEventListener('ended',done);
document.addEventListener('click',e=>{
  const b=e.target.closest('button.play');if(!b)return;
  if(current===b&&!player.paused){player.pause();done();return;}
  done();current=b;b.classList.add('playing');
  player.src=b.dataset.src;
  player.play().catch(()=>{done();note('Audio file could not play here — using the browser voice instead.');speak(b.dataset.say);});
});
player.addEventListener('error',()=>{const b=current;done();if(b){note('Audio file could not play here — using the browser voice instead.');speak(b.dataset.say);}});

// ---- flashcards
const FCK={noun:'Nouns',verb:'Verbs',word:'Other words',phrase:'Phrases'};
function esc(t){return String(t??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));}
document.querySelectorAll('.fc').forEach(root=>{
  const all=JSON.parse(root.dataset.cards);
  const kinds=[...new Set(all.map(c=>c.k))];
  root.innerHTML=`<div class="fc-head">🃏 FLASH CARDS — test yourself</div>
  <div class="fc-help">Tap the card to turn it over · 🔊 plays the word · swipe or use ◀ ▶ · keyboard: space = turn, ← → = move</div>
  <div class="fc-bar">
   <label>Show first <select class="fc-mode"><option value="nl">Dutch → English</option><option value="en">English → Dutch</option></select></label>
   <label>Cards <select class="fc-kind"><option value="all">All (${all.length})</option>${kinds.map(k=>`<option value="${k}">${FCK[k]} (${all.filter(c=>c.k===k).length})</option>`).join('')}</select></label>
   <button class="fc-shuffle" type="button">🔀 Shuffle</button><button class="fc-restart" type="button">↺ Start again</button>
   <span class="fc-count"></span></div>
  <div class="fc-progress"><div></div></div>
  <div class="fc-card" tabindex="0" role="button" aria-label="Flash card — press to turn over"><div class="fc-inner">
   <div class="fc-face fc-front"></div><div class="fc-face fc-back"></div></div></div>
  <div class="fc-nav"><button class="fc-prev" type="button">◀ Previous</button><button class="fc-flip" type="button">Turn over</button><button class="fc-next" type="button">Next ▶</button></div>
  <div class="fc-judge"><button class="again" type="button">✗ Again</button><button class="know" type="button">✓ I knew it</button></div>
  <div class="fc-end"></div>`;
  const $=s=>root.querySelector(s);
  const cardEl=$('.fc-card'),front=$('.fc-front'),back=$('.fc-back');
  let deck=[],i=0,known=new Set(),missed=new Set();
  function build(list){deck=list.slice();i=0;known=new Set();missed=new Set();root.classList.remove('finished');draw();}
  function filtered(){const k=$('.fc-kind').value;return all.filter(c=>k==='all'||c.k===k);}
  function snd(c){return `<button class="play fc-snd" type="button" title="Play" aria-label="Play sound" data-src="${esc(c.a)}" data-say="${esc(c.say)}">🔊</button>`;}
  function dutch(c){return `${c.t?`<span class="fc-tag ${esc(c.t)}">${esc(c.t)}</span>`:''}<div class="fc-word${c.w.length>34?' xlong':c.w.length>18?' long':''}">${esc(c.w)}</div>`;}
  function english(c){return `<div class="fc-en${c.en.length>90?' xlong':c.en.length>40?' long':''}">${esc(c.en)}</div>`;}
  function details(c){return `${c.x?`<div class="fc-x">${esc(c.x)}</div>`:''}<div class="fc-say">${esc(c.s)}</div><div class="fc-f">${esc(c.f)}</div>`;}
  function draw(){
    const c=deck[i];cardEl.classList.remove('flipped');
    const nlFirst=$('.fc-mode').value==='nl';
    front.innerHTML=`<span class="fc-side">${nlFirst?'Dutch':'English'}</span>${snd(c)}`+(nlFirst?dutch(c):english(c))+`<span class="fc-tap">tap to see the ${nlFirst?'meaning':'Dutch'}</span>`;
    back.innerHTML=`<span class="fc-side">${nlFirst?'Meaning':'Dutch'}</span>${snd(c)}`+(nlFirst?english(c)+`<div class="fc-x" style="color:#1B5E20;font-weight:700">${c.t?esc(c.t)+' ':''}${esc(c.w)}</div>`:dutch(c))+details(c);
    $('.fc-count').textContent=`Card ${i+1} of ${deck.length} · ✓ ${known.size} · ✗ ${missed.size}`;
    $('.fc-progress div').style.width=`${100*(known.size+missed.size)/deck.length}%`;
    $('.fc-prev').disabled=i===0;
    fit();
  }
  // grow the card when the text needs more room (e.g. long idioms on a phone)
  const inner=$('.fc-inner');
  function contentH(face){let h=0;for(const c of face.children){const cs=getComputedStyle(c);if(cs.position==='absolute')continue;h+=c.offsetHeight+parseFloat(cs.marginTop)+parseFloat(cs.marginBottom);}
    const fs=getComputedStyle(face);return h+parseFloat(fs.paddingTop)+parseFloat(fs.paddingBottom)+parseFloat(fs.borderTopWidth)*2+6;}
  function fit(){inner.style.height='';const need=Math.max(contentH(front),contentH(back));if(need>inner.clientHeight+2)inner.style.height=Math.ceil(need)+'px';}
  addEventListener('resize',()=>{if(root.offsetParent)fit();});
  function flip(){cardEl.classList.toggle('flipped');}
  function go(d){const n=i+d;if(n<0)return;if(n>=deck.length){finish();return;}i=n;draw();}
  function judge(ok){const c=deck[i];(ok?known:missed).add(c);(ok?missed:known).delete(c);go(1);}
  function finish(){
    root.classList.add('finished');
    const m=[...missed];
    $('.fc-end').innerHTML=`<b>Finished! ✓ ${known.size} of ${deck.length} known</b><p>${m.length?`You marked ${m.length} card${m.length>1?'s':''} “Again”.`:'Well done — veel succes!'}</p>`+
      (m.length?`<button class="fc-missed" type="button">Practise the ${m.length} I missed</button>`:'')+`<button class="fc-again-all" type="button">↺ Start again</button>`;
    const bm=$('.fc-missed');if(bm)bm.onclick=()=>build(m);
    $('.fc-again-all').onclick=()=>build(filtered());
    $('.fc-progress div').style.width='100%';
  }
  cardEl.addEventListener('click',e=>{if(e.target.closest('button.play'))return;flip();});
  $('.fc-flip').onclick=flip;$('.fc-next').onclick=()=>go(1);$('.fc-prev').onclick=()=>go(-1);
  $('.again').onclick=()=>judge(false);$('.know').onclick=()=>judge(true);
  $('.fc-shuffle').onclick=()=>{const d=filtered();for(let k=d.length-1;k>0;k--){const j=Math.floor(Math.random()*(k+1));[d[k],d[j]]=[d[j],d[k]];}build(d);};
  $('.fc-restart').onclick=()=>build(filtered());
  $('.fc-kind').onchange=()=>build(filtered());
  $('.fc-mode').onchange=draw;
  root.addEventListener('keydown',e=>{
    if(e.altKey||e.ctrlKey||e.metaKey||/SELECT|BUTTON/.test(e.target.tagName)&&e.key===' ')return;
    if(e.key===' '||e.key==='Enter'){if(e.target.tagName==='SELECT')return;e.preventDefault();flip();}
    else if(e.key==='ArrowRight'){e.preventDefault();go(1);}else if(e.key==='ArrowLeft'){e.preventDefault();go(-1);}
  });
  // swipe on phones
  let sx=null,sy=null;
  cardEl.addEventListener('touchstart',e=>{sx=e.touches[0].clientX;sy=e.touches[0].clientY;},{passive:true});
  cardEl.addEventListener('touchend',e=>{if(sx===null)return;const dx=e.changedTouches[0].clientX-sx,dy=e.changedTouches[0].clientY-sy;sx=null;
    if(Math.abs(dx)>50&&Math.abs(dx)>Math.abs(dy)*1.5){e.preventDefault();go(dx<0?1:-1);}},{passive:false});
  build(all);
});
// ---- mobile: give every table cell the name of its column (shown only on small screens)
document.querySelectorAll('table.grid').forEach(t=>{
  const W=t.querySelectorAll('col').length||6;
  let head=null,last=null;
  const isHead=tr=>{const c=[...tr.cells];return c.length>1&&c.every(td=>/color:\\s*#FFFFFF/i.test(td.getAttribute('style')||''));};
  const spans=c=>c.map(td=>td.colSpan).join(',');
  [...t.rows].forEach(tr=>{
    const c=[...tr.cells];
    if(c.length===1&&c[0].colSpan>=W){head=null;return;}
    if(isHead(tr)){head=[];let p=0;c.forEach(td=>{const n=td.textContent.replace(/\\s+/g,' ').trim();for(let k=0;k<td.colSpan;k++)head[p+k]={n,start:p};p+=td.colSpan;});head.spans=spans(c);last=head;tr.classList.add('mhead');return;}
    // after a full-width divider (e.g. the A, B, C letters in a word list) keep the last header if the columns still line up
    if(!head&&last&&c.length>1&&spans(c)===last.spans)head=last;
    if(!head||c.length<2)return;
    let p=0,any=false;
    c.forEach(td=>{const h=head[p];if(h&&h.n)td.dataset.label=h.n;any=any||!!h;p+=td.colSpan;});
    if(any)tr.classList.add('mcard');
  });
});
// keep the page above the bottom bar on small screens (the bar is taller there)
const mq=matchMedia('(max-width:900px)');
function fitBar(){box.style.bottom=mq.matches?document.getElementById('tabs').offsetHeight+'px':'';}
fitBar();addEventListener('resize',fitBar);
"""


LEVELS = [("A", "Level A — Everyday basics (A1)", 1, 12),
          ("B", "Level B — Elementary (A2)", 13, 24),
          ("C", "Level C — Intermediate (B1)", 25, 32),
          ("D", "Level D — Advanced (B2)", 33, 99)]


def level_file(letter):
    # Level A is the home page of the site, so it is always index.html
    return "index.html" if letter == "A" else f"Dutch_Vocabulary_Level_{letter}.html"


def topic_num(name):
    m = re.match(r"(\d+) ", name)
    return int(m.group(1)) if m else None


def export(xlsx=XLSX, out_dir=ROOT, audio_text=None, flashcards=None):
    audio_text = audio_text or {}
    flashcards = flashcards or {}
    wb = load_workbook(xlsx)
    common = [n for n in wb.sheetnames if topic_num(n) is None]  # Start Here, Contents
    groups = []
    for letter, label, lo, hi in LEVELS:
        topics = [n for n in wb.sheetnames if topic_num(n) is not None and lo <= topic_num(n) <= hi]
        if topics:
            groups.append((letter, label, topics))
    # where does each sheet live? (common sheets: in the current file)
    owner = {}
    for letter, _, topics in groups:
        for n in topics:
            owner[n] = level_file(letter)
    rendered_common = {}
    for letter, label, topics in groups:
        here = level_file(letter)
        where = dict(owner)
        where.update({n: here for n in common})
        parts, tabs = [], []
        for name in common + topics:
            ws = wb[name]
            sid = sheet_id(name)
            tc = ws.sheet_properties.tabColor
            tab_color = "#" + tc.rgb[-6:] if tc is not None and isinstance(tc.rgb, str) else "#90A4AE"
            parts.append(f'<section class="sheet" id="{sid}" data-name="{html.escape(name, quote=True)}">'
                         # the flashcard deck comes first, above the word tables
                         + (f'<div class="fc" data-cards="{html.escape(json.dumps(flashcards[name], ensure_ascii=False), quote=True)}"></div>'
                            if flashcards.get(name) else "")
                         + render_sheet(ws, where, here, audio_text)
                         + "</section>")
            tabs.append(f'<a href="#{sid}" data-id="{sid}" style="--tab:{tab_color}"><span></span>{html.escape(name)}</a>')
        others = "".join(
            f'<a class="lvl{" cur" if l == letter else ""}" href="{level_file(l)}">{"● " if l == letter else ""}Level {l}</a>'
            for l, _, _ in groups)
        page = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Dutch Vocabulary — {html.escape(label)}</title><style>{CSS}</style></head>
<body>
<div id="sheets">{''.join(parts)}</div>
<div id="tabs"><div id="tabnav"><button id="first" title="First sheet">⏮</button><button id="prev" title="Previous sheet (Alt+←)">◀</button><button id="next" title="Next sheet (Alt+→)">▶</button><button id="last" title="Last sheet">⏭</button></div>
<div id="tablist">{''.join(tabs)}</div><div id="levels">{others}</div></div>
<div id="toast"></div>
<script>{JS}</script>
</body></html>"""
        path = os.path.join(out_dir, here)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(page)
        print(f"saved {path} ({len(common) + len(topics)} sheets)")


if __name__ == "__main__":
    sys.path.insert(0, HERE)
    import build  # noqa: E402
    sys.argv = ["build", "--no-audio"]
    build.main()
