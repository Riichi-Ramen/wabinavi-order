/* 📢 KOMUNIKAT（連絡事項）  2026-12-29 v2：双方向・見出し・一覧・勤務外の従業員
   ホール・店主・キッチン・全員（勤務外を含む）の間の連絡。受け取った側は「了解／対応中／対応済み／問題あり／緊急連絡乞う」で返信。
   reservations.html・kitchen.html・komunikat.html（勤務外の従業員が自分のスマホで開く専用ページ）が読み込む。
   API は 50_Komunikat.gs（POST のみ）。
   画面が自分でDOMを作る：①上部バナー（自分宛の未対応を点滅表示）②「📢 KOMUNIKAT」ボタン③開くと「日付・見出し・発信者」の一覧、「✏️ 新規作成」で送信フォーム。
   KOMUNIKAT_CFG: { getPw, from, fixedFrom, receive:['Sala',...], sendKeys:['Sala',...], standalone, gas } */
(function(){
  'use strict';
  var CFG = window.KOMUNIKAT_CFG || {};
  var GAS = CFG.gas || 'https://script.google.com/macros/s/AKfycbztP0245VXY7DRrjOQC9m4tu-DWKcGzPwT0QzBNgxfLxgczmYmQYlP8ErEz4umoJ3FN/exec';
  var FROMS = ['Sala / ホール','Właściciel / 店主','Kuchnia / キッチン','Inne / その他'];
  var TOS   = ['Sala / ホール','Właściciel / 店主','Kuchnia / キッチン','Wszyscy / 全員（勤務外を含む）'];
  var TO_DEFAULT = {'Sala':'Kuchnia','Właściciel':'Sala','Kuchnia':'Sala','Inne':'Wszyscy'};   // 送信元ごとの、宛先の初期値
  var RECV  = CFG.receive  || ['Sala','Właściciel','Wszyscy'];   // この画面が「自分宛」とみなす宛先
  var SENDK = CFG.sendKeys || ['Sala','Właściciel'];             // この画面から送る側の名前（返信の気づき用）
  var STAND = !!CFG.standalone;
  var BTN = [
    {s:'ack',     ic:'👍', pl:'Przyjęte',          ja:'了解',         cls:'k-ack'},
    {s:'working', ic:'🔧', pl:'W trakcie',         ja:'対応中',       cls:'k-work'},
    {s:'done',    ic:'✅', pl:'Załatwione',        ja:'対応済み',     cls:'k-done'},
    {s:'problem', ic:'⚠️', pl:'Problem',           ja:'問題あり',     cls:'k-prob'},
    {s:'urgent',  ic:'🚨', pl:'Pilny kontakt!',    ja:'緊急連絡乞う', cls:'k-urg'}
  ];
  var LBL = {}; BTN.forEach(function(b){ LBL[b.s] = b; });
  var items = [], seen = {}, firstLoad = true, stopped = false, timer = null, openModal = false, titleT = null, audio = null;
  var view = 'list', filter = 'all', expanded = {}, serverNow = '', sig = '', hashDone = false;
  var ORIG_TITLE = document.title;

  function pw(){
    try { var g = CFG.getPw && CFG.getPw(); if (g) return g; } catch(e){}
    try { return localStorage.getItem('wabi_staff_pw') || sessionStorage.getItem('wabi_kds_pw') || ''; } catch(e){ return ''; }
  }
  function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
  function post(o){
    var ac = new AbortController(), t = setTimeout(function(){ ac.abort(); }, 20000);
    return fetch(GAS, {method:'POST', signal:ac.signal, headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify(o)})
      .then(function(r){ clearTimeout(t); return r.json(); }, function(e){ clearTimeout(t); throw e; });
  }
  function hhmm(at){ return String(at||'').slice(11,16); }
  function dayOf(at){ return String(at||'').slice(8,10)+'.'+String(at||'').slice(5,7); }
  function key(s){ return String(s||'').split(' / ')[0]; }
  function tsOf(s){
    var m = String(s||'').match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})/);
    return m ? Date.UTC(+m[1], +m[2]-1, +m[3], +m[4], +m[5], +m[6]) : 0;
  }
  function ageH(m){ var a = tsOf(serverNow), b = tsOf(m.at); return (a && b) ? (a - b) / 3600000 : 0; }
  function titleOf(m){ return m.title || String(m.text||'').replace(/\s+/g,' ').slice(0,40); }
  function who(){ try { return localStorage.getItem('wabi_kom_who') || ''; } catch(e){ return ''; } }

  /* この端末から送った連絡のID（自分が送ったものが自分の画面で点滅しないように） */
  function sentMap(){ try { return JSON.parse(localStorage.getItem('wabi_kom_sent') || '{}') || {}; } catch(e){ return {}; } }
  function rememberSent(id){
    try { var m = sentMap(); m[id] = Date.now(); var ks = Object.keys(m).sort(function(a,b){ return m[b]-m[a]; });
      var o = {}; ks.slice(0,60).forEach(function(k){ o[k] = m[k]; }); localStorage.setItem('wabi_kom_sent', JSON.stringify(o)); } catch(e){}
  }

  /* ── 誰に関係する連絡か ── */
  function itemTo(m){ return key(m.to) || 'Sala'; }                 // 古い連絡（宛先なし）はホール宛とみなす
  function forMe(m){ return RECV.indexOf(itemTo(m)) >= 0; }
  function mine(m){ return !!sentMap()[m.id]; }
  function fromMe(m){ return SENDK.indexOf(key(m.from)) >= 0; }
  function recvSide(m){ return forMe(m) && !mine(m) && m.status !== 'done'; }                  // 受け取る側：返信するまで出す
  function sendSide(m){ return (mine(m) || fromMe(m)) && (m.status === 'urgent' || m.status === 'problem'); }   // 送った側：相手が「問題あり／緊急」と返したとき
  function inBanner(m){ return ageH(m) <= 72 && (recvSide(m) || sendSide(m)); }
  function needsAttention(m){ return m.status === 'urgent' || (m.status === '' && recvSide(m)); }

  /* ── 見た目 ── */
  var css = document.createElement('style');
  css.textContent = [
    '#kom-bar{position:fixed;top:0;left:0;right:0;z-index:70;display:none;flex-direction:column;gap:6px;padding:6px;max-height:70vh;overflow:auto;background:rgba(40,10,6,.35)}',
    '#kom-bar.on{display:flex}',
    '.kom-card{background:#fff8e1;border:3px solid #e0a800;border-radius:12px;padding:.6rem .7rem;font:14px/1.45 system-ui,sans-serif;color:#3a2600;box-shadow:0 4px 14px rgba(0,0,0,.3)}',
    '.kom-card.new{animation:komBlink 1s steps(2,start) infinite}',
    '.kom-card.urgent{background:#c0281a;border-color:#7a0f06;color:#fff;font-size:16px}',
    '.kom-card.urgent.new{animation:komBlinkU .8s steps(2,start) infinite}',
    '.kom-card.prob{border-color:#c0281a}',
    '@keyframes komBlink{50%{background:#ffd54f;border-color:#c0281a}}',
    '@keyframes komBlinkU{50%{background:#ff5a47;border-color:#fff}}',
    '.kom-h{display:flex;gap:.5rem;align-items:baseline;flex-wrap:wrap;font-size:.78em;opacity:.95}',
    '.kom-h b{font-size:1.05em}',
    '.kom-ti{font-size:1.1em;font-weight:800;margin:.2rem 0 0;word-break:break-word}',
    '.kom-t{font-size:1.02em;font-weight:600;margin:.2rem 0;white-space:pre-wrap;word-break:break-word}',
    '.kom-hist{font-size:.78em;margin:.2rem 0;opacity:.95}',
    '.kom-hist div{margin:1px 0}',
    '.kom-btns{display:flex;flex-wrap:wrap;gap:5px;margin-top:.35rem}',
    '.kom-btns button{font:inherit;font-weight:700;font-size:.82em;line-height:1.2;border-radius:9px;border:2px solid;padding:.45rem .55rem;cursor:pointer;background:#fff;color:#333;flex:1 1 90px;min-height:44px}',
    '.kom-btns button small{display:block;font-weight:400;font-size:.8em}',
    '.k-ack{border-color:#2d7a3a!important;color:#2d7a3a!important}.k-work{border-color:#1565c0!important;color:#1565c0!important}',
    '.k-done{border-color:#2d7a3a!important;background:#2d7a3a!important;color:#fff!important}.k-prob{border-color:#e65100!important;color:#e65100!important}',
    '.k-urg{border-color:#7a0f06!important;background:#7a0f06!important;color:#fff!important}',
    '.kom-card.urgent .k-urg{border-color:#fff!important}',
    '.kom-cm{display:flex;gap:5px;margin-top:.35rem}',
    '.kom-cm input{font:inherit;font-size:.85em;padding:.35rem .5rem;border:1.5px solid #bbb;border-radius:8px;min-width:0}',
    '.kom-cm input.c{flex:1}.kom-cm input.w{width:7.5em}',
    '#kom-fab{position:fixed;left:10px;bottom:10px;z-index:60;font:700 14px/1.2 system-ui,sans-serif;background:#c0392b;color:#fff;border:0;border-radius:24px;padding:.65rem .95rem;box-shadow:0 3px 10px rgba(0,0,0,.35);cursor:pointer}',
    '#kom-fab small{display:block;font-weight:400;font-size:.75em}',
    '#kom-fab .n{display:inline-block;min-width:1.4em;background:#fff;color:#c0392b;border-radius:10px;padding:0 .35em;margin-left:.3em;font-size:.9em}',
    '#kom-fab.new{animation:komBlinkF 1s steps(2,start) infinite}',
    '@keyframes komBlinkF{50%{background:#ffb300;color:#3a2600}}',
    '#kom-modal{position:fixed;inset:0;z-index:80;background:rgba(0,0,0,.55);display:none;align-items:flex-start;justify-content:center;padding:10px;overflow:auto}',
    '#kom-modal.on{display:flex}',
    '#kom-box{background:#fffaf2;border-radius:14px;width:100%;max-width:640px;padding:.9rem;font:14px/1.45 system-ui,sans-serif;color:#3a2600}',
    '#kom-box h3{margin:0 0 .5rem;font-size:1.05rem;display:flex;justify-content:space-between;align-items:center}',
    '#kom-box textarea,#kom-box input.t{width:100%;box-sizing:border-box;font:inherit;padding:.5rem;border:1.5px solid #bbb;border-radius:8px}',
    '#kom-box textarea{min-height:5em}',
    '#kom-box select{font:inherit;padding:.4rem;border-radius:8px;border:1.5px solid #bbb;max-width:100%}',
    '#kom-box label.f{display:block;font-size:.8em;color:#7a6858;margin:.5rem 0 .15rem}',
    '#kom-box .row{display:flex;gap:.6rem;align-items:center;flex-wrap:wrap;margin:.4rem 0}',
    '#kom-box .two{display:flex;gap:.6rem;flex-wrap:wrap}#kom-box .two>div{flex:1 1 220px;min-width:0}#kom-box .two select{width:100%}',
    '#kom-send,#kom-new{font:inherit;font-weight:700;background:#c0392b;color:#fff;border:0;border-radius:10px;padding:.6rem 1rem;cursor:pointer;min-height:44px}',
    '#kom-send:disabled{opacity:.5}',
    '#kom-back{font:inherit;font-weight:700;background:none;border:0;color:#c0392b;cursor:pointer;padding:.2rem 0 .4rem}',
    '#kom-close{font:inherit;border:0;background:none;font-size:1.3rem;cursor:pointer}',
    '#kom-msg{font-size:.85em;color:#a02010;min-height:1.2em;margin:.2rem 0}',
    '#kom-msg.ok{color:#25602f}',
    '.kl-top{display:flex;gap:.5rem;align-items:center;justify-content:space-between;flex-wrap:wrap;margin-bottom:.5rem}',
    '.kl-chips{display:flex;gap:.3rem;flex-wrap:wrap}',
    '.kl-chips button{font:inherit;font-size:.8em;font-weight:700;border:1.5px solid #c9b79c;background:#fff;color:#5a3a2e;border-radius:16px;padding:.25rem .6rem;cursor:pointer}',
    '.kl-chips button.on{background:#c0392b;border-color:#c0392b;color:#fff}',
    '.kl-head,.kl-main{display:grid;grid-template-columns:5.2em minmax(0,1fr) 8.2em;gap:.5rem;align-items:baseline}',
    '.kl-head{font-size:.72em;font-weight:700;color:#7a6858;padding:.3rem .5rem;border-bottom:2px solid #c9b79c;position:sticky;top:-10px;background:#fffaf2}',
    '.kl-row{border-bottom:1px solid #e3d6c0}',
    '.kl-main{width:100%;font:inherit;text-align:left;background:none;border:0;padding:.55rem .5rem .1rem;cursor:pointer;color:#3a2600}',
    '.kl-d{font-size:.8em;color:#7a6858}.kl-ti{font-weight:700;word-break:break-word}.kl-fr{font-size:.78em;color:#5a3a2e;word-break:break-word}',
    '.kl-sub{font-size:.74em;color:#7a6858;padding:0 .5rem .45rem calc(.5rem + 5.2em + .5rem)}',
    '.kl-row.kl-urg .kl-ti{color:#b0201a}',
    '.kl-row.kl-done{opacity:.6}',
    '.kl-row.kl-new{animation:komRow 1s steps(2,start) infinite}',
    '@keyframes komRow{50%{background:#ffe08a}}',
    '.kl-row.kl-open{background:#fff3df}',
    '.kom-det{padding:.2rem .5rem .6rem}',
    '.kl-empty{opacity:.7;padding:.8rem .5rem}'
  ].join('\n');
  document.head.appendChild(css);

  var bar = document.createElement('div'); bar.id = 'kom-bar';
  var fab = document.createElement('button'); fab.id = 'kom-fab'; fab.type = 'button';
  fab.innerHTML = '📢 KOMUNIKAT<small>連絡事項</small>';
  var modal = document.createElement('div'); modal.id = 'kom-modal';
  function opts(arr){ return arr.map(function(f){ return '<option>'+esc(f)+'</option>'; }).join(''); }
  modal.innerHTML =
    '<div id="kom-box"><h3><span>📢 KOMUNIKAT / 連絡事項</span><button id="kom-close" type="button" aria-label="close">✕</button></h3>' +
    '<div id="kom-msg"></div>' +
    '<div id="kom-v-list">' +
      '<div class="kl-top"><button id="kom-new" type="button">✏️ Nowy / 新規作成</button><div class="kl-chips" id="kom-chips"></div></div>' +
      '<div class="kl-head"><span>Data / 日付</span><span>Temat / 見出し</span><span>Od / 発信者</span></div>' +
      '<div id="kom-hist-list"></div>' +
    '</div>' +
    '<div id="kom-v-new" style="display:none">' +
      '<button id="kom-back" type="button">← Lista / 一覧へ</button>' +
      '<div class="two"><div><label class="f" for="kom-from">Od / 発信者</label><select id="kom-from">' + opts(FROMS) + '</select></div>' +
      '<div><label class="f" for="kom-to">Do / 宛先</label><select id="kom-to">' + opts(TOS) + '</select></div></div>' +
      '<label class="f" for="kom-title">Temat / 見出し</label><input class="t" id="kom-title" maxlength="60" placeholder="np. Stolik 5 — alergia / 例：5番卓 アレルギー">' +
      '<label class="f" for="kom-text">Treść / 内容</label><textarea id="kom-text" maxlength="300" placeholder="Wiadomość… / 連絡事項…"></textarea>' +
      '<div class="row"><label><input type="checkbox" id="kom-urg"> 🚨 Pilne / 至急（赤く強調）</label>' +
      '<button id="kom-send" type="button">📨 Wyślij / 送信</button></div>' +
      '<div id="kom-hint" style="font-size:.78em;color:#7a6858"></div>' +
    '</div></div>';
  function mount(){
    document.body.appendChild(bar); document.body.appendChild(fab); document.body.appendChild(modal);
    var sel = document.getElementById('kom-from'), saved = '';
    try { saved = localStorage.getItem('wabi_kom_from') || ''; } catch(e){}
    sel.value = (!CFG.fixedFrom && FROMS.indexOf(saved) >= 0) ? saved : (CFG.from || FROMS[0]);
    if (CFG.fixedFrom) sel.disabled = true;
    setDefaultTo();
    if (STAND){ bar.style.display = 'none'; fab.style.display = 'none'; document.getElementById('kom-close').style.display = 'none'; api.open(); }
  }
  function setDefaultTo(){
    var f = key(document.getElementById('kom-from').value), want = TO_DEFAULT[f] || 'Sala';
    for (var i = 0; i < TOS.length; i++) if (key(TOS[i]) === want) document.getElementById('kom-to').value = TOS[i];
    toHint();
  }
  function toHint(){
    var h = document.getElementById('kom-hint'), t = document.getElementById('kom-to').value;
    h.textContent = t === TOS[3] ? '📧 Wszyscy: wyślemy też e-mail do pracowników z adresem w arkuszu. / 全員宛：従業員名簿にメールアドレスのある人へ、メールも送ります。' : '';
  }

  /* ── 描画 ── */
  function statusText(m){ var l = LBL[m.status]; return l ? l.ic+' '+l.pl+' / '+l.ja : '🆕 Nowe / 未確認'; }
  function repliesHtml(m){
    var h = '';
    if (m.history && m.history.length){
      h += '<div class="kom-hist">' + m.history.map(function(x){
        var b = LBL[x.status]; return '<div>↳ '+esc(x.at)+' '+(x.who?esc(x.who)+' — ':'')+(b?esc(b.ic+' '+b.pl+' / '+b.ja):'')+(x.comment?' 「'+esc(x.comment)+'」':'')+'</div>';
      }).join('') + '</div>';
    }
    h += '<div class="kom-cm"><input class="c" maxlength="120" placeholder="Komentarz (opcjonalnie) / コメント（任意）"><input class="w" maxlength="30" placeholder="Kto / 名前" value="'+esc(who())+'"></div>' +
      '<div class="kom-btns">' + BTN.map(function(b){
        return '<button type="button" class="'+b.cls+'" data-s="'+b.s+'">'+b.ic+' '+esc(b.pl)+'<small>'+esc(b.ja)+'</small></button>';
      }).join('') + '</div>';
    return h;
  }
  function cardHtml(m){   // 上部バナーの1枚
    var cls = 'kom-card' + (m.urgent ? ' urgent' : '') + (m.status === 'problem' ? ' prob' : '') + (needsAttention(m) ? ' new' : '');
    return '<div class="'+cls+'" data-id="'+esc(m.id)+'"><div class="kom-h"><b>📢 '+esc(m.from)+' → '+esc(m.to||TOS[0])+'</b><span>'+esc(dayOf(m.at))+' '+esc(hhmm(m.at))+'</span>'+
      (m.urgent ? '<b>🚨 PILNE / 至急</b>' : '') + '<span>'+esc(statusText(m))+'</span></div>' +
      '<div class="kom-ti">'+esc(titleOf(m))+'</div><div class="kom-t">'+esc(m.text)+'</div>' + repliesHtml(m) + '</div>';
  }
  function rowHtml(m){   // 一覧の1行（日付・見出し・発信者）。押すと本文と返信ボタンが開く
    var open = !!expanded[m.id], attn = inBanner(m) && needsAttention(m);
    var cls = 'kl-row' + (m.urgent ? ' kl-urg' : '') + (attn ? ' kl-new' : '') + (m.status === 'done' ? ' kl-done' : '') + (open ? ' kl-open' : '');
    var h = '<div class="'+cls+'" data-id="'+esc(m.id)+'">' +
      '<button type="button" class="kl-main" data-tog="1"><span class="kl-d">'+esc(dayOf(m.at)+' '+hhmm(m.at))+'</span>' +
      '<span class="kl-ti">'+(m.urgent?'🚨 ':'')+esc(titleOf(m))+'</span><span class="kl-fr">'+esc(m.from)+'</span></button>' +
      '<div class="kl-sub">→ '+esc(m.to||TOS[0])+' · '+esc(statusText(m))+'</div>';
    if (open) h += '<div class="kom-det" data-id="'+esc(m.id)+'"><div class="kom-t">'+esc(m.text)+'</div>' + repliesHtml(m) + '</div>';
    return h + '</div>';
  }
  function visible(){
    return items.filter(function(m){
      if (filter === 'me') return forMe(m);
      if (filter === 'sent') return mine(m) || fromMe(m);
      return true;
    });
  }
  /* 再描画で、書きかけのコメントが消えないようにする */
  function snap(){
    var s = {};
    document.querySelectorAll('.kom-card[data-id],.kom-det[data-id]').forEach(function(el){
      var c = el.querySelector('input.c'), w = el.querySelector('input.w');
      s[(el.classList.contains('kom-det') ? 'd' : 'b') + el.dataset.id] = { c: c ? c.value : '', w: w ? w.value : '', f: (c && document.activeElement === c) ? 'c' : ((w && document.activeElement === w) ? 'w' : '') };
    });
    return s;
  }
  function restore(s){
    document.querySelectorAll('.kom-card[data-id],.kom-det[data-id]').forEach(function(el){
      var x = s[(el.classList.contains('kom-det') ? 'd' : 'b') + el.dataset.id]; if (!x) return;
      var c = el.querySelector('input.c'), w = el.querySelector('input.w');
      if (c && x.c) c.value = x.c;
      if (w && x.w) w.value = x.w;
      if (x.f){ var t = x.f === 'c' ? c : w; if (t){ try { t.focus(); var n = t.value.length; t.setSelectionRange(n, n); } catch(e){} } }
    });
  }
  function render(){
    var s = snap();
    var op = items.filter(inBanner);
    var attn = op.some(needsAttention);
    var shown = op.slice(0, 3);
    bar.className = (op.length && !STAND) ? 'on' : '';
    bar.innerHTML = shown.map(cardHtml).join('') +
      (op.length > 3 ? '<div class="kom-card" style="text-align:center"><b>+'+(op.length-3)+' …</b> <button type="button" data-open="1" style="font:inherit;padding:.3rem .7rem">Pokaż wszystkie / すべて見る</button></div>' : '');
    var n = op.length;
    fab.innerHTML = '📢 KOMUNIKAT' + (n ? '<span class="n">'+n+'</span>' : '') + '<small>連絡事項</small>';
    fab.className = attn ? 'new' : '';
    if (openModal){
      var counts = { all: items.length, me: items.filter(forMe).length, sent: items.filter(function(m){ return mine(m) || fromMe(m); }).length };
      document.getElementById('kom-chips').innerHTML = [['all','Wszystkie','すべて'],['me','Dla mnie','自分宛'],['sent','Wysłane','送信']].map(function(c){
        return '<button type="button" data-f="'+c[0]+'" class="'+(filter===c[0]?'on':'')+'">'+c[1]+' / '+c[2]+' ('+counts[c[0]]+')</button>';
      }).join('');
      var v = visible();
      document.getElementById('kom-hist-list').innerHTML = v.length ? v.map(rowHtml).join('') : '<div class="kl-empty">— brak / なし —</div>';
      document.getElementById('kom-v-list').style.display = view === 'list' ? '' : 'none';
      document.getElementById('kom-v-new').style.display = view === 'new' ? '' : 'none';
    }
    restore(s);
    // タブのタイトルも点滅（別タブを見ていても気づけるように）
    if (attn && !titleT){
      var on = false; titleT = setInterval(function(){ on = !on; document.title = on ? '📢 KOMUNIKAT!' : ORIG_TITLE; }, 1000);
    } else if (!attn && titleT){ clearInterval(titleT); titleT = null; document.title = ORIG_TITLE; }
  }

  /* ── 音（ブラウザの制限で、画面を一度タップしたあとだけ鳴る） ── */
  function unlockAudio(){
    if (audio) return;
    try { var AC = window.AudioContext || window.webkitAudioContext; audio = new AC(); if (audio.state === 'suspended') audio.resume(); } catch(e){}
  }
  ['click','touchstart','keydown'].forEach(function(ev){ document.addEventListener(ev, unlockAudio, {once:true, passive:true}); });
  function beep(urgent){
    if (!audio) return;
    try {
      var n = urgent ? 4 : 2;
      for (var i = 0; i < n; i++){
        var o = audio.createOscillator(), g = audio.createGain();
        o.type = 'square'; o.frequency.value = urgent ? 1000 : 760; g.gain.value = 0.12;
        o.connect(g); g.connect(audio.destination);
        var t0 = audio.currentTime + i * 0.28; o.start(t0); o.stop(t0 + 0.16);
      }
    } catch(e){}
    try { if (navigator.vibrate) navigator.vibrate(urgent ? [300,120,300,120,300] : [250,100,250]); } catch(e){}
  }

  /* ── 通信 ── */
  function poll(){
    if (stopped) return;
    var p = pw(); if (!p) return;
    post({action:'komunikatList', password:p}).then(function(d){
      if (!d) return;
      if (d.status === 'unauthorized'){ if (/locked|zablok/i.test(d.message||'')) return; stopped = true; return; }
      if (d.status !== 'ok') return;
      var next = d.items || [], news = [], prevMap = {};
      items.forEach(function(m){ prevMap[m.id] = m; });
      serverNow = d.now || serverNow;
      var old = items; items = next;     // inBanner などが新しい一覧を見るように、判定の前に差し替える
      next.forEach(function(m){
        var isNew = !seen[m.id]; seen[m.id] = 1;
        var prev = prevMap[m.id];
        if (firstLoad) return;
        if (isNew && m.status === '' && recvSide(m)) news.push(m);
        else if (prev && prev.status !== m.status && m.status === 'urgent' && inBanner(m)) news.push(m);   // 返信が「緊急連絡乞う」になったとき
      });
      if (news.length) beep(news.some(function(m){ return m.urgent || m.status === 'urgent'; }));
      firstLoad = false;
      if (STAND && !hashDone){          // メールのリンク（#id=…）で開いたら、その連絡を開いておく
        hashDone = true;
        var h = /[#&]id=([A-Za-z0-9]+)/.exec(location.hash || ''); if (h) expanded[h[1]] = true;
      }
      var ns = JSON.stringify(next) + '|' + Math.floor(tsOf(serverNow) / 3600000);
      if (ns !== sig || old.length !== next.length){ sig = ns; render(); }
    }).catch(function(){});
  }
  function schedule(){
    if (timer) clearInterval(timer);
    timer = setInterval(poll, document.hidden ? 45000 : 15000);
  }
  document.addEventListener('visibilitychange', function(){ schedule(); if (!document.hidden) poll(); });
  setTimeout(function(){ poll(); schedule(); }, STAND ? 100 : 1500);

  function reply(id, status, root){
    var c = root.querySelector('input.c'), w = root.querySelector('input.w');
    var comment = c ? c.value : '', name = w ? w.value : '';
    try { if (name) localStorage.setItem('wabi_kom_who', name); } catch(e){}
    var btns = root.querySelectorAll('button'); btns.forEach(function(b){ b.disabled = true; });
    post({action:'komunikatReply', password:pw(), id:id, status:status, comment:comment, who:name}).then(function(d){
      if (!d || d.status !== 'ok') throw new Error((d && d.message) || '');
      sig = ''; poll();
    }).catch(function(e){
      btns.forEach(function(b){ b.disabled = false; });
      alert('⚠️ Nie wysłano — spróbuj ponownie / 送信できませんでした。もう一度押してください' + (e && e.message ? '\n' + e.message : ''));
    });
  }
  function setMsg(t, ok){ var m = document.getElementById('kom-msg'); m.textContent = t || ''; m.className = ok ? 'ok' : ''; }
  function onClick(ev){
    var b = ev.target.closest('button'); if (!b) return;
    if (b.dataset.open){ api.open(); return; }
    if (b.dataset.tog){ var r = b.closest('.kl-row'); if (r){ expanded[r.dataset.id] = !expanded[r.dataset.id]; render(); } return; }
    if (b.dataset.f){ filter = b.dataset.f; render(); return; }
    if (b.dataset.s){ var card = b.closest('.kom-card,.kom-det'); if (card) reply(card.dataset.id, b.dataset.s, card); }
  }
  bar.addEventListener('click', onClick);
  modal.addEventListener('click', function(ev){
    if (ev.target === modal && !STAND) { api.close(); return; }
    if (ev.target.id === 'kom-close') { api.close(); return; }
    if (ev.target.id === 'kom-send') { send(); return; }
    if (ev.target.id === 'kom-new') { api.compose(); return; }
    if (ev.target.id === 'kom-back') { view = 'list'; setMsg(''); render(); return; }
    onClick(ev);
  });
  modal.addEventListener('change', function(ev){
    if (ev.target.id === 'kom-from'){
      try { if (!CFG.fixedFrom) localStorage.setItem('wabi_kom_from', ev.target.value); } catch(e){}
      setDefaultTo();
    }
    if (ev.target.id === 'kom-to') toHint();
  });
  fab.addEventListener('click', function(){ api.open(); });

  function send(){
    var t = document.getElementById('kom-text'), ti = document.getElementById('kom-title'), btn = document.getElementById('kom-send');
    var text = t.value.trim(); if (!text){ setMsg('Wpisz treść / 内容を入力してください'); return; }
    btn.disabled = true; setMsg('…');
    post({action:'komunikatSend', password:pw(), title:ti.value.trim(), text:text, from:document.getElementById('kom-from').value,
          to:document.getElementById('kom-to').value, urgent:document.getElementById('kom-urg').checked})
      .then(function(d){
        if (!d || d.status !== 'ok') throw new Error((d && d.message) || '');
        rememberSent(d.id);
        t.value = ''; ti.value = ''; document.getElementById('kom-urg').checked = false;
        var note = '✅ Wysłano / 送信しました';
        if (document.getElementById('kom-to').value === TOS[3]){
          if (!d.mailWanted) note += '  ⚠️ Brak adresów e-mail w arkuszu „👥 Personel” (kolumna D) / 従業員名簿のD列にメールアドレスがありません（メールは送っていません）';
          else note += '  📧 E-mail: ' + d.mailSent + '/' + d.mailWanted + (d.mailFailed ? '  ⚠️ ' + d.mailFailed + ' ✗' : '');
        }
        setMsg(note, true); view = 'list'; filter = 'all'; sig = ''; render(); poll();
      }).catch(function(e){ setMsg('⚠️ Nie wysłano / 送信できませんでした ' + (e && e.message ? e.message : '')); })
      .then(function(){ btn.disabled = false; });
  }

  var api = window.Komunikat = {
    open: function(){ openModal = true; view = 'list'; modal.className = 'on'; setMsg(''); render(); poll(); },
    compose: function(){ openModal = true; view = 'new'; modal.className = 'on'; setMsg(''); render(); },
    close: function(){ if (STAND) return; openModal = false; modal.className = ''; }
  };
  // api の定義のあとで画面を組み立てる（専用ページは組み立て直後に開く）
  if (document.body) mount(); else document.addEventListener('DOMContentLoaded', mount);
})();
