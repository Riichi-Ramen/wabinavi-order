/* 📢 KOMUNIKAT（連絡事項）  2026-12-29
   店主・キッチン → ホール係員への連絡。係員は「了解／対応中／対応済み／問題あり／緊急連絡乞う」で返信。
   reservations.html と kitchen.html が読み込む。API は 50_Komunikat.gs（POST のみ）。
   画面が自分でDOMを作る：①上部バナー（未対応を点滅表示）②「📢 KOMUNIKAT」ボタン③送信・履歴の窓。 */
(function(){
  'use strict';
  var CFG = window.KOMUNIKAT_CFG || {};
  var GAS = CFG.gas || 'https://script.google.com/macros/s/AKfycbztP0245VXY7DRrjOQC9m4tu-DWKcGzPwT0QzBNgxfLxgczmYmQYlP8ErEz4umoJ3FN/exec';
  var FROMS = ['Właściciel / 店主','Kuchnia / キッチン','Inne / その他'];
  var DEFAULT_FROM = CFG.from || FROMS[0];
  var BTN = [
    {s:'ack',     ic:'👍', pl:'Przyjęte',          ja:'了解',         cls:'k-ack'},
    {s:'working', ic:'🔧', pl:'W trakcie',         ja:'対応中',       cls:'k-work'},
    {s:'done',    ic:'✅', pl:'Załatwione',        ja:'対応済み',     cls:'k-done'},
    {s:'problem', ic:'⚠️', pl:'Problem',           ja:'問題あり',     cls:'k-prob'},
    {s:'urgent',  ic:'🚨', pl:'Pilny kontakt!',    ja:'緊急連絡乞う', cls:'k-urg'}
  ];
  var LBL = {}; BTN.forEach(function(b){ LBL[b.s] = b; });
  var items = [], seen = {}, firstLoad = true, stopped = false, timer = null, openModal = false, titleT = null, audio = null;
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
    '.kom-h{display:flex;gap:.5rem;align-items:baseline;flex-wrap:wrap;font-size:.78em;opacity:.9}',
    '.kom-h b{font-size:1.05em}',
    '.kom-t{font-size:1.12em;font-weight:700;margin:.25rem 0;white-space:pre-wrap;word-break:break-word}',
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
    '#kom-box{background:#fffaf2;border-radius:14px;width:100%;max-width:560px;padding:.9rem;font:14px/1.45 system-ui,sans-serif;color:#3a2600}',
    '#kom-box h3{margin:0 0 .5rem;font-size:1.05rem;display:flex;justify-content:space-between;align-items:center}',
    '#kom-box textarea{width:100%;box-sizing:border-box;font:inherit;padding:.5rem;border:1.5px solid #bbb;border-radius:8px;min-height:4.5em}',
    '#kom-box select{font:inherit;padding:.35rem;border-radius:8px;border:1.5px solid #bbb}',
    '#kom-box .row{display:flex;gap:.6rem;align-items:center;flex-wrap:wrap;margin:.4rem 0}',
    '#kom-send{font:inherit;font-weight:700;background:#c0392b;color:#fff;border:0;border-radius:10px;padding:.6rem 1rem;cursor:pointer;min-height:44px}',
    '#kom-send:disabled{opacity:.5}',
    '#kom-close{font:inherit;border:0;background:none;font-size:1.3rem;cursor:pointer}',
    '#kom-hist-list .kom-card{box-shadow:none;margin:.45rem 0;animation:none!important}',
    '#kom-msg{font-size:.85em;color:#a02010;min-height:1.2em}'
  ].join('\n');
  document.head.appendChild(css);

  var bar = document.createElement('div'); bar.id = 'kom-bar';
  var fab = document.createElement('button'); fab.id = 'kom-fab'; fab.type = 'button';
  fab.innerHTML = '📢 KOMUNIKAT<small>連絡事項</small>';
  var modal = document.createElement('div'); modal.id = 'kom-modal';
  modal.innerHTML =
    '<div id="kom-box"><h3><span>📢 KOMUNIKAT / 連絡事項</span><button id="kom-close" type="button" aria-label="close">✕</button></h3>' +
    '<div class="row"><label>Od / 送信元 <select id="kom-from">' + FROMS.map(function(f){ return '<option>'+esc(f)+'</option>'; }).join('') + '</select></label></div>' +
    '<textarea id="kom-text" maxlength="300" placeholder="Wiadomość dla obsługi sali… / ホール係員への連絡事項…"></textarea>' +
    '<div class="row"><label><input type="checkbox" id="kom-urg"> 🚨 Pilne / 至急（赤く強調）</label>' +
    '<button id="kom-send" type="button">📨 Wyślij / 送信</button></div><div id="kom-msg"></div>' +
    '<h3 style="margin-top:.8rem">Ostatnie 72 h / 直近72時間</h3><div id="kom-hist-list"></div></div>';
  function mount(){
    document.body.appendChild(bar); document.body.appendChild(fab); document.body.appendChild(modal);
    var sel = document.getElementById('kom-from'); sel.value = DEFAULT_FROM;
    if (CFG.fixedFrom) { sel.disabled = true; }
  }
  if (document.body) mount(); else document.addEventListener('DOMContentLoaded', mount);

  /* ── 描画 ── */
  function needsAttention(m){ return m.status === '' || m.status === 'urgent'; }
  function cardHtml(m, withBtns){
    var l = LBL[m.status];
    var cls = 'kom-card' + (m.urgent ? ' urgent' : '') + (m.status === 'problem' ? ' prob' : '') + (withBtns && needsAttention(m) ? ' new' : '');
    var h = '<div class="'+cls+'" data-id="'+esc(m.id)+'"><div class="kom-h"><b>📢 '+esc(m.from)+'</b><span>'+esc(dayOf(m.at))+' '+esc(hhmm(m.at))+'</span>'+
      (m.urgent ? '<b>🚨 PILNE / 至急</b>' : '') +
      '<span>'+(l ? esc(l.ic+' '+l.pl+' / '+l.ja) : '🆕 Nowe / 未確認')+'</span></div>' +
      '<div class="kom-t">'+esc(m.text)+'</div>';
    if (m.history && m.history.length){
      h += '<div class="kom-hist">' + m.history.map(function(x){
        var b = LBL[x.status]; return '<div>↳ '+esc(x.at)+' '+(x.who?esc(x.who)+' — ':'')+(b?esc(b.ic+' '+b.pl+' / '+b.ja):'')+(x.comment?' 「'+esc(x.comment)+'」':'')+'</div>';
      }).join('') + '</div>';
    }
    if (withBtns){
      h += '<div class="kom-cm"><input class="c" maxlength="120" placeholder="Komentarz (opcjonalnie) / コメント（任意）"><input class="w" maxlength="30" placeholder="Kto / 名前" value="'+esc(who())+'"></div>' +
        '<div class="kom-btns">' + BTN.map(function(b){
          return '<button type="button" class="'+b.cls+'" data-s="'+b.s+'">'+b.ic+' '+esc(b.pl)+'<small>'+esc(b.ja)+'</small></button>';
        }).join('') + '</div>';
    }
    return h + '</div>';
  }
  function who(){ try { return localStorage.getItem('wabi_kom_who') || ''; } catch(e){ return ''; } }
  function open_(){ return items.filter(function(m){ return m.status !== 'done'; }); }
  function render(){
    var op = open_();
    var attn = op.some(needsAttention);
    var shown = op.slice(0, 3);
    bar.className = op.length ? 'on' : '';
    bar.innerHTML = shown.map(function(m){ return cardHtml(m, true); }).join('') +
      (op.length > 3 ? '<div class="kom-card" style="text-align:center"><b>+'+(op.length-3)+' …</b> <button type="button" data-open="1" style="font:inherit;padding:.3rem .7rem">Pokaż wszystkie / すべて見る</button></div>' : '');
    var n = op.length;
    fab.innerHTML = '📢 KOMUNIKAT' + (n ? '<span class="n">'+n+'</span>' : '') + '<small>連絡事項</small>';
    fab.className = attn ? 'new' : '';
    var hl = document.getElementById('kom-hist-list');
    if (hl && openModal) hl.innerHTML = items.length ? items.map(function(m){ return cardHtml(m, m.status !== 'done'); }).join('') : '<div style="opacity:.7">— brak / なし —</div>';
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
      var news = [];
      (d.items || []).forEach(function(m){ if (!seen[m.id]){ seen[m.id] = 1; if (!firstLoad && m.status === '') news.push(m); } });
      // 返信で状態が「緊急連絡乞う」に変わったときも音で知らせる
      (d.items || []).forEach(function(m){
        var prev = null; for (var i = 0; i < items.length; i++) if (items[i].id === m.id) prev = items[i];
        if (!firstLoad && prev && prev.status !== m.status && m.status === 'urgent') news.push(m);
      });
      items = d.items || [];
      if (news.length) beep(news.some(function(m){ return m.urgent || m.status === 'urgent'; }));
      firstLoad = false;
      render();
    }).catch(function(){});
  }
  function schedule(){
    if (timer) clearInterval(timer);
    timer = setInterval(poll, document.hidden ? 45000 : 15000);
  }
  document.addEventListener('visibilitychange', function(){ schedule(); if (!document.hidden) poll(); });
  setTimeout(function(){ poll(); schedule(); }, 1500);

  function reply(id, status, root){
    var c = root.querySelector('input.c'), w = root.querySelector('input.w');
    var comment = c ? c.value : '', name = w ? w.value : '';
    try { if (name) localStorage.setItem('wabi_kom_who', name); } catch(e){}
    var btns = root.querySelectorAll('button'); btns.forEach(function(b){ b.disabled = true; });
    post({action:'komunikatReply', password:pw(), id:id, status:status, comment:comment, who:name}).then(function(d){
      if (!d || d.status !== 'ok') throw new Error((d && d.message) || '');
      poll();
    }).catch(function(e){
      btns.forEach(function(b){ b.disabled = false; });
      alert('⚠️ Nie wysłano — spróbuj ponownie / 送信できませんでした。もう一度押してください' + (e && e.message ? '\n' + e.message : ''));
    });
  }
  function onClick(ev){
    var b = ev.target.closest('button'); if (!b) return;
    if (b.dataset.open){ api.open(); return; }
    if (b.dataset.s){ var card = b.closest('.kom-card'); if (card) reply(card.dataset.id, b.dataset.s, card); }
  }
  bar.addEventListener('click', onClick);
  modal.addEventListener('click', function(ev){
    if (ev.target === modal) { api.close(); return; }
    if (ev.target.id === 'kom-close') { api.close(); return; }
    if (ev.target.id === 'kom-send') { send(); return; }
    onClick(ev);
  });
  fab.addEventListener('click', function(){ api.open(); });

  function send(){
    var t = document.getElementById('kom-text'), msg = document.getElementById('kom-msg'), btn = document.getElementById('kom-send');
    var text = t.value.trim(); if (!text){ msg.textContent = 'Wpisz treść / 内容を入力してください'; return; }
    btn.disabled = true; msg.textContent = '…';
    post({action:'komunikatSend', password:pw(), text:text, from:document.getElementById('kom-from').value, urgent:document.getElementById('kom-urg').checked})
      .then(function(d){
        if (!d || d.status !== 'ok') throw new Error((d && d.message) || '');
        t.value = ''; document.getElementById('kom-urg').checked = false;
        msg.textContent = '✅ Wysłano / 送信しました'; poll();
      }).catch(function(e){ msg.textContent = '⚠️ Nie wysłano / 送信できませんでした ' + (e && e.message ? e.message : ''); })
      .then(function(){ btn.disabled = false; });
  }

  var api = window.Komunikat = {
    open: function(){ openModal = true; modal.className = 'on'; render(); poll(); },
    close: function(){ openModal = false; modal.className = ''; }
  };
})();
