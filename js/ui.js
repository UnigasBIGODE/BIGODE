/* ============================================================
   INTERFACE do B.I.G.O.D.E (design do Portal NC, em JS puro)
   - tema claro/escuro com revelação circular
   - modo leve (automático / leve / completo)
   - menu lateral recolhível, tooltips, badges
   - busca e comandos (Ctrl+K), sino de alertas, indicador de envio
   - tela de abertura com a logo de vidro líquido (1x por sessão)
   - animações de entrada, contador dos indicadores, ripple, PWA
   Nada aqui mexe nos dados: só lê pelo window.bigodeApp.
   ============================================================ */
(function(){
  'use strict';
  const $ = (s, r)=> (r||document).querySelector(s);
  const $$ = (s, r)=> Array.from((r||document).querySelectorAll(s));
  const root = document.documentElement;
  const lsGet = (k)=>{ try{ return localStorage.getItem(k); }catch(e){ return null; } };
  const lsSet = (k,v)=>{ try{ localStorage.setItem(k,v); }catch(e){} };
  const reduzido = ()=> window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  const ICON = {
    busca:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/></svg>',
    ir:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
    lua:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>',
    sol:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>',
    raio:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M13 2 4 14h7l-1 8 9-12h-7z"/></svg>',
    sair:'<svg class="ni" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4M16 17l5-5-5-5M21 12H9"/></svg>'
  };

  /* ---------------- tema ---------------- */
  const escuro = ()=> root.classList.contains('dark');
  function pintarTema(d){
    root.classList.toggle('dark', d);
    const m = $('meta[name="theme-color"]'); if(m) m.setAttribute('content', d ? '#0B0B0D' : '#E30613');
    $$('#btn-tema, .login-tema').forEach(b=>{ b.innerHTML = d ? ICON.sol : ICON.lua; b.setAttribute('title', d ? 'Mudar para o tema claro' : 'Mudar para o tema escuro'); });
    $$('#seg-tema button').forEach(b=> b.classList.toggle('on', b.dataset.v === (d ? 'dark' : 'light')));
  }
  function trocarTema(d, ev){
    if(d === escuro()) return;
    lsSet('bigode:tema', d ? 'dark' : 'light');
    const x = ev && ev.clientX != null ? ev.clientX : innerWidth/2, y = ev && ev.clientY != null ? ev.clientY : 0;
    if(document.startViewTransition && !reduzido() && !root.classList.contains('leve')){
      const raio = Math.hypot(Math.max(x, innerWidth - x), Math.max(y, innerHeight - y));
      const vt = document.startViewTransition(()=> pintarTema(d));
      vt.ready.then(()=>{
        root.animate({ clipPath:[`circle(0px at ${x}px ${y}px)`, `circle(${raio}px at ${x}px ${y}px)`] },
          { duration:650, easing:'cubic-bezier(.2,.8,.2,1)', pseudoElement:'::view-transition-new(root)' });
      }).catch(()=>{});
    } else pintarTema(d);
  }
  function botaoTema(raiz){
    const b = document.createElement('button'); b.type = 'button'; b.className = 'vg-botao login-tema'; b.setAttribute('aria-label','Alternar tema');
    b.addEventListener('click', e=> trocarTema(!escuro(), e));
    (raiz||document.body).appendChild(b); pintarTema(escuro());
  }

  /* ---------------- modo leve ---------------- */
  function maquinaFraca(){ return (navigator.hardwareConcurrency && navigator.hardwareConcurrency <= 4) || (navigator.deviceMemory && navigator.deviceMemory <= 4); }
  function aplicarModo(m){
    lsSet('bigode:modo', m);
    root.classList.toggle('leve', m === 'leve' || (m === 'auto' && maquinaFraca()));
    $$('#seg-modo button').forEach(b=> b.classList.toggle('on', b.dataset.v === m));
  }
  const modoAtual = ()=>{ const m = lsGet('bigode:modo'); return (m === 'leve' || m === 'completo') ? m : 'auto'; };

  /* ---------------- menu recolhível ---------------- */
  function menuRecolhido(r){ document.body.classList.toggle('menu-recolhido', r); lsSet('bigode:menu', r ? '1' : '0');
    const b = $('#side-toggle'); if(b) b.setAttribute('aria-label', r ? 'Expandir menu' : 'Recolher menu'); }

  /* ---------------- indicador de envio ---------------- */
  window.addEventListener('bigode:estado', e=>{
    const el = $('#estado'); if(!el) return; const d = e.detail || {};
    $('#estado-txt').textContent = d.texto || ''; el.classList.toggle('on', !!d.texto); el.classList.toggle('erro', !!d.erro);
  });

  /* ---------------- alertas (sino + selos do menu) ---------------- */
  function setBadge(id, n){ const b = document.getElementById(id); if(!b) return; b.textContent = n > 99 ? '99+' : n; b.classList.toggle('hidden', !n); }
  function lerAlertas(){ try{ return (window.bigodeApp && window.bigodeApp.alertas()) || []; }catch(e){ return []; } }
  function atualizarAlertas(){
    const a = lerAlertas();
    const dot = $('#sino-ponto'); if(dot) dot.classList.toggle('hidden', !a.length);
    setBadge('badge-manut', a.filter(x=>x.tipo==='manutencao').length);
    setBadge('badge-fichas', a.filter(x=>x.tipo==='ficha').length);
    return a;
  }
  function abrirSino(abrir){
    const pop = $('#pop-sino'), b = $('#btn-sino'); if(!pop) return;
    if(abrir){
      const a = atualizarAlertas();
      pop.innerHTML = '<h4>Alertas</h4>';
      if(!a.length){ const v = document.createElement('div'); v.className = 'vazio'; v.textContent = 'Nenhum alerta no momento. Tudo em dia.'; pop.appendChild(v); }
      a.slice(0,30).forEach(x=>{
        const it = document.createElement('button'); it.type = 'button'; it.className = 'al';
        it.innerHTML = '<i class="d '+(x.grave?'bad':'')+'"></i><div><b></b><span></span></div>';
        $('b',it).textContent = x.titulo; $('span',it).textContent = x.texto;
        it.addEventListener('click', ()=>{ abrirSino(false); if(x.fichaId) window.bigodeApp.abrirFicha(x.fichaId); else window.bigodeApp.ir(x.sec); });
        pop.appendChild(it);
      });
    }
    pop.classList.toggle('on', abrir); b.setAttribute('aria-expanded', abrir ? 'true' : 'false');
  }

  /* ---------------- busca e comandos (Ctrl+K) ---------------- */
  let paleta = null, opcoes = [], selIdx = 0;
  function comandos(){
    const app = window.bigodeApp || {};
    const c = [
      {grupo:'Ir para', titulo:'Fichas', ic:ICON.ir, run:()=>app.ir('fichas')},
      {grupo:'Ir para', titulo:'Inventário', ic:ICON.ir, run:()=>app.ir('inventario')},
      {grupo:'Ir para', titulo:'Manutenções', ic:ICON.ir, run:()=>app.ir('manutencoes')},
      {grupo:'Ir para', titulo:'Colaboradores', ic:ICON.ir, run:()=>app.ir('colaboradores')}
    ];
    if(app.podeAdmin && app.podeAdmin()) c.push({grupo:'Ir para', titulo:'Usuários e senhas', ic:ICON.ir, run:()=>app.ir('usuarios')});
    c.push({grupo:'Ir para', titulo:'Minha conta', ic:ICON.ir, run:()=>app.ir('conta')});
    c.push({grupo:'Ações', titulo: escuro() ? 'Usar tema claro' : 'Usar tema escuro', ic: escuro()?ICON.sol:ICON.lua, run:()=>trocarTema(!escuro())});
    c.push({grupo:'Ações', titulo: root.classList.contains('leve') ? 'Desativar modo leve' : 'Ativar modo leve', ic:ICON.raio, run:()=>aplicarModo(root.classList.contains('leve') ? 'completo' : 'leve')});
    c.push({grupo:'Ações', titulo:'Sair do sistema', ic:ICON.sair, run:()=>window.bigodeSair && window.bigodeSair()});
    if(app.entrega && app.entrega()) return c.filter(x=> x.grupo !== 'Ir para' || x.titulo === 'Fichas' || x.titulo === 'Minha conta');
    return c;
  }
  function montarPaleta(){
    paleta = document.createElement('div'); paleta.className = 'paleta-fundo';
    paleta.innerHTML = '<div class="paleta" role="dialog" aria-label="Buscar e comandos"><div class="campo">'+ICON.busca+'<input type="text" placeholder="Buscar ferramenta, patrimônio, colaborador ou comando…" autocomplete="off" spellcheck="false"></div><div class="lista"></div><div class="rodape"><span>↑ ↓ navegar</span><span>Enter abrir</span><span>Esc fechar</span></div></div>';
    document.body.appendChild(paleta);
    const inp = $('input', paleta);
    paleta.addEventListener('mousedown', e=>{ if(e.target === paleta) abrirPaleta(false); });
    inp.addEventListener('input', ()=> desenharPaleta(inp.value));
    inp.addEventListener('keydown', e=>{
      if(e.key === 'ArrowDown'){ e.preventDefault(); selecionar(selIdx + 1); }
      else if(e.key === 'ArrowUp'){ e.preventDefault(); selecionar(selIdx - 1); }
      else if(e.key === 'Enter'){ e.preventDefault(); executar(selIdx); }
    });
  }
  function desenharPaleta(q){
    const lista = $('.lista', paleta); lista.innerHTML = ''; opcoes = [];
    q = (q||'').trim();
    const norm = s=> String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'');
    let itens = comandos().filter(c=> !q || norm(c.titulo).includes(norm(q)) || norm(c.grupo).includes(norm(q)));
    let achados = [];
    try{ achados = q.length >= 2 ? window.bigodeApp.buscar(q) : []; }catch(e){}
    const todos = itens.map(c=>({grupo:c.grupo, titulo:c.titulo, info:'', ic:c.ic, run:c.run})).concat(achados.map(r=>({grupo:r.grupo, titulo:r.titulo, info:r.info, ic:ICON.ir, run:r.ir})));
    if(!todos.length){ const v = document.createElement('div'); v.className = 'vazio'; v.textContent = 'Nada encontrado para “'+q+'”.'; lista.appendChild(v); return; }
    let ultimo = '';
    todos.forEach(o=>{
      if(o.grupo !== ultimo){ const g = document.createElement('div'); g.className = 'grupo'; g.textContent = o.grupo; lista.appendChild(g); ultimo = o.grupo; }
      const b = document.createElement('button'); b.type = 'button'; b.className = 'op';
      b.innerHTML = o.ic + '<span class="t"></span>' + (o.info ? '<small></small>' : '');
      $('.t', b).textContent = o.titulo; if(o.info) $('small', b).textContent = o.info;
      const idx = opcoes.length; b.addEventListener('click', ()=> executar(idx)); b.addEventListener('mousemove', ()=> selecionar(idx, true));
      lista.appendChild(b); opcoes.push({el:b, run:o.run});
    });
    selecionar(0, true);
  }
  function selecionar(i, semRolar){
    if(!opcoes.length) return; selIdx = (i + opcoes.length) % opcoes.length;
    opcoes.forEach((o,k)=> o.el.classList.toggle('sel', k === selIdx));
    if(!semRolar && opcoes[selIdx].el.scrollIntoView) opcoes[selIdx].el.scrollIntoView({block:'nearest'});
  }
  function executar(i){ const o = opcoes[i]; if(!o) return; abrirPaleta(false); setTimeout(()=>{ try{ o.run(); }catch(e){ console.error(e); } }, 30); }
  function abrirPaleta(ab){
    if(!paleta) montarPaleta();
    paleta.classList.toggle('on', ab);
    if(ab){ const inp = $('input', paleta); inp.value = ''; desenharPaleta(''); setTimeout(()=> inp.focus(), 20); }
  }

  /* ---------------- animações de página ---------------- */
  function contar(el){
    const alvo = parseInt(el.textContent, 10); if(!isFinite(alvo) || alvo <= 0 || String(alvo) !== el.textContent.trim()) return;
    const t0 = performance.now(), dur = 700;
    (function passo(t){ const k = Math.min(1, (t - t0)/dur), e = 1 - Math.pow(1 - k, 3); el.textContent = Math.round(alvo * e); if(k < 1) requestAnimationFrame(passo); else el.textContent = alvo; })(t0);
  }
  let animTimer = null;
  function entrarPagina(){
    if(root.classList.contains('leve') || reduzido()) return;
    const sec = $$('.wrap > section').find(s=> !s.classList.contains('hidden'));
    $$('.entrando').forEach(e=> e.classList.remove('entrando'));
    if(!sec) return;
    void sec.offsetWidth; sec.classList.add('entrando');
    clearTimeout(animTimer); animTimer = setTimeout(()=> sec.classList.remove('entrando'), 1100);
    setTimeout(()=> $$('.stat-num', sec).forEach(contar), 120);
  }
  window.addEventListener('bigode:pagina', ()=>{
    abrirSino(false); const t = $('#page-title'); document.body.classList.remove('menu-aberto');
    requestAnimationFrame(()=>{ entrarPagina(); atualizarAlertas(); });
  });

  /* ---------------- ripple nos botões ---------------- */
  document.addEventListener('pointerdown', e=>{
    if(root.classList.contains('leve') || reduzido()) return;
    const b = e.target.closest && e.target.closest('.btn'); if(!b || b.disabled) return;
    const r = b.getBoundingClientRect(), d = Math.max(r.width, r.height);
    const s = document.createElement('span'); s.className = 'rip'; s.style.cssText = `width:${d}px;height:${d}px;left:${e.clientX - r.left - d/2}px;top:${e.clientY - r.top - d/2}px`;
    b.appendChild(s); setTimeout(()=> s.remove(), 650);
  });

  /* ---------------- abertura com a logo de vidro ---------------- */
  const FUNDO = { light:'#F5F6F8', dark:'#0B0B0D' };
  function abertura(opts){
    opts = opts || {};
    const ov = document.createElement('div'); ov.className = 'abertura'; ov.setAttribute('role','status'); ov.setAttribute('aria-label','Carregando B.I.G.O.D.E');
    ov.style.background = FUNDO[escuro() ? 'dark' : 'light'];
    const v = document.createElement('div'); v.className = 'vidro'; ov.appendChild(v);
    document.body.appendChild(ov);
    let engine = null, encerrado = false;
    const logo = escuro() ? 'assets/logo-dark.png' : 'assets/logo-light.png';
    try{
      const G = window.GlassReveal; const look = escuro() ? 'dark' : 'light';
      const settings = Object.assign({}, G.LOOKS[look], { background: FUNDO[look], plateColor: escuro() ? '#141418' : '#ffffff', iconPlate:false, originalColors:true, logoColor:'#E30613', logoScale:.6, finalScale:.8, startZoom:2.3 });
      engine = G.startEngine(v, { current:{ settings, loop:false, speed:1, time:undefined } });
      if(engine) G.loadLogo(logo).then(d=>{ if(!encerrado && engine) engine.setLogo(d); }, ()=>{});
    }catch(e){ engine = null; }
    if(!engine){ v.innerHTML = '<div class="fallback"><img alt="Unigás" src="'+logo+'"></div>'; }
    function fim(){
      if(encerrado) return; encerrado = true; ov.classList.add('sai');
      setTimeout(()=>{ try{ engine && engine.dispose(); }catch(e){} ov.remove(); }, 650);
    }
    const pular = document.createElement('button'); pular.type = 'button'; pular.className = 'pular'; pular.textContent = 'Pular'; pular.addEventListener('click', fim); ov.appendChild(pular);
    ov.addEventListener('click', fim);
    setTimeout(fim, opts.duracao || (engine ? 3700 : 1500));
    return { encerrar: fim };
  }

  /* ---------------- PWA ---------------- */
  let promptInstalar = null;
  window.addEventListener('beforeinstallprompt', e=>{ e.preventDefault(); promptInstalar = e; const b = $('#btn-instalar'); if(b) b.style.display = ''; });
  window.addEventListener('appinstalled', ()=>{ promptInstalar = null; const b = $('#btn-instalar'); if(b) b.style.display = 'none'; });

  /* ---------------- ligações ---------------- */
  function iniciar(){
    pintarTema(escuro());
    aplicarModo(modoAtual());
    menuRecolhido(lsGet('bigode:menu') === '1');
    const tg = $('#side-toggle'); if(tg) tg.addEventListener('click', ()=> menuRecolhido(!document.body.classList.contains('menu-recolhido')));
    const bt = $('#btn-tema'); if(bt) bt.addEventListener('click', e=> trocarTema(!escuro(), e));
    const bb = $('#btn-busca'); if(bb) bb.addEventListener('click', ()=> abrirPaleta(true));
    const bs = $('#btn-sino'); if(bs) bs.addEventListener('click', e=>{ e.stopPropagation(); abrirSino(!$('#pop-sino').classList.contains('on')); });
    const bi = $('#btn-instalar'); if(bi) bi.addEventListener('click', async ()=>{ if(!promptInstalar) return; promptInstalar.prompt(); try{ await promptInstalar.userChoice; }catch(e){} promptInstalar = null; bi.style.display = 'none'; });
    document.addEventListener('click', e=>{ if(!e.target.closest('#pop-sino') && !e.target.closest('#btn-sino')) abrirSino(false); });
    document.addEventListener('keydown', e=>{
      if((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k'){ e.preventDefault(); abrirPaleta(!(paleta && paleta.classList.contains('on'))); }
      else if(e.key === 'Escape'){ if(paleta && paleta.classList.contains('on')) abrirPaleta(false); abrirSino(false); }
    });
    $$('#seg-tema button').forEach(b=> b.addEventListener('click', e=> trocarTema(b.dataset.v === 'dark', e)));
    $$('#seg-modo button').forEach(b=> b.addEventListener('click', ()=> aplicarModo(b.dataset.v)));
    setInterval(()=>{ if(!document.hidden) atualizarAlertas(); }, 15000);
    if('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')){
      navigator.serviceWorker.register('sw.js').catch(()=>{});
    }
    // abertura: uma vez por sessão do navegador (pula com movimento reduzido)
    let ja = false; try{ ja = !!sessionStorage.getItem('bigode:abertura'); sessionStorage.setItem('bigode:abertura','1'); }catch(e){}
    if(!ja && !reduzido() && !/[?&]semabertura/.test(location.search)) abertura();
  }

  window.bigodeUI = { trocarTema, botaoTema, aplicarModo, abertura, abrirPaleta, atualizarAlertas };
  if(document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar); else iniciar();
})();
