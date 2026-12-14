'use strict';

/* ================= Configuração ================= */
const ARROBA_KG = 30;
const PESO_MIN = 20;
const PESO_MAX = 900;
const STORE_KEY = 'pesagem.v1';
const SEXOS = ['M', 'F', '-'];
const COLS_RESUMO = ['Total', 'M', 'F', '-'];
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/* ================= Utilidades ================= */
const $ = (s, el = document) => el.querySelector(s);
const app = $('#app');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const limpa = s => String(s ?? '').replace(/\s+/g, ' ').trim();
const fmt = (n, d) => (n == null || !isFinite(n)) ? '–' : n.toLocaleString('pt-BR', { minimumFractionDigits: d, maximumFractionDigits: d });
const fmtKg = v => fmt(v, Number.isInteger(v) ? 0 : 1);
const pad = n => String(n).padStart(2, '0');
const hojeISO = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const dataCurta = iso => { const [y, m, d] = iso.split('-'); return `${d}/${m}/${y.slice(2)}`; };
const dataLonga = iso => { const [y, m, d] = iso.split('-'); return `${d}/${m}/${y}`; };
const dataArq = iso => { const [y, m, d] = iso.split('-'); return `${d}-${m}-${y.slice(2)}`; };
const parsePeso = s => { const v = parseFloat(String(s).replace(/\s/g, '').replace(',', '.')); return isFinite(v) ? v : NaN; };
const nomeArq = (base, ext) => limpa(base.replace(/[^\p{L}\p{N} ._-]/gu, ' ')) + '.' + ext;
const plural = (n, um, varios) => `${n} ${n === 1 ? um : varios}`;

/* ================= Dados ================= */
const DB = {
  d: { versao: 1, pesagens: [] },
  load() {
    try { const s = localStorage.getItem(STORE_KEY); if (s) this.d = JSON.parse(s); }
    catch (e) { console.error(e); }
    if (!this.d || !Array.isArray(this.d.pesagens)) this.d = { versao: 1, pesagens: [] };
  },
  save() {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(this.d)); return true; }
    catch (e) { alertDlg('ERRO ao gravar os dados no celular:<br>' + esc(e.message)); return false; }
  },
  get(id) { return this.d.pesagens.find(p => p.id === id); },
  abertas() { return this.d.pesagens.filter(p => p.status === 'aberta'); },
};
const modificada = p => { p.modEm = Date.now(); };
const pendenteExport = p => p.status === 'encerrada' && (!p.exportadaEm || (p.modEm || 0) > p.exportadaEm);

/* ================= Cálculos ================= */
function stats(regs) {
  const n = regs.length;
  if (!n) return { n: 0 };
  let soma = 0, max = -Infinity;
  for (const r of regs) { soma += r.peso; if (r.peso > max) max = r.peso; }
  return { n, mediaKg: soma / n, mediaArr: soma / n / ARROBA_KG, maxArr: max / ARROBA_KG };
}
function porSexo(regs) {
  const o = { Total: stats(regs) };
  for (const s of SEXOS) o[s] = stats(regs.filter(r => r.sexo === s));
  return o;
}
const chaveCor = c => norm(c) || '-';
// Mapa chave normalizada -> grafia exibida (a primeira usada)
function canonMap(regs) {
  const m = new Map();
  for (const r of regs) { const k = chaveCor(r.cor); if (!m.has(k)) m.set(k, limpa(r.cor) || '-'); }
  return m;
}
function porCor(regs) {
  const cm = canonMap(regs), g = new Map();
  for (const r of regs) { const k = chaveCor(r.cor); if (!g.has(k)) g.set(k, []); g.get(k).push(r); }
  return [...g.entries()]
    .map(([k, rs]) => ({ cor: cm.get(k), ...stats(rs) }))
    .sort((a, b) => a.cor === '-' ? 1 : b.cor === '-' ? -1 : a.cor.localeCompare(b.cor, 'pt-BR'));
}
function linhasResumo(ps) {
  return [
    ['Cab', ...COLS_RESUMO.map(c => String(ps[c].n))],
    ['Média Kg', ...COLS_RESUMO.map(c => fmt(ps[c].mediaKg, 1))],
    ['Média @', ...COLS_RESUMO.map(c => fmt(ps[c].mediaArr, 2))],
    ['Máx @', ...COLS_RESUMO.map(c => fmt(ps[c].maxArr, 2))],
  ];
}
function linhasCor(regs) {
  const t = stats(regs);
  return {
    corpo: porCor(regs).map(g => [g.cor, String(g.n), fmt(g.mediaKg, 1), fmt(g.mediaArr, 2), fmt(g.maxArr, 2)]),
    total: ['Total', String(t.n), fmt(t.mediaKg, 1), fmt(t.mediaArr, 2), fmt(t.maxArr, 2)],
  };
}
function titulosUsados() {
  const vistos = new Set(), out = [];
  for (const p of [...DB.d.pesagens].sort((a, b) => b.criadaEm - a.criadaEm)) {
    const k = norm(p.titulo);
    if (!vistos.has(k)) { vistos.add(k); out.push(p.titulo); }
  }
  return out;
}

/* ================= Diálogos ================= */
function layer(html, cls = '') {
  const ov = document.createElement('div');
  ov.className = 'overlay';
  ov.innerHTML = `<div class="sheet ${cls}">${html}</div>`;
  document.body.appendChild(ov);
  return { el: ov.firstElementChild, close: () => ov.remove() };
}
function confirmDlg(msg, ok = 'OK', cancel = 'Cancelar', perigo = false) {
  if (document.activeElement) document.activeElement.blur();
  return new Promise(res => {
    const l = layer(`<div class="msg">${msg}</div><div class="acoes">
      <button class="btn secundario" data-r="0">${cancel}</button>
      <button class="btn ${perigo ? 'perigo' : 'primario'}" data-r="1">${ok}</button></div>`, 'dlg');
    l.el.addEventListener('click', e => {
      const b = e.target.closest('[data-r]'); if (!b) return;
      l.close(); res(b.dataset.r === '1');
    });
  });
}
function alertDlg(msg) {
  return new Promise(res => {
    const l = layer(`<div class="msg">${msg}</div><div class="acoes"><button class="btn primario">OK</button></div>`, 'dlg');
    l.el.querySelector('button').onclick = () => { l.close(); res(); };
  });
}
let toastT;
function toast(msg, erro = false) {
  const t = $('#toast');
  t.textContent = msg; t.className = 'toast' + (erro ? ' erro' : ''); t.hidden = false;
  clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, 1800);
}

/* ================= Seletor de data por rolagem ================= */
const MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
const ITEM_H = 44;
function datePicker(host, iso) {
  const [y0, m0, d0] = iso.split('-').map(Number);
  const anoAtual = new Date().getFullYear();
  const anos = [];
  for (let a = anoAtual - 10; a <= anoAtual + 1; a++) anos.push(a);
  if (!anos.includes(y0)) { anos.push(y0); anos.sort((a, b) => a - b); }
  host.className = 'wheel';
  host.innerHTML = '<div class="col"></div><div class="col"></div><div class="col"></div><div class="band"></div>';
  const [cd, cm, cy] = host.querySelectorAll('.col');
  const fill = (col, items) => { col.innerHTML = `<div class="pad"></div>${items.map(t => `<div class="it">${t}</div>`).join('')}<div class="pad"></div>`; };
  const idx = (col, max) => Math.min(Math.max(0, Math.round(col.scrollTop / ITEM_H)), max - 1);
  const diasNoMes = (yy, mm) => new Date(yy, mm, 0).getDate();
  const ano = () => anos[idx(cy, anos.length)];
  const mes = () => idx(cm, 12) + 1;
  const nDias = () => cd.querySelectorAll('.it').length;
  const ajustaDias = () => {
    const n = diasNoMes(ano(), mes());
    if (nDias() !== n) {
      const d = Math.min(idx(cd, nDias()) + 1, n);
      fill(cd, Array.from({ length: n }, (_, i) => pad(i + 1)));
      cd.scrollTop = (d - 1) * ITEM_H;
    }
  };
  const aoParar = (col, fn) => { let t; col.addEventListener('scroll', () => { clearTimeout(t); t = setTimeout(fn, 120); }, { passive: true }); };
  fill(cm, MESES); fill(cy, anos);
  fill(cd, Array.from({ length: diasNoMes(y0, m0) }, (_, i) => pad(i + 1)));
  aoParar(cm, ajustaDias); aoParar(cy, ajustaDias);
  host.addEventListener('click', e => {
    const it = e.target.closest('.it'); if (!it) return;
    const col = it.parentElement;
    col.scrollTo({ top: [...col.querySelectorAll('.it')].indexOf(it) * ITEM_H, behavior: 'smooth' });
  });
  requestAnimationFrame(() => {
    cd.scrollTop = (d0 - 1) * ITEM_H;
    cm.scrollTop = (m0 - 1) * ITEM_H;
    cy.scrollTop = anos.indexOf(y0) * ITEM_H;
  });
  return {
    get() {
      const y = ano(), m = mes(), d = Math.min(idx(cd, nDias()) + 1, diasNoMes(y, m));
      return `${y}-${pad(m)}-${pad(d)}`;
    },
  };
}

/* ================= Definir sexo da pesagem ================= */
function controleSexo(host, valor) {
  host.innerHTML = `
    <label class="chk"><input type="checkbox" ${valor ? 'checked' : ''}> Definir sexo da pesagem</label>
    <div class="seg" ${valor ? '' : 'hidden'}>${['M', 'F'].map(s => `<button type="button" data-s="${s}" class="${valor === s ? 'on' : ''}">${s}</button>`).join('')}</div>`;
  const chk = host.querySelector('input'), seg = host.querySelector('.seg');
  let v = valor || '';
  const ctl = { onchange: () => {}, ativo: () => chk.checked, get: () => (chk.checked ? v : '') };
  chk.addEventListener('change', () => { seg.hidden = !chk.checked; ctl.onchange(); });
  seg.addEventListener('click', e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    v = b.dataset.s;
    seg.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b));
    ctl.onchange();
  });
  return ctl;
}

/* ================= Telas ================= */
const rotas = [
  [/^#?(inicio)?$/, telaInicio],
  [/^#nova$/, telaNova],
  [/^#registro-([a-z0-9]+)$/, telaRegistro],
  [/^#historico$/, telaHistorico],
  [/^#pesagem-([a-z0-9]+)$/, telaDetalhe],
];
function render() {
  document.querySelectorAll('.overlay').forEach(o => o.remove());
  const h = location.hash || '#inicio';
  for (const [re, fn] of rotas) {
    const m = h.match(re);
    if (m) { window.scrollTo(0, 0); fn(...m.slice(1).filter(x => x && x !== 'inicio')); return; }
  }
  location.replace('#inicio');
}

/* ---------- Início ---------- */
function telaInicio() {
  const abertas = DB.abertas().sort((a, b) => b.criadaEm - a.criadaEm);
  app.innerHTML = `
  <header class="top"><h1>Pesagem do Gado</h1></header>
  <main class="home">
    ${abertas.map(p => `
      <a class="card-aberta" href="#registro-${p.id}">
        <span class="tag">Em andamento</span>
        <b>${esc(p.titulo)}</b>
        <span>${dataCurta(p.data)} · ${plural(p.registros.length, 'animal', 'animais')}</span>
        <span class="continuar">Continuar ›</span>
      </a>`).join('')}
    <a class="btn-home" href="#nova">Nova Pesagem</a>
    <a class="btn-home" href="#historico">Histórico</a>
    <button class="btn-home" disabled>Dashboard <small>(em breve)</small></button>
  </main>`;
}

/* ---------- Nova Pesagem ---------- */
function telaNova() {
  app.innerHTML = `
  <header class="top"><a class="voltar" href="#inicio">‹</a><h1>Nova Pesagem</h1></header>
  <main>
    <label class="lbl" for="titulo">Título</label>
    <input id="titulo" type="text" autocomplete="off" autocapitalize="sentences" placeholder="ex.: Novilhas Piquete 1">
    <div id="ac" class="ac" hidden></div>
    <label class="lbl">Data</label>
    <div id="dp"></div>
    <div id="sx"></div>
    <button id="criar" class="btn primario grande" disabled>Criar</button>
  </main>`;
  const inp = $('#titulo'), ac = $('#ac'), btn = $('#criar');
  const dp = datePicker($('#dp'), hojeISO());
  const sx = controleSexo($('#sx'), '');
  const podeCriar = () => !!inp.value.trim() && (!sx.ativo() || !!sx.get());
  sx.onchange = () => { btn.disabled = !podeCriar(); };
  const titulos = titulosUsados();
  const sugerir = () => {
    btn.disabled = !podeCriar();
    const q = norm(inp.value);
    const sug = titulos.filter(t => !q || (norm(t).includes(q) && norm(t) !== q)).slice(0, 6);
    ac.innerHTML = sug.map(t => `<button type="button" data-t="${esc(t)}">${esc(t)}</button>`).join('');
    ac.hidden = !sug.length;
  };
  inp.addEventListener('input', sugerir);
  inp.addEventListener('focus', sugerir);
  inp.addEventListener('blur', () => { ac.hidden = true; });
  ac.addEventListener('pointerdown', e => e.preventDefault());
  ac.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    inp.value = b.dataset.t; ac.hidden = true; btn.disabled = !podeCriar(); inp.blur();
  });
  btn.addEventListener('click', () => {
    const titulo = limpa(inp.value); if (!podeCriar()) return;
    const p = { id: uid(), titulo, data: dp.get(), sexoPadrao: sx.get() || null, status: 'aberta', criadaEm: Date.now(), registros: [] };
    DB.d.pesagens.push(p);
    if (DB.save()) location.replace('#registro-' + p.id);
  });
}

/* ---------- Registro dos animais ---------- */
function telaRegistro(id) {
  const p = DB.get(id);
  if (!p) { location.replace('#inicio'); return; }
  if (p.status !== 'aberta') { location.replace('#pesagem-' + id); return; }
  app.innerHTML = `
  <header class="top compacto"><a class="voltar" id="voltar" href="#inicio">‹</a><div class="ref"><b>${esc(p.titulo)}</b> · ${dataCurta(p.data)}${p.sexoPadrao ? ' · ' + p.sexoPadrao : ''}</div></header>
  <main class="reg">
    <label class="lbl" for="cor">Cor/Marca</label>
    <input id="cor" type="text" autocomplete="off" autocapitalize="sentences" enterkeyhint="next">
    <div id="chips" class="chips" hidden></div>
    <div class="linha">
      <div><label class="lbl" for="sexo">Sexo</label>
        <select id="sexo"><option value=""></option><option value="M">M</option><option value="F">F</option><option value="-">-</option></select></div>
      <div class="cresce"><label class="lbl" for="num">Número</label>
        <input id="num" type="text" inputmode="numeric" autocomplete="off" enterkeyhint="next"></div>
    </div>
    <label class="lbl" for="peso">Peso (kg)</label>
    <input id="peso" class="peso" type="text" inputmode="decimal" autocomplete="off" enterkeyhint="done">
    <button id="salvar" class="btn primario grande" disabled>Salvar</button>
    <div id="ultimos" class="ultimos"></div>
    <button id="encerrar" class="btn secundario">Encerrar pesagem</button>
  </main>
  <footer class="contador" id="contador"></footer>`;

  const cor = $('#cor'), sexo = $('#sexo'), num = $('#num'), peso = $('#peso'), salvar = $('#salvar'), chips = $('#chips');
  const sexoPadrao = p.sexoPadrao || '';   // sexo definido na criação da pesagem (pode ser trocado por animal)
  sexo.value = sexoPadrao;
  const ult = p.registros[p.registros.length - 1];
  let sugestao = ult ? ult.cor : null;   // valor do animal anterior
  let sugAtiva = !!sugestao;             // sugestão em cinza ainda valendo?

  const aplicaSugestao = () => {
    cor.value = '';
    cor.placeholder = sugAtiva ? sugestao : '';
    cor.classList.toggle('sug', sugAtiva);
  };
  const coresUsadas = () => [...canonMap(p.registros).entries()].filter(([k]) => k !== '-').map(([, v]) => v);
  const mostraChips = () => {
    const q = norm(cor.value);
    const lst = coresUsadas().filter(c => !q || (norm(c).includes(q) && norm(c) !== q));
    chips.innerHTML = lst.map(c => `<button type="button" data-c="${esc(c)}">${esc(c)}</button>`).join('');
    chips.hidden = !lst.length;
  };
  const atualizaLista = () => {
    const n = p.registros.length;
    $('#ultimos').innerHTML = n
      ? '<div class="lbl">Últimos registros</div>' + p.registros.slice(-3).map((r, i) => linhaReg(r, n - Math.min(3, n) + i + 1)).reverse().join('')
      : '';
    $('#contador').textContent = plural(n, 'animal registrado', 'animais registrados');
  };

  // Cor/Marca: ao tocar, a sugestão some e o campo fica vazio
  cor.addEventListener('focus', () => {
    if (sugAtiva) { sugAtiva = false; cor.placeholder = ''; cor.classList.remove('sug'); }
    mostraChips();
  });
  cor.addEventListener('input', mostraChips);
  cor.addEventListener('blur', () => { chips.hidden = true; });
  chips.addEventListener('pointerdown', e => e.preventDefault());
  chips.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    cor.value = b.dataset.c; chips.hidden = true; num.focus();
  });

  // Teclado: Enter avança; Enter no peso salva
  cor.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); num.focus(); } });
  num.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); peso.focus(); } });
  peso.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); if (!salvar.disabled) salvar.click(); } });
  peso.addEventListener('input', () => { salvar.disabled = !peso.value.trim(); });

  async function registrarAtual() {
    const v = parsePeso(peso.value);
    if (!(v > 0)) { toast('Peso inválido', true); peso.focus(); return false; }
    const r = {
      id: uid(),
      cor: limpa(cor.value) || (sugAtiva ? sugestao : '-'),
      sexo: sexo.value || '-',
      numero: limpa(num.value) || '-',
      peso: v,
      ts: Date.now(),
    };
    if (!(await checaAvisos(p, r, null))) return false;
    p.registros.push(r); modificada(p);
    if (!DB.save()) { p.registros.pop(); return false; }
    sugestao = r.cor; sugAtiva = true;
    num.value = ''; peso.value = ''; sexo.value = sexoPadrao;
    aplicaSugestao();
    salvar.disabled = true;
    atualizaLista();
    toast(`✓ Nº ${p.registros.length} salvo: ${fmtKg(v)} kg`);
    return true;
  }

  salvar.addEventListener('click', async () => {
    salvar.disabled = true;
    if (await registrarAtual()) num.focus();
    else salvar.disabled = !peso.value.trim();
  });

  $('#ultimos').addEventListener('click', e => {
    const l = e.target.closest('.reg-linha');
    if (l) editarRegistro(p, l.dataset.id, atualizaLista);
  });

  $('#voltar').addEventListener('click', async e => {
    if (!peso.value.trim()) return;
    e.preventDefault();
    if (await confirmDlg('O animal preenchido na tela ainda não foi salvo.<br>Sair e descartá-lo?', 'Sair', 'Voltar')) location.hash = '#inicio';
  });

  $('#encerrar').addEventListener('click', async () => {
    const pendente = peso.value.trim() !== '';
    const n = p.registros.length + (pendente ? 1 : 0);
    if (n === 0) {
      if (await confirmDlg('Nenhum animal registrado.<br>Descartar esta pesagem?', 'Descartar', 'Voltar', true)) {
        DB.d.pesagens = DB.d.pesagens.filter(x => x !== p); DB.save(); location.replace('#inicio');
      }
      return;
    }
    const msg = `Encerrar a pesagem <b>${esc(p.titulo)}</b> com <b>${plural(n, 'animal', 'animais')}</b>?`
      + (pendente ? '<br><small>O animal preenchido na tela será salvo.</small>' : '');
    if (!(await confirmDlg(msg, 'Encerrar', 'Voltar'))) return;
    if (pendente && !(await registrarAtual())) return;
    p.status = 'encerrada'; p.encerradaEm = Date.now();
    DB.save();
    exportar(p, () => location.replace('#inicio'));
  });

  aplicaSugestao();
  atualizaLista();
}

function linhaReg(r, n) {
  return `<div class="reg-linha" data-id="${r.id}"><span class="n">${n}</span>
    <span class="info">${esc(r.cor)} · ${esc(r.sexo)} · Nº ${esc(r.numero)}</span>
    <span class="kg">${fmtKg(r.peso)} kg</span></div>`;
}

async function checaAvisos(p, r, ignorarId) {
  if (r.peso < PESO_MIN || r.peso > PESO_MAX) {
    const ok = await confirmDlg(`Peso de <b>${fmtKg(r.peso)} kg</b> está fora da faixa usual (${PESO_MIN}–${PESO_MAX} kg).<br>Salvar assim mesmo?`, 'Salvar', 'Corrigir');
    if (!ok) return false;
  }
  if (r.numero !== '-') {
    const dup = p.registros.find(x => x.id !== ignorarId && norm(x.numero) === norm(r.numero) && chaveCor(x.cor) === chaveCor(r.cor));
    if (dup) {
      const ok = await confirmDlg(`<b>${esc(r.cor)} nº ${esc(r.numero)}</b> já foi registrado nesta pesagem (${fmtKg(dup.peso)} kg).<br>Salvar assim mesmo?`, 'Salvar', 'Corrigir');
      if (!ok) return false;
    }
  }
  return true;
}

function editarRegistro(p, rid, aoConcluir) {
  const r = p.registros.find(x => x.id === rid); if (!r) return;
  const n = p.registros.indexOf(r) + 1;
  const l = layer(`
    <h3>Animal ${n}</h3>
    <label class="lbl">Cor/Marca</label><input id="eCor" type="text" autocomplete="off" value="${esc(r.cor === '-' ? '' : r.cor)}">
    <div class="linha">
      <div><label class="lbl">Sexo</label><select id="eSexo">${SEXOS.map(s => `<option value="${s}" ${r.sexo === s ? 'selected' : ''}>${s}</option>`).join('')}</select></div>
      <div class="cresce"><label class="lbl">Número</label><input id="eNum" type="text" inputmode="numeric" autocomplete="off" value="${esc(r.numero === '-' ? '' : r.numero)}"></div>
    </div>
    <label class="lbl">Peso (kg)</label><input id="ePeso" class="peso" type="text" inputmode="decimal" autocomplete="off" value="${String(r.peso).replace('.', ',')}">
    <div class="acoes"><button class="btn secundario" data-a="cancelar">Cancelar</button><button class="btn primario" data-a="salvar">Salvar</button></div>
    <button class="btn link-perigo" data-a="excluir">Excluir este registro</button>`);
  l.el.addEventListener('click', async e => {
    const b = e.target.closest('[data-a]'); if (!b) return;
    const a = b.dataset.a;
    if (a === 'cancelar') { l.close(); return; }
    if (a === 'excluir') {
      if (!(await confirmDlg(`Excluir o animal ${n} (${esc(r.cor)} · Nº ${esc(r.numero)} · ${fmtKg(r.peso)} kg)?`, 'Excluir', 'Voltar', true))) return;
      p.registros.splice(p.registros.indexOf(r), 1); modificada(p); DB.save();
      l.close(); toast('Registro excluído'); aoConcluir(); return;
    }
    const v = parsePeso($('#ePeso', l.el).value);
    if (!(v > 0)) { toast('Peso inválido', true); return; }
    const novo = { cor: limpa($('#eCor', l.el).value) || '-', sexo: $('#eSexo', l.el).value, numero: limpa($('#eNum', l.el).value) || '-', peso: v };
    if (!(await checaAvisos(p, novo, r.id))) return;
    const antigo = { ...r };
    Object.assign(r, novo); modificada(p);
    if (!DB.save()) { Object.assign(r, antigo); return; }
    l.close(); toast('Registro alterado'); aoConcluir();
  });
}

/* ---------- Histórico ---------- */
function telaHistorico() {
  const ps = [...DB.d.pesagens].sort((a, b) => b.data.localeCompare(a.data) || b.criadaEm - a.criadaEm);
  app.innerHTML = `
  <header class="top"><a class="voltar" href="#inicio">‹</a><h1>Histórico</h1></header>
  <main>
    ${ps.length ? `
    <table class="hist"><thead><tr><th>Título</th><th>Data</th><th class="r">Cab</th><th class="r">Média (@)</th></tr></thead><tbody>
      ${ps.map(p => {
        const s = stats(p.registros);
        const tag = p.status === 'aberta' ? '<br><span class="tag">em andamento</span>' : pendenteExport(p) ? '<br><span class="tag alerta">não exportada</span>' : '';
        return `<tr data-id="${p.id}"><td><span class="link">${esc(p.titulo)}</span>${tag}</td><td>${dataCurta(p.data)}</td><td class="r">${s.n}</td><td class="r">${fmt(s.mediaArr, 2)}</td></tr>`;
      }).join('')}
    </tbody></table>
    <button id="backup" class="btn secundario">Exportar tudo (backup)</button>` : '<p class="vazio">Nenhuma pesagem registrada.</p>'}
  </main>`;
  app.querySelectorAll('.hist tbody tr').forEach(tr => tr.addEventListener('click', () => { location.hash = '#pesagem-' + tr.dataset.id; }));
  const bk = $('#backup');
  if (bk) bk.addEventListener('click', async () => {
    try {
      const ok = await compartilhar(gerarXlsx(DB.d.pesagens), nomeArq(`Backup pesagens ${dataArq(hojeISO())}`, 'xlsx'), XLSX_MIME);
      if (ok) { const t = Date.now(); DB.d.pesagens.forEach(p => { if (p.status === 'encerrada') p.exportadaEm = t; }); DB.save(); telaHistorico(); }
    } catch (err) { alertDlg('Falha ao exportar:<br>' + esc(err.message)); }
  });
}

/* ---------- Detalhe da pesagem ---------- */
function telaDetalhe(id) {
  const p = DB.get(id);
  if (!p) { location.replace('#historico'); return; }
  let listaAberta = false;
  const desenha = () => {
    const ps = porSexo(p.registros), lc = linhasCor(p.registros);
    app.innerHTML = `
    <header class="top"><a class="voltar" href="#historico">‹</a><h1>Pesagem</h1></header>
    <main class="det">
      <div class="det-cab">
        <div><div class="lbl">Título</div><b>${esc(p.titulo)}</b></div>
        <div><div class="lbl">Data</div><b>${dataLonga(p.data)}</b></div>
        <button class="mini" id="editarCab">Editar</button>
      </div>
      ${p.status === 'aberta' ? `<a class="btn primario" href="#registro-${p.id}">Continuar pesagem</a>` : ''}
      <table class="resumo">
        <thead><tr><th></th>${COLS_RESUMO.map(c => `<th>${c}</th>`).join('')}</tr></thead>
        <tbody>${linhasResumo(ps).map(l => `<tr><th>${l[0]}</th>${l.slice(1).map(v => `<td>${v}</td>`).join('')}</tr>`).join('')}</tbody>
      </table>
      <div class="lbl secao">Por Cor/Marca</div>
      <table class="resumo cor">
        <thead><tr><th style="text-align:left">Cor/Marca</th><th>Cab</th><th>Média Kg</th><th>Média @</th><th>Máx @</th></tr></thead>
        <tbody>
          ${lc.corpo.map(l => `<tr><th>${esc(l[0])}</th>${l.slice(1).map(v => `<td>${v}</td>`).join('')}</tr>`).join('')}
          <tr class="total"><th>Total</th>${lc.total.slice(1).map(v => `<td>${v}</td>`).join('')}</tr>
        </tbody>
      </table>
      <button id="exportar" class="btn primario grande">Exportar</button>
      <details class="animais" ${listaAberta ? 'open' : ''}><summary>Animais (${p.registros.length}) — tocar para editar</summary>
        <div id="lista">${p.registros.map((r, i) => linhaReg(r, i + 1)).reverse().join('')}</div>
      </details>
      ${p.status === 'encerrada' ? '<button id="reabrir" class="btn secundario">Reabrir pesagem</button>' : ''}
      <button id="excluirP" class="btn link-perigo">Excluir pesagem</button>
    </main>`;
    $('details.animais').addEventListener('toggle', e => { listaAberta = e.target.open; });
    $('#lista').addEventListener('click', e => {
      const l = e.target.closest('.reg-linha');
      if (l) editarRegistro(p, l.dataset.id, desenha);
    });
    $('#exportar').addEventListener('click', () => exportar(p, null));
    $('#editarCab').addEventListener('click', () => editarCabecalho(p, desenha));
    const re = $('#reabrir');
    if (re) re.addEventListener('click', async () => {
      if (!(await confirmDlg(`Reabrir <b>${esc(p.titulo)}</b> para registrar mais animais?`, 'Reabrir', 'Voltar'))) return;
      p.status = 'aberta'; DB.save(); location.hash = '#registro-' + p.id;
    });
    $('#excluirP').addEventListener('click', async () => {
      if (!(await confirmDlg(`Excluir a pesagem <b>${esc(p.titulo)}</b> (${dataCurta(p.data)}) e seus <b>${plural(p.registros.length, 'animal', 'animais')}</b>?<br><small>Isso não pode ser desfeito.</small>`, 'Excluir', 'Voltar', true))) return;
      DB.d.pesagens = DB.d.pesagens.filter(x => x !== p); DB.save();
      location.replace('#historico');
    });
  };
  desenha();
}

function editarCabecalho(p, aoConcluir) {
  const l = layer(`
    <h3>Editar pesagem</h3>
    <label class="lbl">Título</label><input id="hTit" type="text" autocomplete="off" value="${esc(p.titulo)}">
    <label class="lbl">Data</label><div id="hDp"></div>
    <div id="hSx"></div>
    <div class="acoes"><button class="btn secundario" data-a="0">Cancelar</button><button class="btn primario" data-a="1">Salvar</button></div>`);
  const dp = datePicker($('#hDp', l.el), p.data);
  const sx = controleSexo($('#hSx', l.el), p.sexoPadrao || '');
  l.el.addEventListener('click', e => {
    const b = e.target.closest('[data-a]'); if (!b) return;
    if (b.dataset.a === '1') {
      const t = limpa($('#hTit', l.el).value);
      if (!t) { toast('Informe o título', true); return; }
      if (sx.ativo() && !sx.get()) { toast('Escolha M ou F', true); return; }
      p.titulo = t; p.data = dp.get(); p.sexoPadrao = sx.get() || null; modificada(p); DB.save();
    }
    l.close(); aoConcluir();
  });
}

/* ================= Exportação ================= */
function exportar(p, aoFechar) {
  const doDia = DB.d.pesagens.filter(x => x.data === p.data);
  const l = layer(`
    <h3>Exportar</h3>
    <div class="sub">${esc(p.titulo)} · ${dataCurta(p.data)}</div>
    <button class="btn opcao" data-x="xlsx">Excel – dados desta pesagem</button>
    <button class="btn opcao" data-x="dia">Excel – todas as pesagens de ${dataCurta(p.data)}<small>(${doDia.length})</small></button>
    <button class="btn opcao" data-x="pdf">PDF – resumo</button>
    <button class="btn secundario" data-x="fechar">${aoFechar ? 'Agora não' : 'Fechar'}</button>`);
  l.el.addEventListener('click', async e => {
    const b = e.target.closest('[data-x]'); if (!b) return;
    const x = b.dataset.x;
    if (x === 'fechar') { l.close(); if (aoFechar) aoFechar(); return; }
    try {
      let ok;
      if (x === 'xlsx') ok = await compartilhar(gerarXlsx([p]), nomeArq(`Pesagem ${p.titulo} ${dataArq(p.data)}`, 'xlsx'), XLSX_MIME);
      else if (x === 'dia') ok = await compartilhar(gerarXlsx(doDia), nomeArq(`Pesagens ${dataArq(p.data)}`, 'xlsx'), XLSX_MIME);
      else ok = await compartilhar(gerarPdf(p), nomeArq(`Resumo ${p.titulo} ${dataArq(p.data)}`, 'pdf'), 'application/pdf');
      if (ok) {
        const t = Date.now();
        (x === 'dia' ? doDia : [p]).forEach(q => { q.exportadaEm = t; });
        DB.save();
        b.classList.add('feito');
        $('[data-x="fechar"]', l.el).textContent = 'Concluir';
      }
    } catch (err) {
      console.error(err);
      alertDlg('Falha ao exportar:<br>' + esc(err.message));
    }
  });
}

function serialExcel(iso) {
  const [y, m, d] = iso.split('-').map(Number);
  return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
}
const celulaNumero = s => /^[1-9]\d{0,14}$/.test(s) ? Number(s) : s;

function gerarXlsx(pesagens) {
  const ordem = [...pesagens].sort((a, b) => a.data.localeCompare(b.data) || a.criadaEm - b.criadaEm);
  const cm = canonMap(ordem.flatMap(p => p.registros));
  const aoa = [['Pesagem', 'Data', 'Cor/Marca', 'Número', 'Sexo', 'Peso (kg)']];
  for (const p of ordem) for (const r of p.registros)
    aoa.push([p.titulo, serialExcel(p.data), cm.get(chaveCor(r.cor)), celulaNumero(r.numero), r.sexo, r.peso]);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (let i = 1; i < aoa.length; i++) ws[XLSX.utils.encode_cell({ r: i, c: 1 })].z = 'dd/mm/yyyy';
  ws['!cols'] = [{ wch: 26 }, { wch: 11 }, { wch: 18 }, { wch: 12 }, { wch: 6 }, { wch: 10 }];
  ws['!autofilter'] = { ref: ws['!ref'] };
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Dados');
  return new Blob([XLSX.write(wb, { bookType: 'xlsx', type: 'array' })], { type: XLSX_MIME });
}

function gerarPdf(p) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  const tabela = (opts) => (window.autoTable ? window.autoTable(doc, opts) : doc.autoTable(opts));
  const verde = [30, 107, 63];
  doc.setFont('helvetica', 'bold'); doc.setFontSize(17);
  doc.text(p.titulo, 15, 20);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(11);
  doc.text(`Data da pesagem: ${dataLonga(p.data)}`, 15, 27);
  tabela({
    startY: 34, theme: 'grid',
    head: [['', ...COLS_RESUMO]],
    body: linhasResumo(porSexo(p.registros)),
    styles: { fontSize: 11, halign: 'right', cellPadding: 2.5 },
    headStyles: { fillColor: verde, halign: 'right' },
    columnStyles: { 0: { halign: 'left', fontStyle: 'bold', cellWidth: 32 }, 1: { fontStyle: 'bold' } },
  });
  let y = doc.lastAutoTable.finalY + 10;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(12);
  doc.text('Por Cor/Marca', 15, y);
  const lc = linhasCor(p.registros);
  tabela({
    startY: y + 3, theme: 'grid',
    head: [['Cor/Marca', 'Cab', 'Média Kg', 'Média @', 'Máx @']],
    body: lc.corpo, foot: [lc.total],
    styles: { fontSize: 11, halign: 'right', cellPadding: 2.5 },
    headStyles: { fillColor: verde, halign: 'right' },
    footStyles: { fillColor: [235, 238, 240], textColor: 20, halign: 'right' },
    columnStyles: { 0: { halign: 'left' } },
    didParseCell: d => { if (d.column.index === 0) d.cell.styles.halign = 'left'; },
  });
  y = doc.lastAutoTable.finalY + 8;
  const agora = new Date();
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(110);
  doc.text(`Valores em @ = peso vivo (kg) ÷ ${ARROBA_KG}. Gerado em ${dataLonga(hojeISO())} ${pad(agora.getHours())}:${pad(agora.getMinutes())}.`, 15, y);
  return doc.output('blob');
}

// Envia o arquivo pelo menu de compartilhamento do celular (WhatsApp, Gmail, e-mail...)
async function compartilhar(blob, nome, mime) {
  const cap = window.Capacitor;
  if (cap && cap.isNativePlatform && cap.isNativePlatform()) {
    const { Filesystem, Share } = cap.Plugins;
    const b64 = await new Promise((res, rej) => {
      const fr = new FileReader();
      fr.onload = () => res(String(fr.result).split(',')[1]);
      fr.onerror = () => rej(fr.error);
      fr.readAsDataURL(blob);
    });
    const w = await Filesystem.writeFile({ path: nome, data: b64, directory: 'CACHE' });
    try { await Share.share({ title: nome, files: [w.uri], dialogTitle: 'Enviar ' + nome }); }
    catch (e) { if (/cancel/i.test(String(e && e.message))) return false; throw e; }
    return true;
  }
  if (window.self !== window.top) {
    await alertDlg('Esta é a versão de teste no navegador: aqui a exportação não funciona.<br>Ela funcionará no app instalado no celular.');
    return false;
  }
  const file = new File([blob], nome, { type: mime });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: nome }); return true; }
    catch (e) { if (e.name === 'AbortError') return false; console.warn('share falhou, baixando', e); }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = nome;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  toast('Arquivo baixado: ' + nome);
  return true;
}

/* ================= Botão voltar do Android ================= */
function configurarVoltarAndroid() {
  const cap = window.Capacitor;
  if (!(cap && cap.isNativePlatform && cap.isNativePlatform() && cap.Plugins.App)) return;
  cap.Plugins.App.addListener('backButton', () => {
    const ovs = document.querySelectorAll('.overlay');
    if (ovs.length) {   // diálogo aberto: voltar = cancelar
      const ov = ovs[ovs.length - 1];
      const b = ov.querySelector('[data-r="0"],[data-a="cancelar"],[data-a="0"],[data-x="fechar"]') || ov.querySelector('.acoes button');
      if (b) b.click(); else ov.remove();
      return;
    }
    const h = location.hash || '#inicio';
    if (h === '#inicio') { cap.Plugins.App.exitApp(); return; }
    const v = document.querySelector('.voltar');
    if (v) v.click(); else location.hash = '#inicio';
  });
}

/* ================= Início ================= */
DB.load();
if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
window.addEventListener('hashchange', render);
configurarVoltarAndroid();
render();
