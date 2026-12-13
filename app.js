/* =================== Utilitários comuns =================== */
const $ = id => document.getElementById(id);
const norm = s => String(s ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g,"").trim().toUpperCase();
const pct = v => v == null || isNaN(v) ? "–" : (v*100).toFixed(1).replace(".",",")+"%";
const fmt = v => v == null || isNaN(v) ? "–" : v.toFixed(2).replace(".",",");
// Converte número ou texto numérico ("6101", " 8 ", "7,5") em número; senão retorna null
const num = v => {
  if (typeof v === "number") return isNaN(v) ? null : v;
  if (v == null) return null;
  const s = String(v).trim().replace(",", ".");
  return s !== "" && !isNaN(s) ? Number(s) : null;
};
const PALETA = ["#1f3a68","#3498db","#27ae60","#e67e22","#8e44ad","#16a085","#c0392b","#7f8c8d"];
const BASE = { responsive:true, maintainAspectRatio:false, plugins:{ legend:{ display:false } } };
const EIXO_PCT = { min:0, max:100, ticks:{ callback:v => v+"%" } };
const Y_AL = { ticks:{ precision:0 }, title:{ display:true, text:"Alunos" } };
let charts = {};

const mk = (id, type, o = {}) => new Chart($(id), { type, data:{ labels:[], datasets:[{ data:[] }] }, options:{ ...BASE, ...o } });
const aba = (wb, n) => wb.SheetNames.find(s => norm(s) === norm(n));
const linhas = (wb, n) => { const a = aba(wb, n); return a ? XLSX.utils.sheet_to_json(wb.Sheets[a], { header:1, defval:null }) : []; };
const listaSimples = (wb, n) => linhas(wb, n).filter(r => num(r[0]) != null && r[1]);
const achaCab = (m, ...nomes) => m.findIndex(r => nomes.every(n => r.some(c => norm(c) === n)));
const media = (l, f) => { const v = l.map(f).filter(x => x != null); return v.length ? v.reduce((s, x) => s + x, 0) / v.length : null; };
const opts = (id, l, todas = "Todas") => $(id).innerHTML = (todas ? `<option value="">${todas}</option>` : "") + l.map(v => `<option>${v}</option>`).join("");
const on = (id, ev, fn) => $(id).addEventListener(ev, fn);
const chips = l => $("chips").innerHTML = l.filter(Boolean).map(t => `<span>${t}</span>`).join("");

function liga(st, mapa, cb, extra){
  Object.entries(mapa).forEach(([id, k]) => on(id, "input", e => { st[k] = e.target.value; extra && extra(k); cb(); }));
}
function botaoLimpar(st, valores, cb){
  on("limpar", "click", () => { Object.assign(st, valores); document.querySelectorAll(".filtros input").forEach(i => i.value = ""); cb(); });
}
function ordenar(lista, val, st){
  lista.sort((x, y) => { const a = val(x), b = val(y);
    return (typeof a === "string" ? a.localeCompare(b, "pt-BR") : (a ?? -1) - (b ?? -1)) * (st.asc ? 1 : -1); });
}
function bindOrd(st, cb){
  document.querySelectorAll("#cab th[data-k]").forEach(th => th.onclick = () => {
    st.asc = st.ord === th.dataset.k ? !st.asc : true; st.ord = th.dataset.k; cb(); });
}
function aviso(rotulo, rows){
  const el = $("aviso"); el.hidden = !rows.length;
  el.textContent = rows.length ? `⚠ ${rotulo} (${rows.length}, sem notas, fora dos gráficos): ` + rows.map(r => `${r[1]} (${r[2]})`).join("; ") : "";
}
function tabela(lista, linha, ncol){
  $("cont").textContent = `(${lista.length})`;
  $("tab").querySelector("tbody").innerHTML = lista.map(linha).join("") || `<tr><td colspan="${ncol}">Nenhum aluno corresponde à seleção.</td></tr>`;
}

/* ---------- Modelos de HTML ---------- */
const sel = (id, l) => `<label>${l} <select id="${id}"></select></label>`;
const BUSCA = `<label>Buscar aluno <input id="fBusca" type="search" placeholder="Nome ou código"></label>`;
const kpi = (id, l) => `<div><span id="${id}">–</span>${l}</div>`;
const fig = (id, tit, aria, cls = "") => `<figure class="${cls}"><figcaption>${tit}</figcaption><canvas id="${id}" role="img" aria-label="${aria}"></canvas></figure>`;
const th = (k, l, id = "") => `<th scope="col" ${k ? `data-k="${k}"` : ""} ${id ? `id="${id}"` : ""}>${l}</th>`;
const painel = (filtros, kpis, figs, ths) => `
  <section class="filtros" aria-label="Filtros">${filtros}<button id="limpar" type="button">Limpar seleções</button></section>
  <p id="chips" aria-live="polite"></p>
  <section class="kpis" aria-label="Indicadores">${kpis}</section>
  <section class="graficos">${figs}</section>
  <p id="aviso" class="aviso" hidden></p>
  <section><h2>Alunos <small id="cont"></small></h2>
    <div class="tabela"><table id="tab"><thead><tr id="cab">${ths}</tr></thead><tbody></tbody></table></div></section>`;

/* =================== Módulo 1: Acertos (aba "Alunos") =================== */
const Acertos = (() => {
  const FX = ["0% a 25%","25% a 50%","50% a 75%","75% a 100%"], CF = ["#c0392b","#e67e22","#3498db","#27ae60"];
  const faixaDe = p => p == null ? null : FX[Math.min(3, Math.floor(p*4 + 1e-9))];
  const binG = a => Math.min(9, Math.floor(a.geral * 10));
  let alunos = [], disciplinas = [], turmas = [], nf = [];
  const st = {};

  const html = painel(
    sel("fTurma","Turma") + sel("fDisc","Disciplina") + sel("fFaixa","Faixa") + BUSCA,
    kpi("kAlunos","Alunos filtrados") + kpi("kMedia","Média na disciplina") + kpi("kGeral","Média calculada (todas)") + kpi("kTopo","Na faixa 75% a 100%"),
    fig("gDisc",'Média por disciplina <small>(clique para selecionar)</small>',"Média de acertos por disciplina") +
    fig("gFaixa",'Distribuição por faixa – <b id="tFaixa"></b> <small>(clique)</small>',"Alunos por faixa") +
    fig("gTurma",'Média por turma – <b id="tTurma"></b> <small>(clique)</small>',"Média por turma") +
    fig("gStack",'Faixas por turma – <b id="tStack"></b> <small>(clique)</small>',"Faixas por turma") +
    fig("gHeat",'Média por disciplina × turma <small>(clique numa barra)</small>',"Média por disciplina e turma","largo") +
    fig("gHist",'Distribuição da média calculada <small>(clique)</small>',"Histograma da média calculada"),
    th("codigo","Código") + th("nome","Nome") + th("turma","Turma") + th("disc","Acertos") + th("pct","%") + th("","Faixa") + th("geral","Média calc."));

  function ler(wb){
    const m = linhas(wb, "Alunos");
    const h = achaCab(m, "CODIGO");
    if (h < 0) throw new Error('cabeçalho "Código" não encontrado na aba Alunos');
    const cab = m[h], sup = h > 0 ? m[h-1] : [];
    const iCod = cab.findIndex(c => norm(c) === "CODIGO"), iNome = cab.findIndex(c => norm(c) === "NOME"),
          iTurma = cab.findIndex(c => norm(c) === "TURMA");
    // Cada disciplina ocupa 3 colunas: acertos | % | faixa
    disciplinas = []; let ultimo = "";
    for (let c = Math.max(iCod, iNome, iTurma) + 1; c < cab.length; c += 3){
      const nome = (sup[c] && String(sup[c]).trim()) || String(cab[c] ?? "").replace(/acertos/i,"").trim() || ultimo;
      if (!nome) continue; ultimo = nome; disciplinas.push({ nome, c });
    }
    alunos = m.slice(h+1).filter(r => r[iNome]).map(r => {
      const a = { codigo:r[iCod], nome:String(r[iNome]).trim(), turma:String(r[iTurma] ?? "").trim(), notas:{} };
      disciplinas.forEach(d => {
        let p = r[d.c+1];
        if (typeof p === "string") p = parseFloat(p.replace("%","").replace(",",".")) / (p.includes("%") ? 100 : 1);
        p = typeof p === "number" && !isNaN(p) ? p : null;
        a.notas[d.nome] = { acertos:r[d.c] ?? "–", pct:p, faixa:(r[d.c+2] && String(r[d.c+2]).trim()) || faixaDe(p) };
      });
      a.geral = media(Object.values(a.notas), n => n.pct);
      return a;
    });
    turmas = [...new Set(alunos.map(a => a.turma))].sort();
    nf = listaSimples(wb, "Não finalizaram");
  }

  function filtrar(ign = {}){
    const b = norm(st.busca);
    return alunos.filter(a =>
      (ign.turma || !st.turma || a.turma === st.turma) &&
      (ign.faixa || !st.faixa || a.notas[st.disc]?.faixa === st.faixa) &&
      (ign.geral || st.geralFx == null || (a.geral != null && binG(a) === st.geralFx)) &&
      (!b || norm(a.nome).includes(b) || String(a.codigo).includes(b)));
  }

  function graficos(){
    const tg = (k, v) => { st[k] = st[k] === v ? "" : v; atualizar(); };
    charts.disc = mk("gDisc", "bar", { indexAxis:"y", scales:{ x:EIXO_PCT },
      onClick:(e, el) => { if (el.length){ st.disc = disciplinas[el[0].index].nome; atualizar(); } } });
    charts.faixa = mk("gFaixa", "doughnut", { plugins:{ legend:{ position:"right" } },
      onClick:(e, el) => el.length && tg("faixa", FX[el[0].index]) });
    charts.faixa.data.labels = FX; charts.faixa.data.datasets[0].backgroundColor = CF;
    charts.turma = mk("gTurma", "bar", { scales:{ y:EIXO_PCT },
      onClick:(e, el) => el.length && tg("turma", turmas[el[0].index]) });
    charts.stack = mk("gStack", "bar", { plugins:{ legend:{ display:true } }, scales:{ x:{ stacked:true }, y:{ stacked:true, ...Y_AL } },
      onClick:(e, el) => { if (!el.length) return; st.turma = turmas[el[0].index]; st.faixa = FX[el[0].datasetIndex]; atualizar(); } });
    charts.stack.data.datasets = FX.map((f, i) => ({ label:f, data:[], backgroundColor:CF[i] }));
    charts.heat = mk("gHeat", "bar", { scales:{ y:EIXO_PCT },
      plugins:{ legend:{ display:true }, tooltip:{ callbacks:{ label:c => `${c.dataset.label}: ${pct(c.raw/100)}` } } },
      onClick:(e, el) => { if (!el.length) return; st.disc = disciplinas[el[0].index].nome; st.turma = turmas[el[0].datasetIndex]; atualizar(); } });
    charts.hist = mk("gHist", "bar", { scales:{ y:Y_AL },
      onClick:(e, el) => { if (el.length){ st.geralFx = st.geralFx === el[0].index ? null : el[0].index; atualizar(); } } });
    charts.hist.data.labels = [...Array(10)].map((_, i) => `${i*10}–${i*10+10}%`);
  }

  function atualizar(){
    $("fTurma").value = st.turma; $("fDisc").value = st.disc; $("fFaixa").value = st.faixa;
    const D = st.disc, lista = filtrar();
    ["tFaixa","tTurma","tStack"].forEach(id => $(id).textContent = D);

    charts.disc.data.labels = disciplinas.map(d => d.nome);
    charts.disc.data.datasets[0].data = disciplinas.map(d => (media(lista, a => a.notas[d.nome].pct) ?? 0) * 100);
    charts.disc.data.datasets[0].backgroundColor = disciplinas.map(d => d.nome === D ? "#1f3a68" : "#9fb3d1");

    const semFaixa = filtrar({ faixa:true });
    charts.faixa.data.datasets[0].data = FX.map(f => semFaixa.filter(a => a.notas[D].faixa === f).length);
    charts.faixa.data.datasets[0].offset = FX.map(f => f === st.faixa ? 20 : 0);

    const semTurma = filtrar({ turma:true });
    charts.turma.data.labels = turmas;
    charts.turma.data.datasets[0].data = turmas.map(t => (media(semTurma.filter(a => a.turma === t), a => a.notas[D].pct) ?? 0) * 100);
    charts.turma.data.datasets[0].backgroundColor = turmas.map(t => !st.turma || t === st.turma ? "#1f3a68" : "#c5d0e0");

    const livre = filtrar({ turma:true, faixa:true });
    charts.stack.data.labels = turmas;
    charts.stack.data.datasets.forEach((ds, i) => ds.data = turmas.map(t => livre.filter(a => a.turma === t && a.notas[D].faixa === FX[i]).length));

    charts.heat.data.labels = disciplinas.map(d => d.nome);
    charts.heat.data.datasets = turmas.map((t, i) => ({ label:t,
      data:disciplinas.map(d => (media(semTurma.filter(a => a.turma === t), a => a.notas[d.nome].pct) ?? 0) * 100),
      backgroundColor:PALETA[i % PALETA.length] + (!st.turma || st.turma === t ? "" : "55") }));

    const semGeral = filtrar({ geral:true });
    charts.hist.data.datasets[0].data = [...Array(10)].map((_, i) => semGeral.filter(a => a.geral != null && binG(a) === i).length);
    charts.hist.data.datasets[0].backgroundColor = [...Array(10)].map((_, i) => st.geralFx == null || st.geralFx === i ? "#1f3a68" : "#c5d0e0");
    Object.values(charts).forEach(c => c.update());

    $("kAlunos").textContent = lista.length;
    $("kMedia").textContent = pct(media(lista, a => a.notas[D].pct));
    $("kGeral").textContent = pct(media(lista, a => a.geral));
    $("kTopo").textContent = lista.filter(a => a.notas[D].faixa === FX[3]).length;
    chips([`Disciplina: ${D}`, st.turma && `Turma: ${st.turma}`, st.faixa && `Faixa: ${st.faixa}`,
      st.geralFx != null && `Média calc.: ${st.geralFx*10}–${st.geralFx*10+10}%`, st.busca && `Busca: "${st.busca}"`]);

    ordenar(lista, a => ({ disc:a.notas[D].pct, pct:a.notas[D].pct, geral:a.geral }[st.ord] ?? a[st.ord]), st);
    tabela(lista, a => { const n = a.notas[D], i = FX.indexOf(n.faixa);
      return `<tr><td>${a.codigo}</td><td>${a.nome}</td><td>${a.turma}</td><td>${n.acertos}</td>
        <td>${pct(n.pct)}</td><td class="f${i}">${n.faixa ?? "–"}</td><td>${pct(a.geral)}</td></tr>`; }, 7);
  }

  function iniciar(wb){
    ler(wb);
    Object.assign(st, { turma:"", disc:disciplinas[0].nome, faixa:"", busca:"", geralFx:null, ord:"nome", asc:true });
    opts("fTurma", turmas); opts("fDisc", disciplinas.map(d => d.nome), null); opts("fFaixa", FX);
    aviso("Não finalizaram", nf);
    liga(st, { fTurma:"turma", fDisc:"disc", fFaixa:"faixa", fBusca:"busca" }, atualizar);
    botaoLimpar(st, { turma:"", faixa:"", busca:"", geralFx:null }, atualizar);
    bindOrd(st, atualizar); graficos(); atualizar();
  }
  return { titulo:"Acertos por disciplina", detecta:wb => !!aba(wb, "Alunos"), html, iniciar };
})();

/* =================== Módulo 2: Questões (aba "Detalhe") =================== */
const Questoes = (() => {
  let R = [], questoes = [], discs = [], turmas = [], gab = {}, discQ = {};
  const st = {};

  const html = painel(
    sel("fTurma","Turma") + sel("fDisc","Disciplina") + sel("fQuest","Questão") + sel("fAlt","Marcou") + BUSCA,
    kpi("kAlunos","Alunos") + kpi("kMedia","Acerto médio") + kpi("kFacil","Questão com mais acertos") + kpi("kDificil","Questão com menos acertos"),
    fig("gQuest",'% de acerto por questão <small>(clique para selecionar a questão)</small>',"Percentual de acerto por questão","largo") +
    fig("gAlt",'Respostas marcadas – <b id="tAlt"></b> <small>(verde = gabarito; clique)</small>',"Distribuição das alternativas marcadas") +
    fig("gDisc",'% de acerto por disciplina <small>(clique)</small>',"Percentual de acerto por disciplina") +
    fig("gTurma",'% de acerto por turma <small>(clique)</small>',"Percentual de acerto por turma") +
    fig("gHist",'Distribuição do desempenho dos alunos <small>(clique)</small>',"Histograma do percentual de acerto por aluno"),
    th("codigo","Código") + th("nome","Nome") + th("turma","Turma") + th("ac","Acertos") + th("pct","%") + th("marcou","Marcou","thQ"));

  function ler(wb){
    const m = linhas(wb, "Detalhe");
    const h = achaCab(m, "QUESTAO", "MARCOU");
    if (h < 0) throw new Error("cabeçalho não encontrado na aba Detalhe");
    const idx = n => m[h].findIndex(c => norm(c) === n);
    const I = { q:idx("QUESTAO"), d:idx("DISCIPLINA"), g:idx("GABARITO"), r:idx("RESULTADO"),
                c:idx("CODIGO"), n:idx("NOME"), t:idx("TURMA"), m:idx("MARCOU") };
    R = m.slice(h+1).filter(r => r[I.q] && r[I.c] != null).map(r => ({
      q:String(r[I.q]).trim(), d:String(r[I.d]).trim(), g:String(r[I.g] ?? "").trim(),
      ok:norm(r[I.r]) === "ACERTOU", c:r[I.c], n:String(r[I.n]).trim(), t:String(r[I.t]).trim(),
      m:String(r[I.m] ?? "").trim() || "Em branco" }));
    questoes = [...new Set(R.map(x => x.q))].sort((a, b) => a.localeCompare(b, "pt-BR", { numeric:true }));
    discs = [...new Set(R.map(x => x.d))]; turmas = [...new Set(R.map(x => x.t))].sort();
    gab = {}; discQ = {}; R.forEach(x => { gab[x.q] = x.g; discQ[x.q] = x.d; });
  }

  // Map(código → aluno agregado) aplicando os filtros, exceto os ignorados
  function agrega(ign = {}){
    const b = norm(st.busca), map = new Map();
    R.forEach(x => {
      if (!ign.turma && st.turma && x.t !== st.turma) return;
      if (b && !norm(x.n).includes(b) && !String(x.c).includes(b)) return;
      if (!map.has(x.c)) map.set(x.c, { codigo:x.c, nome:x.n, turma:x.t, ac:0, tot:0, marc:{} });
      const a = map.get(x.c); a.marc[x.q] = x;
      if (!ign.disc && st.disc && x.d !== st.disc) return;
      a.tot++; if (x.ok) a.ac++;
    });
    for (const [k, a] of map){
      a.pct = a.tot ? a.ac / a.tot : null;
      const r = a.marc[st.q]; a.marcou = r ? r.m : "–"; a.okQ = r?.ok;
      if (!ign.alt && st.alt && a.marcou !== st.alt) map.delete(k);
      else if (!ign.bin && st.bin != null && Math.min(9, Math.floor(a.pct * 10)) !== st.bin) map.delete(k);
    }
    return map;
  }
  const taxa = l => l.length ? l.filter(x => x.ok).length / l.length : null;
  const resp = (S, f) => R.filter(x => S.has(x.c) && f(x));
  const cor = d => PALETA[discs.indexOf(d) % PALETA.length];

  function graficos(){
    const tg = (k, v) => { st[k] = st[k] === v ? "" : v; atualizar(); };
    charts.q = mk("gQuest", "bar", { scales:{ y:EIXO_PCT },
      plugins:{ legend:{ display:false }, tooltip:{ callbacks:{ afterLabel:c => `${discQ[c.label]} • Gabarito: ${gab[c.label]}` } } },
      onClick:(e, el) => { if (el.length){ st.q = charts.q.data.labels[el[0].index]; st.alt = ""; atualizar(); } } });
    charts.alt = mk("gAlt", "bar", { scales:{ y:Y_AL }, onClick:(e, el) => el.length && tg("alt", charts.alt.data.labels[el[0].index]) });
    charts.disc = mk("gDisc", "bar", { indexAxis:"y", scales:{ x:EIXO_PCT }, onClick:(e, el) => el.length && tg("disc", discs[el[0].index]) });
    charts.turma = mk("gTurma", "bar", { scales:{ y:EIXO_PCT }, onClick:(e, el) => el.length && tg("turma", turmas[el[0].index]) });
    charts.hist = mk("gHist", "bar", { scales:{ y:Y_AL },
      onClick:(e, el) => { if (el.length){ st.bin = st.bin === el[0].index ? null : el[0].index; atualizar(); } } });
    charts.hist.data.labels = [...Array(10)].map((_, i) => `${i*10}–${i*10+10}%`);
  }

  function atualizar(){
    const qs = questoes.filter(q => !st.disc || discQ[q] === st.disc);
    if (!qs.includes(st.q)) { st.q = qs[0]; st.alt = ""; }
    opts("fQuest", qs, null);
    const altsQ = [...new Set(R.filter(x => x.q === st.q).map(x => x.m))].sort();
    opts("fAlt", altsQ);
    $("fTurma").value = st.turma; $("fDisc").value = st.disc; $("fQuest").value = st.q; $("fAlt").value = st.alt;
    const S = agrega();

    const tq = qs.map(q => taxa(resp(S, x => x.q === q)));
    const dq = charts.q.data.datasets[0];
    charts.q.data.labels = qs;
    dq.data = tq.map(v => (v ?? 0) * 100);
    dq.backgroundColor = qs.map(q => cor(discQ[q]) + (q === st.q ? "" : "99"));
    dq.borderColor = qs.map(q => q === st.q ? "#000" : "transparent"); dq.borderWidth = 2;

    const rq = resp(agrega({ alt:true }), x => x.q === st.q);
    $("tAlt").textContent = `${st.q} (${discQ[st.q]}, gabarito ${gab[st.q]})`;
    charts.alt.data.labels = altsQ;
    charts.alt.data.datasets[0].data = altsQ.map(a => rq.filter(x => x.m === a).length);
    charts.alt.data.datasets[0].backgroundColor = altsQ.map(a => (a === gab[st.q] ? "#27ae60" : "#c0392b") + (!st.alt || st.alt === a ? "" : "55"));

    const SD = agrega({ disc:true, bin:true });
    charts.disc.data.labels = discs;
    charts.disc.data.datasets[0].data = discs.map(d => (taxa(resp(SD, x => x.d === d)) ?? 0) * 100);
    charts.disc.data.datasets[0].backgroundColor = discs.map(d => cor(d) + (!st.disc || st.disc === d ? "" : "44"));

    const ST = agrega({ turma:true });
    charts.turma.data.labels = turmas;
    charts.turma.data.datasets[0].data = turmas.map(t => (taxa(resp(ST, x => x.t === t && (!st.disc || x.d === st.disc))) ?? 0) * 100);
    charts.turma.data.datasets[0].backgroundColor = turmas.map(t => !st.turma || st.turma === t ? "#1f3a68" : "#c5d0e0");

    const SH = [...agrega({ bin:true }).values()].filter(a => a.pct != null);
    charts.hist.data.datasets[0].data = [...Array(10)].map((_, i) => SH.filter(a => Math.min(9, Math.floor(a.pct*10)) === i).length);
    charts.hist.data.datasets[0].backgroundColor = [...Array(10)].map((_, i) => st.bin == null || st.bin === i ? "#3498db" : "#c5d0e0");
    Object.values(charts).forEach(c => c.update());

    const lista = [...S.values()];
    const val = tq.map((v, i) => ({ q:qs[i], v })).filter(o => o.v != null).sort((a, b) => b.v - a.v);
    $("kAlunos").textContent = lista.length;
    $("kMedia").textContent = pct(taxa(resp(S, x => !st.disc || x.d === st.disc)));
    $("kFacil").textContent = val.length ? `${val[0].q} (${pct(val[0].v)})` : "–";
    $("kDificil").textContent = val.length ? `${val.at(-1).q} (${pct(val.at(-1).v)})` : "–";
    chips([st.turma && `Turma: ${st.turma}`, st.disc && `Disciplina: ${st.disc}`, `Questão: ${st.q}`, st.alt && `Marcou: ${st.alt}`,
      st.bin != null && `Desempenho: ${st.bin*10}–${st.bin*10+10}%`, st.busca && `Busca: "${st.busca}"`]);

    $("thQ").textContent = `Marcou em ${st.q}`;
    ordenar(lista, a => a[st.ord], st);
    tabela(lista, a => `<tr><td>${a.codigo}</td><td>${a.nome}</td><td>${a.turma}</td>
      <td>${a.ac}/${a.tot}</td><td>${pct(a.pct)}</td>
      <td class="${a.okQ ? "ok" : "no"}">${a.marcou} ${a.okQ ? "✔" : "✘"}</td></tr>`, 6);
  }

  function iniciar(wb){
    ler(wb);
    Object.assign(st, { turma:"", disc:"", q:questoes[0], alt:"", busca:"", bin:null, ord:"nome", asc:true });
    opts("fTurma", turmas); opts("fDisc", discs);
    liga(st, { fTurma:"turma", fDisc:"disc", fQuest:"q", fAlt:"alt", fBusca:"busca" }, atualizar, k => { if (k === "q") st.alt = ""; });
    botaoLimpar(st, { turma:"", disc:"", alt:"", busca:"", bin:null }, atualizar);
    bindOrd(st, atualizar); graficos(); atualizar();
  }
  return { titulo:"Análise de Questões", detecta:wb => !!aba(wb, "Detalhe"), html, iniciar };
})();

/* =================== Módulo 3: Notas (aba "Notas") =================== */
const Notas = (() => {
  const MAX_DISC = 10; // pontuação máxima suposta por disciplina (não informada na planilha)
  let alunos = [], discs = [], turmas = [], faltosos = [], bins = [];
  const st = {};

  const html = painel(
    sel("fTurma","Turma") + sel("fDisc","Disciplina") + sel("fNota","Nota na disciplina") +
    `<label>Total mínimo <input id="fMin" type="number" min="0" step="2" placeholder="ex.: 40"></label>` + BUSCA,
    kpi("kAlunos","Alunos") + kpi("kTotal","Média do total") + kpi("kDisc","Média na disciplina") + kpi("kMax","Maior total") + kpi("kMin","Menor total"),
    fig("gDisc",'Média por disciplina (pontos) <small>(clique)</small>',"Média de pontos por disciplina") +
    fig("gNota",'Distribuição das notas – <b id="tNota"></b> <small>(clique)</small>',"Quantidade de alunos por nota") +
    fig("gTurma",'Média do total por turma <small>(clique)</small>',"Média do total por turma") +
    fig("gHist",'Distribuição do total <small>(faixas de 10 pts; clique)</small>',"Histograma do total") +
    fig("gRadar",'Perfil por turma – média em cada disciplina <small>(clique num ponto)</small>',"Radar das médias por disciplina e turma","largo"),
    "");

  function ler(wb){
    const m = linhas(wb, "Notas");
    const h = achaCab(m, "CODIGO");
    if (h < 0) throw new Error('cabeçalho "CÓDIGO" não encontrado na aba Notas');
    const cab = m[h].map(c => String(c ?? "").trim());
    const ix = n => cab.findIndex(c => norm(c) === n);
    const iC = ix("CODIGO"), iN = ix("NOME"), iT = ix("TURMA"), iTot = ix("TOTAL");
    if (iN < 0 || iT < 0) throw new Error('colunas "NOME" e/ou "TURMA" não encontradas na aba Notas');
    const iDs = cab.map((c, i) => i).filter(i => i > iT && (iTot < 0 || i < iTot) && cab[i]); // colunas entre TURMA e TOTAL
    discs = iDs.map(i => cab[i]);
    // CORREÇÃO: código, notas e total podem vir como texto numérico ("6101", "8") — usa num()
    alunos = m.slice(h+1).filter(r => r[iN] && num(r[iC]) != null).map(r => {
      const notas = {}; iDs.forEach((i, k) => notas[discs[k]] = num(r[i]));
      const soma = Object.values(notas).reduce((s, v) => s + (v ?? 0), 0);
      const tot = iTot >= 0 ? num(r[iTot]) : null;
      return { codigo:num(r[iC]), nome:String(r[iN]).trim(), turma:String(r[iT] ?? "").trim(), notas,
               total:tot ?? soma };
    });
    if (!alunos.length) throw new Error("nenhum aluno encontrado na aba Notas");
    turmas = [...new Set(alunos.map(a => a.turma))].sort();
    bins = [...new Set(alunos.map(a => Math.floor(a.total / 10)))].sort((a, b) => a - b);
    faltosos = listaSimples(wb, "Faltosos");
  }

  function filtrar(ign = {}){
    const b = norm(st.busca), mn = st.min === "" ? null : +st.min;
    return alunos.filter(a =>
      (ign.turma || !st.turma || a.turma === st.turma) &&
      (ign.nota || st.nota === "" || a.notas[st.disc] === +st.nota) &&
      (ign.bin || st.bin == null || Math.floor(a.total / 10) === st.bin) &&
      (mn == null || a.total >= mn) &&
      (!b || norm(a.nome).includes(b) || String(a.codigo).includes(b)));
  }

  function graficos(){
    const yPts = { min:0, max:MAX_DISC, title:{ display:true, text:"Pontos" } };
    const tg = (k, v) => { st[k] = st[k] === v ? "" : v; atualizar(); };
    charts.disc = mk("gDisc", "bar", { scales:{ y:yPts },
      onClick:(e, el) => { if (el.length){ st.disc = discs[el[0].index]; st.nota = ""; atualizar(); } } });
    charts.nota = mk("gNota", "bar", { scales:{ y:Y_AL, x:{ title:{ display:true, text:"Nota" } } },
      onClick:(e, el) => el.length && tg("nota", String(charts.nota.data.labels[el[0].index])) });
    charts.turma = mk("gTurma", "bar", { scales:{ y:{ min:0, title:{ display:true, text:"Pontos" } } },
      onClick:(e, el) => el.length && tg("turma", turmas[el[0].index]) });
    charts.hist = mk("gHist", "bar", { scales:{ y:Y_AL },
      onClick:(e, el) => { if (el.length){ const b = bins[el[0].index]; st.bin = st.bin === b ? null : b; atualizar(); } } });
    charts.radar = mk("gRadar", "radar", { plugins:{ legend:{ display:true } }, scales:{ r:{ min:0, max:MAX_DISC } },
      onClick:(e, el) => { if (!el.length) return;
        st.turma = turmas[el[0].datasetIndex]; st.disc = discs[el[0].index]; st.nota = ""; atualizar(); } });
  }

  function atualizar(){
    const D = st.disc;
    const notasPos = [...new Set(alunos.map(a => a.notas[D]).filter(v => v != null))].sort((a, b) => a - b);
    opts("fNota", notasPos);
    $("fTurma").value = st.turma; $("fDisc").value = D; $("fNota").value = st.nota;
    const lista = filtrar();

    charts.disc.data.labels = discs;
    charts.disc.data.datasets[0].data = discs.map(d => media(lista, a => a.notas[d]) ?? 0);
    charts.disc.data.datasets[0].backgroundColor = discs.map(d => d === D ? "#1f3a68" : "#9fb3d1");

    const sn = filtrar({ nota:true });
    $("tNota").textContent = D;
    charts.nota.data.labels = notasPos;
    charts.nota.data.datasets[0].data = notasPos.map(n => sn.filter(a => a.notas[D] === n).length);
    charts.nota.data.datasets[0].backgroundColor = notasPos.map(n => st.nota === "" || +st.nota === n ? "#3498db" : "#c5d0e0");

    const stT = filtrar({ turma:true });
    charts.turma.data.labels = turmas;
    charts.turma.data.datasets[0].data = turmas.map(t => media(stT.filter(a => a.turma === t), a => a.total) ?? 0);
    charts.turma.data.datasets[0].backgroundColor = turmas.map(t => !st.turma || t === st.turma ? "#1f3a68" : "#c5d0e0");

    const sb = filtrar({ bin:true });
    charts.hist.data.labels = bins.map(b => `${b*10}–${b*10+9}`);
    charts.hist.data.datasets[0].data = bins.map(b => sb.filter(a => Math.floor(a.total / 10) === b).length);
    charts.hist.data.datasets[0].backgroundColor = bins.map(b => st.bin == null || st.bin === b ? "#27ae60" : "#c5d0e0");

    charts.radar.data.labels = discs;
    charts.radar.data.datasets = turmas.map((t, i) => {
      const c = PALETA[i % PALETA.length], ativo = !st.turma || st.turma === t;
      return { label:t, data:discs.map(d => media(stT.filter(a => a.turma === t), a => a.notas[d]) ?? 0),
        borderColor:c + (ativo ? "" : "44"), backgroundColor:c + (ativo ? "22" : "08"), pointBackgroundColor:c, borderWidth:ativo ? 2 : 1 };
    });
    Object.values(charts).forEach(c => c.update());

    const tots = lista.map(a => a.total);
    $("kAlunos").textContent = lista.length;
    $("kTotal").textContent = fmt(media(lista, a => a.total));
    $("kDisc").textContent = fmt(media(lista, a => a.notas[D]));
    $("kMax").textContent = tots.length ? Math.max(...tots) : "–";
    $("kMin").textContent = tots.length ? Math.min(...tots) : "–";
    chips([st.turma && `Turma: ${st.turma}`, `Disciplina: ${D}`, st.nota !== "" && `Nota em ${D}: ${st.nota}`,
      st.bin != null && `Total: ${st.bin*10}–${st.bin*10+9}`, st.min !== "" && `Total ≥ ${st.min}`, st.busca && `Busca: "${st.busca}"`]);

    // Cabeçalho dinâmico (todas as disciplinas; coluna selecionada destacada)
    const cols = [["codigo","Código"],["nome","Nome"],["turma","Turma"], ...discs.map(d => [d, d]), ["total","Total"]];
    $("cab").innerHTML = cols.map(([k, l]) =>
      `<th scope="col" data-k="${k}" class="${k === D ? "sel" : ""}">${l}${st.ord === k ? (st.asc ? " ▲" : " ▼") : ""}</th>`).join("");
    bindOrd(st, atualizar);
    ordenar(lista, a => discs.includes(st.ord) ? a.notas[st.ord] : a[st.ord], st);
    tabela(lista, a => `<tr><td>${a.codigo}</td><td>${a.nome}</td><td>${a.turma}</td>` +
      discs.map(d => `<td class="${d === D ? "sel" : ""}">${a.notas[d] ?? "–"}</td>`).join("") + `<td><b>${a.total}</b></td></tr>`, cols.length);
  }

  function iniciar(wb){
    ler(wb);
    Object.assign(st, { turma:"", disc:discs[0], nota:"", min:"", busca:"", bin:null, ord:"nome", asc:true });
    opts("fTurma", turmas); opts("fDisc", discs, null);
    aviso("Faltosos", faltosos);
    liga(st, { fTurma:"turma", fDisc:"disc", fNota:"nota", fMin:"min", fBusca:"busca" }, atualizar, k => { if (k === "disc") st.nota = ""; });
    botaoLimpar(st, { turma:"", nota:"", min:"", busca:"", bin:null }, atualizar);
    graficos(); atualizar();
  }
  return { titulo:"Notas por disciplina", detecta:wb => !!aba(wb, "Notas"), html, iniciar };
})();

/* =================== Carregamento e detecção automática =================== */
const MODULOS = [Questoes, Notas, Acertos];

$("arquivo").addEventListener("change", e => {
  const f = e.target.files[0]; if (!f) return;
  const r = new FileReader();
  r.onload = ev => {
    try {
      const wb = XLSX.read(ev.target.result, { type:"array" });
      const mod = MODULOS.find(m => m.detecta(wb));
      if (!mod) throw new Error("formato não reconhecido. A planilha deve ter uma aba chamada Alunos, Detalhe ou Notas.");
      Object.values(charts).forEach(c => c.destroy()); charts = {};
      $("app").innerHTML = mod.html;
      $("titulo").textContent = `${mod.titulo} – 3º Anos`;
      $("nomeArq").textContent = f.name;
      mod.iniciar(wb);
    } catch (err) {
      alert("Não foi possível ler a planilha: " + err.message);
    }
  };
  r.readAsArrayBuffer(f);
  e.target.value = ""; // permite recarregar o mesmo arquivo
});
