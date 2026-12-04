/* Comparativo Trimestres - telas espelho dos menus Resultados e Performance, com o TRIMESTRE no lugar do mes.
 * Cada trimestre soma os meses dele. Usa os filtros da barra global (Cliente, Regiao, Tipo, UF, Ano, Cotacao);
 * Trimestre e Mes da barra nao se aplicam aqui (a ideia e comparar os trimestres entre si).
 * Script classico carregado depois do script principal do index.html: usa charts, COLORS, DL_*, destroyChart,
 * fmtR, classifyDest, _normalizaDest e as listas window.triRowsFat / window.triRowsPerf (preenchidas em applyFilters).
 */
(function () {
  'use strict';

  const ABAS = ['tri-totais', 'tri-totais-cx', 'tri-performance', 'tri-perf-dest', 'tri-resumo-dest', 'tri-barra-perf'];
  const MN = { '01': 'Jan', '02': 'Fev', '03': 'Mar', '04': 'Abr', '05': 'Mai', '06': 'Jun', '07': 'Jul', '08': 'Ago', '09': 'Set', '10': 'Out', '11': 'Nov', '12': 'Dez' };
  const COR_TRI = ['#2563a8', '#0284c7', '#7c3aed', '#ea580c', '#0d9488', '#be185d', '#ca8a04', '#64748b'];
  const REGIOES = ['Sudeste', 'Sul', 'Nordeste', 'Centro-Oeste', 'Norte', 'Outros'];

  // ---------- utilidades ----------
  const soma = (rows, f) => rows.reduce((a, r) => a + (+r[f] || 0), 0);
  const fInt = n => Math.round(n || 0).toLocaleString('pt-BR');
  const fRS = n => 'R$ ' + (n || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const fPct = n => (n || 0).toFixed(1) + '%';
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const mm = m => String(m || '').slice(5, 7);
  const triKey = m => { const x = parseInt(mm(m), 10); return x >= 1 && x <= 12 ? String(m).slice(0, 4) + '-T' + Math.ceil(x / 3) : ''; };
  const triNome = k => k.slice(6) + 'º Tri/' + k.slice(0, 4);
  const $ = id => document.getElementById(id);

  function dadosFat() { return window.triRowsFat || (typeof allRows !== 'undefined' ? allRows : []); }
  function dadosPerfTodos() { return window.triRowsPerf || (typeof allRows !== 'undefined' ? allRows : []); }
  function dadosPerf() { return dadosPerfTodos().filter(r => r.STATUS === 'NO PRAZO' || r.STATUS === 'EM ATRASO'); }

  // agrupa por trimestre usando o campo de mes (MES = emissao | MES_PREV = previsao de entrega)
  function agrupar(rows, campo) {
    const por = {}, meses = {};
    rows.forEach(r => {
      const k = triKey(r[campo]); if (!k) return;
      (por[k] = por[k] || []).push(r);
      (meses[k] = meses[k] || new Set()).add(r[campo]);
    });
    const keys = Object.keys(por).sort();
    // trimestre incompleto: tem menos de 3 meses com dados OU e o trimestre de hoje (ainda em andamento)
    const hojeKey = triKey(new Date().toISOString().slice(0, 7));
    const parcial = k => meses[k].size < 3 || k === hojeKey;
    const rot = k => triNome(k) + (parcial(k) ? '*' : '');
    const mesesTxt = k => {
      const l = [...meses[k]].sort().map(m => MN[mm(m)] || mm(m));
      return l.join(', ') + (k === hojeKey ? ' (em andamento)' : meses[k].size < 3 ? ' (' + l.length + ' de 3)' : '');
    };
    return { keys, por, meses, parcial, rot, mesesTxt, labels: keys.map(rot), temParcial: keys.some(parcial) };
  }

  const delta = (cur, prev, inverso) => {
    if (!prev) return '<span style="color:#94a3b8">—</span>';
    const p = (cur - prev) / prev * 100, bom = inverso ? p <= 0 : p >= 0;
    return '<span class="' + (bom ? 'exp-diff-pos' : 'exp-diff-neg') + '">' + (p >= 0 ? '▲ ' : '▼ ') + Math.abs(p).toFixed(1) + '%</span>';
  };
  const deltaPP = (cur, prev) => {
    if (prev == null) return '<span style="color:#94a3b8">—</span>';
    const d = cur - prev;
    return '<span class="' + (d >= 0 ? 'exp-diff-pos' : 'exp-diff-neg') + '">' + (d >= 0 ? '▲ ' : '▼ ') + Math.abs(d).toFixed(1) + ' p.p.</span>';
  };
  const badgeEf = e => '<span class="' + (e >= 95 ? 'badge-ok' : e >= 80 ? 'badge-transit' : 'badge-late') + '">' + e.toFixed(1) + '%</span>';
  const th = cols => '<thead><tr>' + cols.map(c => '<th>' + c + '</th>').join('') + '</tr></thead>';
  const tag = t => '<span class="tag-filtro">(' + t + ')</span>';
  const kpi = (cls, rot, tg, id, sub, subId) =>
    '<div class="kpi ' + cls + '"><label>' + rot + ' ' + tag(tg) + '</label><div class="value" id="' + id + '">-</div><div class="sub"' + (subId ? ' id="' + subId + '"' : '') + '>' + (sub || '-') + '</div></div>';
  const chart = (titulo, tg, canvas, alt) =>
    '<div class="chart-card"><h3>' + titulo + ' ' + tag(tg) + '</h3><canvas id="' + canvas + '"' + (alt ? ' style="max-height:' + alt + 'px"' : '') + '></canvas></div>';
  const NOTA = '<p style="font-size:.78rem;color:#64748b;margin:0 0 14px">Cada trimestre soma os meses dele. Valem os filtros Cliente, Região, Tipo, UF, Ano e Cotação da barra acima; Trimestre e Mês não se aplicam aqui.<span class="tri-parcial-nota"></span></p>';

  function graf(id, canvas, cfg) { destroyChart(id); charts[id] = new Chart($(canvas), cfg); }
  function notaParcial(el, g) {
    const s = el.querySelector('.tri-parcial-nota');
    if (s) s.innerHTML = g && g.temParcial ? ' <b>*</b> = trimestre incompleto ou em andamento (ainda não fechou todos os meses).' : '';
  }
  const semDados = el => { el.querySelectorAll('.value').forEach(v => v.textContent = '-'); };

  // ---------- 1) TOTAIS ----------
  function esqTotais() {
    return NOTA +
      '<div class="kpi-row">' +
      kpi('', 'Total Volumes', 'Emissão', 'tri-kpi-vol', 'caixas transportadas', 'tri-kpi-vol-sub') +
      kpi('', 'Frete Total', 'Emissão', 'tri-kpi-frete', 'R$ acumulado') +
      kpi('', 'Valor Mercadoria', 'Emissão', 'tri-kpi-nf', 'R$ NF total') +
      kpi('', '% Frete / NF', 'Emissão', 'tri-kpi-pct', 'custo relativo') +
      '</div>' +
      '<div class="table-card" style="margin-bottom:16px"><h3>Comparativo por Trimestre ' + tag('Emissão') + '</h3><div style="overflow-x:auto"><table>' +
      th(['Trimestre', 'Meses', 'Volumes', 'Δ Vol.', 'Frete Total', 'Δ Frete', 'Valor Mercadoria', '% Frete / NF', 'Δ %']) +
      '<tbody id="tri-tb-totais"></tbody></table></div></div>' +
      '<div class="charts-grid">' + chart('Volumes por Trimestre', 'Emissão', 'tri-c-vol') + chart('Frete Total por Trimestre (R$ mil)', 'Emissão', 'tri-c-frete') + '</div>' +
      '<div class="charts-grid">' + chart('% Frete / Valor NF por Trimestre', 'Emissão', 'tri-c-pct') + chart('Volumes por UF Destino (Top 10) por Trimestre', 'Emissão', 'tri-c-uf') + '</div>' +
      '<div class="charts-grid">' + chart('Volumes por Região por Trimestre', 'Prev. Entrega', 'tri-c-reg') + chart('Performance Geral por Trimestre', 'Prev. Entrega', 'tri-c-perfgeral') + '</div>';
  }
  function rTotais(el) {
    const rows = dadosFat(), g = agrupar(rows, 'MES');
    const vol = soma(rows, 'VOLUMES'), frete = soma(rows, 'FRETE TOTAL'), nf = soma(rows, 'NF VALOR');
    $('tri-kpi-vol').textContent = fInt(vol);
    $('tri-kpi-vol-sub').textContent = 'caixas · soma de ' + g.keys.length + ' trimestre(s)';
    $('tri-kpi-frete').textContent = fRS(frete);
    $('tri-kpi-nf').textContent = fRS(nf);
    $('tri-kpi-pct').textContent = (nf > 0 ? frete / nf * 100 : 0).toFixed(2) + '%';
    notaParcial(el, g);

    const V = g.keys.map(k => soma(g.por[k], 'VOLUMES')), F = g.keys.map(k => soma(g.por[k], 'FRETE TOTAL')), N = g.keys.map(k => soma(g.por[k], 'NF VALOR'));
    const P = F.map((f, i) => N[i] > 0 ? f / N[i] * 100 : 0);
    let h = '';
    g.keys.forEach((k, i) => {
      h += '<tr><td><b>' + g.rot(k) + '</b></td><td>' + g.mesesTxt(k) + '</td><td>' + fInt(V[i]) + '</td><td>' + (i ? delta(V[i], V[i - 1]) : '—') +
        '</td><td>' + fRS(F[i]) + '</td><td>' + (i ? delta(F[i], F[i - 1]) : '—') + '</td><td>' + fRS(N[i]) + '</td><td>' + P[i].toFixed(2) + '%</td><td>' + (i ? deltaPP(P[i], P[i - 1]) : '—') + '</td></tr>';
    });
    h += '<tr style="font-weight:700;background:#f8fafc"><td>TOTAL</td><td>' + g.keys.length + ' trimestre(s)</td><td>' + fInt(vol) + '</td><td></td><td>' + fRS(frete) + '</td><td></td><td>' + fRS(nf) + '</td><td>' + (nf > 0 ? frete / nf * 100 : 0).toFixed(2) + '%</td><td></td></tr>';
    $('tri-tb-totais').innerHTML = h;

    const cor = g.keys.map((k, i) => COR_TRI[i % COR_TRI.length]);
    graf('tri-vol', 'tri-c-vol', { type: 'bar', data: { labels: g.labels, datasets: [{ label: 'Volumes', data: V, backgroundColor: cor, borderRadius: 6 }] },
      options: { responsive: true, plugins: { legend: { display: false }, datalabels: DL_BAR }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => v.toLocaleString('pt-BR') } }, x: { grid: { display: false } } } } });
    graf('tri-frete', 'tri-c-frete', { type: 'bar', data: { labels: g.labels, datasets: [{ label: 'Frete (R$ mil)', data: F.map(v => +(v / 1000).toFixed(0)), backgroundColor: cor, borderRadius: 6 }] },
      options: { responsive: true, plugins: { legend: { display: false }, datalabels: { ...DL_BAR, formatter: v => v > 0 ? 'R$' + v.toLocaleString('pt-BR') + 'K' : '' } }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => 'R$' + v + 'K' } }, x: { grid: { display: false } } } } });
    graf('tri-pct', 'tri-c-pct', { type: 'bar', data: { labels: g.labels, datasets: [{ label: '% Frete / NF', data: P.map(v => +v.toFixed(2)), backgroundColor: COLORS.purple, borderRadius: 6 }] },
      options: { responsive: true, plugins: { legend: { display: false }, datalabels: DL_PCT_BAR }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => v + '%' } }, x: { grid: { display: false } } } } });

    // UF Top 10 (volume total no periodo), uma serie por trimestre
    const ufTot = {}; rows.forEach(r => { const u = r.EFF_UF || '?'; ufTot[u] = (ufTot[u] || 0) + (+r.VOLUMES || 0); });
    const ufs = Object.entries(ufTot).sort((a, b) => b[1] - a[1]).slice(0, 10).map(x => x[0]);
    graf('tri-uf', 'tri-c-uf', { type: 'bar',
      data: { labels: ufs, datasets: g.keys.map((k, i) => ({ label: g.rot(k), data: ufs.map(u => g.por[k].filter(r => (r.EFF_UF || '?') === u).reduce((a, r) => a + (+r.VOLUMES || 0), 0)), backgroundColor: COR_TRI[i % COR_TRI.length], borderRadius: 3 })) },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: { display: false } }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => v.toLocaleString('pt-BR') } }, x: { grid: { display: false } } } } });

    // Regiao (base: previsao de entrega)
    const gp = agrupar(dadosPerfTodos(), 'MES_PREV');
    const regs = REGIOES.filter(rg => dadosPerfTodos().some(r => r.REGIAO === rg));
    graf('tri-reg', 'tri-c-reg', { type: 'bar',
      data: { labels: regs, datasets: gp.keys.map((k, i) => ({ label: gp.rot(k), data: regs.map(rg => gp.por[k].filter(r => r.REGIAO === rg).reduce((a, r) => a + (+r.VOLUMES || 0), 0)), backgroundColor: COR_TRI[i % COR_TRI.length], borderRadius: 3 })) },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: { display: false } }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => v.toLocaleString('pt-BR') } }, x: { grid: { display: false } } } } });

    // Performance geral por trimestre (% no prazo)
    const gb = agrupar(dadosPerf(), 'MES_PREV');
    const ef = gb.keys.map(k => { const t = gb.por[k].length || 1; return +(gb.por[k].filter(r => r.STATUS === 'NO PRAZO').length / t * 100).toFixed(1); });
    graf('tri-perfgeral', 'tri-c-perfgeral', { type: 'bar',
      data: { labels: gb.labels, datasets: [{ label: '% No Prazo', data: ef, backgroundColor: ef.map(v => v >= 95 ? COLORS.green : v >= 80 ? COLORS.orange : COLORS.accent), borderRadius: 6 }] },
      options: { responsive: true, plugins: { legend: { display: false }, datalabels: DL_PCT_BAR }, scales: { y: { min: 0, max: 100, grid: { color: '#f1f5f9' }, ticks: { callback: v => v + '%' } }, x: { grid: { display: false } } } } });
  }

  // ---------- 2) TOTAIS POR CX ----------
  function esqTotaisCx() {
    return NOTA +
      '<div class="kpi-row">' +
      kpi('', 'Frete Médio / Volume', 'Emissão', 'tri-kpi-cx-frete', 'R$ por caixa') +
      kpi('', 'Pedágio / Volume', 'Emissão', 'tri-kpi-cx-ped', 'R$ por caixa') +
      kpi('', 'ICMS / Volume', 'Emissão', 'tri-kpi-cx-icms', 'R$ por caixa') +
      '</div>' +
      '<div class="table-card" style="margin-bottom:16px"><h3>Custo por Caixa por Trimestre ' + tag('Emissão') + '</h3><div style="overflow-x:auto"><table>' +
      th(['Trimestre', 'Meses', 'Volumes', 'Frete Base / cx', 'Pedágio / cx', 'ICMS / cx', 'Frete Total / cx', 'Δ Frete Total / cx']) +
      '<tbody id="tri-tb-cx"></tbody></table></div></div>' +
      '<div class="charts-grid">' + chart('Composição do Frete por Caixa (por Trimestre)', 'Emissão', 'tri-c-comp') + chart('Volumes por Trimestre', 'Emissão', 'tri-c-vol2') + '</div>';
  }
  function rTotaisCx(el) {
    const rows = dadosFat(), g = agrupar(rows, 'MES');
    const tv = soma(rows, 'VOLUMES') || 1;
    $('tri-kpi-cx-frete').textContent = fRS(soma(rows, 'FRETE TOTAL') / tv);
    $('tri-kpi-cx-ped').textContent = fRS(soma(rows, 'TX. PEDAGIO') / tv);
    $('tri-kpi-cx-icms').textContent = fRS(soma(rows, 'VALOR ICMS') / tv);
    notaParcial(el, g);
    const calc = k => {
      const R = g.por[k], v = soma(R, 'VOLUMES') || 1, ft = soma(R, 'FRETE TOTAL'), pd = soma(R, 'TX. PEDAGIO'), ic = soma(R, 'VALOR ICMS');
      return { vol: soma(R, 'VOLUMES'), base: (ft - pd - ic) / v, ped: pd / v, icms: ic / v, tot: ft / v };
    };
    const D = g.keys.map(calc);
    let h = '';
    g.keys.forEach((k, i) => {
      h += '<tr><td><b>' + g.rot(k) + '</b></td><td>' + g.mesesTxt(k) + '</td><td>' + fInt(D[i].vol) + '</td><td>' + fRS(D[i].base) + '</td><td>' + fRS(D[i].ped) + '</td><td>' + fRS(D[i].icms) + '</td><td><b>' + fRS(D[i].tot) + '</b></td><td>' + (i ? delta(D[i].tot, D[i - 1].tot, true) : '—') + '</td></tr>';
    });
    $('tri-tb-cx').innerHTML = h;
    graf('tri-comp', 'tri-c-comp', { type: 'bar',
      data: { labels: g.labels, datasets: [
        { label: 'Frete Base', data: D.map(d => +d.base.toFixed(2)), backgroundColor: COLORS.light, borderRadius: 4 },
        { label: 'Pedágio', data: D.map(d => +d.ped.toFixed(2)), backgroundColor: COLORS.orange, borderRadius: 4 },
        { label: 'ICMS', data: D.map(d => +d.icms.toFixed(2)), backgroundColor: COLORS.purple, borderRadius: 4 }] },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: { ...DL_BAR_STACKED, formatter: v => v > 0 ? 'R$' + v.toFixed(1) : '', display: ctx => ctx.dataset.data[ctx.dataIndex] >= 0.5 } },
        scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, grid: { color: '#f1f5f9' }, ticks: { callback: v => 'R$' + v.toFixed(1) } } } } });
    graf('tri-vol2', 'tri-c-vol2', { type: 'bar', data: { labels: g.labels, datasets: [{ label: 'Volumes', data: D.map(d => d.vol), backgroundColor: g.keys.map((k, i) => COR_TRI[i % COR_TRI.length]), borderRadius: 6 }] },
      options: { responsive: true, plugins: { legend: { display: false }, datalabels: DL_BAR }, scales: { y: { grid: { color: '#f1f5f9' }, ticks: { callback: v => v.toLocaleString('pt-BR') } }, x: { grid: { display: false } } } } });
  }

  // ---------- 3) PERFORMANCE ----------
  function esqPerformance() {
    return NOTA +
      '<div class="kpi-row">' +
      kpi('green', 'No Prazo', 'Prev. Entrega', 'tri-kpi-p-ok', '-', 'tri-kpi-p-ok-pct') +
      kpi('orange', 'Em Atraso', 'Prev. Entrega', 'tri-kpi-p-late', '-', 'tri-kpi-p-late-pct') +
      kpi('', 'Total Entregues', 'Prev. Entrega', 'tri-kpi-p-total', 'com baixa efetiva') +
      kpi('green', 'Eficiência', 'Prev. Entrega', 'tri-kpi-p-efic', 'Meta: 95%') +
      '</div>' +
      '<p style="font-size:.78rem;color:#64748b;margin:-8px 0 16px">Considera apenas entregas com data de entrega preenchida. Entregas em aberto ficam em <b>🚚 Em Trânsito</b>.</p>' +
      '<div class="chart-card" style="margin-bottom:16px"><h3>Performance por Trimestre — Contagem por Status ' + tag('Prev. Entrega') + '</h3><canvas id="tri-c-perf" style="max-height:260px"></canvas></div>' +
      '<div class="table-card"><h3>Performance por Trimestre e Status ' + tag('Prev. Entrega') + '</h3><div style="overflow-x:auto"><table>' +
      th(['Trimestre', 'Meses', 'Total', 'No Prazo', '%', 'Em Atraso', '%', 'Eficiência', 'Δ Eficiência']) + '<tbody id="tri-tb-perf"></tbody></table></div></div>';
  }
  function rPerformance(el) {
    const rows = dadosPerf(), g = agrupar(rows, 'MES_PREV');
    const ok = rows.filter(r => r.STATUS === 'NO PRAZO').length, late = rows.length - ok, tot = rows.length || 1;
    $('tri-kpi-p-ok').textContent = fInt(ok); $('tri-kpi-p-ok-pct').textContent = fPct(ok / tot * 100) + ' do total';
    $('tri-kpi-p-late').textContent = fInt(late); $('tri-kpi-p-late-pct').textContent = fPct(late / tot * 100) + ' do total';
    $('tri-kpi-p-total').textContent = fInt(rows.length); $('tri-kpi-p-efic').textContent = (ok / tot * 100).toFixed(1) + '%';
    notaParcial(el, g);
    const O = g.keys.map(k => g.por[k].filter(r => r.STATUS === 'NO PRAZO').length), L = g.keys.map((k, i) => g.por[k].length - O[i]);
    let h = '', efPrev = null;
    g.keys.forEach((k, i) => {
      const t = O[i] + L[i] || 1, e = O[i] / t * 100;
      h += '<tr><td><b>' + g.rot(k) + '</b></td><td>' + g.mesesTxt(k) + '</td><td>' + fInt(t) + '</td><td>' + fInt(O[i]) + '</td><td>' + fPct(O[i] / t * 100) + '</td><td>' + fInt(L[i]) + '</td><td>' + fPct(L[i] / t * 100) +
        '</td><td>' + badgeEf(e) + '</td><td>' + (efPrev == null ? '—' : deltaPP(e, efPrev)) + '</td></tr>';
      efPrev = e;
    });
    h += '<tr style="font-weight:700;background:#f8fafc"><td>TOTAL</td><td>' + g.keys.length + ' trimestre(s)</td><td>' + fInt(rows.length) + '</td><td>' + fInt(ok) + '</td><td>' + fPct(ok / tot * 100) + '</td><td>' + fInt(late) + '</td><td>' + fPct(late / tot * 100) + '</td><td>' + badgeEf(ok / tot * 100) + '</td><td></td></tr>';
    $('tri-tb-perf').innerHTML = h;
    graf('tri-perf', 'tri-c-perf', { type: 'bar', data: { labels: g.labels, datasets: [{ label: 'No Prazo', data: O, backgroundColor: COLORS.green, borderRadius: 4 }, { label: 'Em Atraso', data: L, backgroundColor: COLORS.accent, borderRadius: 4 }] },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: DL_BAR_STACKED }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, grid: { color: '#f1f5f9' } } } } });
  }

  // ---------- 4) PERF. DESTINATARIO ----------
  function esqPerfDest() {
    return NOTA + '<div class="table-card"><h3>Performance por Destinatário por Trimestre ' + tag('Prev. Entrega') + '</h3>' +
      '<p style="font-size:.78rem;color:#64748b;margin:0 0 10px">Cada célula mostra a eficiência (% no prazo) e, entre parênteses, o total de entregas do trimestre.</p>' +
      '<div style="overflow-x:auto"><table><thead id="tri-th-dest"></thead><tbody id="tri-tb-dest"></tbody></table></div></div>';
  }
  function rPerfDest(el) {
    const rows = dadosPerf(), g = agrupar(rows, 'MES_PREV');
    notaParcial(el, g);
    const ORDEM = [...DEST_GRUPOS, 'DIVERSOS'];
    const grupos = {};
    rows.forEach(r => { const d = classifyDest(r.EFF_LOCAL); (grupos[d] = grupos[d] || []).push(r); });
    const nomes = Object.keys(grupos).sort((a, b) => { const ia = ORDEM.indexOf(a), ib = ORDEM.indexOf(b); return ia !== ib ? ia - ib : grupos[b].length - grupos[a].length; });
    $('tri-th-dest').innerHTML = '<tr><th>Destinatário</th>' + g.keys.map(k => '<th>' + g.rot(k) + '</th>').join('') + '<th>Total</th><th>Eficiência geral</th></tr>';
    const cel = R => { if (!R.length) return '<span style="color:#94a3b8">—</span>'; const e = R.filter(r => r.STATUS === 'NO PRAZO').length / R.length * 100; return badgeEf(e) + ' <span style="font-size:.72rem;color:#64748b">(' + fInt(R.length) + ')</span>'; };
    let h = '';
    nomes.forEach(n => {
      const R = grupos[n];
      h += '<tr><td><b>' + esc(n) + '</b></td>' + g.keys.map(k => '<td>' + cel(R.filter(r => triKey(r.MES_PREV) === k)) + '</td>').join('') + '<td>' + fInt(R.length) + '</td><td>' + badgeEf(R.filter(r => r.STATUS === 'NO PRAZO').length / R.length * 100) + '</td></tr>';
    });
    h += '<tr style="font-weight:700;background:#f8fafc"><td>TOTAL</td>' + g.keys.map(k => '<td>' + cel(g.por[k]) + '</td>').join('') + '<td>' + fInt(rows.length) + '</td><td>' + (rows.length ? badgeEf(rows.filter(r => r.STATUS === 'NO PRAZO').length / rows.length * 100) : '—') + '</td></tr>';
    $('tri-tb-dest').innerHTML = h;
  }

  // ---------- 5) RESUMO DESTINATARIO ----------
  function esqResumoDest() {
    return NOTA + '<div class="table-card"><h3>Resumo por Destinatário por Trimestre ' + tag('Prev. Entrega') + '</h3>' +
      '<p style="font-size:.8rem;color:#64748b;margin-bottom:10px">Valor da mercadoria de cada destinatário em cada trimestre, com a participação no total, caixas e CT-e. Ordenado por valor da mercadoria (decrescente).</p>' +
      '<div style="margin-bottom:10px"><input id="tri-search-resumo" type="text" placeholder="🔍 Filtrar destinatário..." style="border:1px solid var(--border);border-radius:6px;padding:6px 12px;font-size:.8rem;width:280px" oninput="triRender(\'tri-resumo-dest\')"></div>' +
      '<div style="overflow-x:auto"><table><thead id="tri-th-resumo"></thead><tbody id="tri-tb-resumo"></tbody></table></div></div>';
  }
  function rResumoDest(el) {
    const rows = dadosPerfTodos(), g = agrupar(rows, 'MES_PREV');
    notaParcial(el, g);
    const busca = ($('tri-search-resumo').value || '').toLowerCase();
    const agg = {}; let totVal = 0;
    rows.forEach(r => {
      const nome = r.EFF_LOCAL || '—', chave = _normalizaDest(nome), k = triKey(r.MES_PREV);
      const a = agg[chave] || (agg[chave] = { nomes: {}, valor: 0, caixas: 0, ctes: 0, ok: 0, late: 0, porTri: {} });
      a.nomes[nome] = (a.nomes[nome] || 0) + 1; a.valor += +r['NF VALOR'] || 0; a.caixas += +r.VOLUMES || 0; a.ctes++;
      if (k) a.porTri[k] = (a.porTri[k] || 0) + (+r['NF VALOR'] || 0);
      if (r.STATUS === 'NO PRAZO') a.ok++; else if (r.STATUS === 'EM ATRASO') a.late++;
      totVal += +r['NF VALOR'] || 0;
    });
    let lista = Object.values(agg).map(a => ({ ...a, dest: Object.entries(a.nomes).sort((x, y) => y[1] - x[1])[0][0] })).sort((a, b) => b.valor - a.valor);
    lista.forEach((d, i) => d.rank = i + 1);
    if (busca) lista = lista.filter(d => d.dest.toLowerCase().includes(busca));
    $('tri-th-resumo').innerHTML = '<tr><th>Nº</th><th>Destinatário</th>' + g.keys.map(k => '<th style="white-space:nowrap">Valor ' + g.rot(k) + '</th>').join('') + '<th>Valor Total</th><th>% Valor</th><th>Caixas</th><th>Qtd de CTe</th><th>% Performance</th></tr>';
    const pf = (ok, late) => { if (!(ok + late)) return '<span style="color:#94a3b8">—</span>'; const p = ok / (ok + late) * 100; return '<span style="color:' + (p >= 95 ? '#166534' : p >= 80 ? '#854d0e' : '#991b1b') + ';font-weight:700">' + p.toFixed(1) + '%</span>'; };
    let h = '';
    lista.slice(0, 200).forEach(d => {
      h += '<tr><td>' + d.rank + '</td><td>' + esc(d.dest) + '</td>' + g.keys.map(k => '<td style="white-space:nowrap">' + (d.porTri[k] ? fRS(d.porTri[k]) : '<span style="color:#94a3b8">—</span>') + '</td>').join('') +
        '<td style="white-space:nowrap"><b>' + fRS(d.valor) + '</b></td><td>' + (totVal ? (d.valor / totVal * 100).toFixed(1) : '0.0') + '%</td><td>' + fInt(d.caixas) + '</td><td>' + fInt(d.ctes) + '</td><td>' + pf(d.ok, d.late) + '</td></tr>';
    });
    const somaTri = k => rows.reduce((a, r) => a + (triKey(r.MES_PREV) === k ? (+r['NF VALOR'] || 0) : 0), 0);
    const okT = rows.filter(r => r.STATUS === 'NO PRAZO').length, lateT = rows.filter(r => r.STATUS === 'EM ATRASO').length;
    h += '<tr style="font-weight:700;background:#f8fafc"><td></td><td>TOTAL</td>' + g.keys.map(k => '<td style="white-space:nowrap">' + fRS(somaTri(k)) + '</td>').join('') + '<td style="white-space:nowrap">' + fRS(totVal) + '</td><td>100.0%</td><td>' + fInt(soma(rows, 'VOLUMES')) + '</td><td>' + fInt(rows.length) + '</td><td>' + pf(okT, lateT) + '</td></tr>';
    $('tri-tb-resumo').innerHTML = h;
  }

  // ---------- 6) BARRA PERFORMANCE ----------
  function esqBarra() {
    return NOTA + '<div class="charts-grid single">' + chart('Volumes por Status por Trimestre', 'Prev. Entrega', 'tri-c-barra') + '</div>' +
      '<div class="charts-grid single">' + chart('% Eficiência vs Meta (95%) por Trimestre', 'Prev. Entrega', 'tri-c-efmeta') + '</div>';
  }
  function rBarra(el) {
    const rows = dadosPerf(), g = agrupar(rows, 'MES_PREV');
    notaParcial(el, g);
    const okV = g.keys.map(k => g.por[k].filter(r => r.STATUS === 'NO PRAZO').reduce((a, r) => a + (+r.VOLUMES || 0), 0));
    const lateV = g.keys.map(k => g.por[k].filter(r => r.STATUS === 'EM ATRASO').reduce((a, r) => a + (+r.VOLUMES || 0), 0));
    graf('tri-barra', 'tri-c-barra', { type: 'bar', data: { labels: g.labels, datasets: [{ label: 'No Prazo', data: okV, backgroundColor: COLORS.green, borderRadius: 4 }, { label: 'Em Atraso', data: lateV, backgroundColor: COLORS.accent, borderRadius: 4 }] },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: DL_BAR_STACKED }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, grid: { color: '#f1f5f9' }, ticks: { callback: v => v.toLocaleString('pt-BR') } } } } });
    const ef = g.keys.map(k => { const t = g.por[k].length || 1; return +(g.por[k].filter(r => r.STATUS === 'NO PRAZO').length / t * 100).toFixed(1); });
    graf('tri-efmeta', 'tri-c-efmeta', { type: 'bar',
      data: { labels: g.labels, datasets: [
        { label: '% Eficiência', data: ef, backgroundColor: ef.map(v => v >= 95 ? COLORS.green : v >= 80 ? COLORS.orange : COLORS.accent), borderRadius: 6, yAxisID: 'y', datalabels: DL_PCT_BAR },
        { type: 'line', label: 'Meta (95%)', data: ef.map(() => 95), borderColor: '#1a3a5c', borderWidth: 2, borderDash: [6, 3], pointRadius: 4, fill: false, yAxisID: 'y', datalabels: { display: false } }] },
      options: { responsive: true, plugins: { legend: { position: 'bottom' }, datalabels: {} }, scales: { y: { min: 0, max: 100, grid: { color: '#f1f5f9' }, ticks: { callback: v => v + '%' } }, x: { grid: { display: false } } } } });
  }

  // ---------- orquestracao ----------
  const TELAS = {
    'tri-totais': [esqTotais, rTotais], 'tri-totais-cx': [esqTotaisCx, rTotaisCx], 'tri-performance': [esqPerformance, rPerformance],
    'tri-perf-dest': [esqPerfDest, rPerfDest], 'tri-resumo-dest': [esqResumoDest, rResumoDest], 'tri-barra-perf': [esqBarra, rBarra],
  };

  window.triRender = function (id) {
    const el = $('tab-' + id), t = TELAS[id];
    if (!el || !t) return;
    if (!el.dataset.pronto) { el.innerHTML = t[0](); el.dataset.pronto = '1'; }
    try { t[1](el); } catch (e) { console.error('Comparativo Trimestres (' + id + '):', e); }
  };
  // chamado por renderAll(): re-renderiza a tela de comparativo que estiver aberta
  window.triAtualizar = function () {
    ABAS.forEach(id => { const el = $('tab-' + id); if (el && el.classList.contains('active')) window.triRender(id); });
  };
  window.TRI_ABAS = ABAS;
  // Se a pagina abriu direto numa aba de comparativo (#tri-...), o showTab rodou antes deste script carregar.
  window.triAtualizar();
})();
