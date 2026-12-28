/* Controle Financeiro — dashboard que lê a planilha pelo script com senha (Codigo.gs). A conta do limite é a da aba RESUMO. */
(function () {
  "use strict";
  Chart.register(ChartDataLabels);
  Chart.defaults.font.family = "Inter, system-ui, -apple-system, 'Segoe UI', Roboto, Arial, sans-serif";
  Chart.defaults.elements.line.tension = 0.3; Chart.defaults.elements.line.borderCapStyle = "round";
  const $ = (id) => document.getElementById(id);
  const MESES = ["jan","fev","mar","abr","mai","jun","jul","ago","set","out","nov","dez"];
  const MESESL = ["janeiro","fevereiro","março","abril","maio","junho","julho","agosto","setembro","outubro","novembro","dezembro"];
  const brl = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });
  const brl0 = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL", maximumFractionDigits: 0 });
  const pctf = new Intl.NumberFormat("pt-BR", { style: "percent", maximumFractionDigits: 1 });
  const R = (n) => (n == null || isNaN(n) ? "—" : brl.format(n));
  const R0 = (n) => (n == null || isNaN(n) ? "—" : brl0.format(n));
  const P = (n) => (n == null || !isFinite(n) ? "—" : pctf.format(n));
  const num = (v) => (typeof v === "number" && isFinite(v) ? v : 0);
  const txt = (v) => (v == null ? "" : String(v).trim());
  const esc = (s) => txt(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const css = (v) => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
  const CFG = window.DASH_CONFIG || {};

  // ---------- datas ----------
  const pad = (n) => String(n).padStart(2, "0");
  function toDate(v) {
    if (v instanceof Date && !isNaN(v)) return new Date(v.getTime() + 12 * 3600e3);
    if (typeof v === "number" && v > 20000 && v < 80000) { const p = XLSX.SSF.parse_date_code(v); return new Date(p.y, p.m - 1, p.d, 12); }
    return null;
  }
  const ym = (v) => { const d = toDate(v); return d ? d.getFullYear() + "-" + pad(d.getMonth() + 1) : null; };
  const ymd = (d) => d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
  const lab = (k) => { if (!k) return "—"; const [y, m] = k.split("-"); return MESES[+m - 1] + "/" + y.slice(2); };
  const labL = (k) => { const [y, m] = k.split("-"); return MESESL[+m - 1] + " de " + y; };
  const addM = (k, n) => { let [y, m] = k.split("-").map(Number); m += n; y += Math.floor((m - 1) / 12); m = ((m - 1) % 12 + 12) % 12 + 1; return y + "-" + pad(m); };
  const diffM = (a, b) => { const [ya, ma] = a.split("-").map(Number), [yb, mb] = b.split("-").map(Number); return (yb - ya) * 12 + (mb - ma); };
  const fmtD = (d) => pad(d.getDate()) + "/" + pad(d.getMonth() + 1) + "/" + d.getFullYear();

  // 5º dia útil (sábado conta; domingo e feriado não). Se o 5º dia cair no sábado, o salário cai no dia útil anterior (sexta).
  function quintoDiaUtil(y, m0, fer) {
    let n = 0; const d = new Date(y, m0, 1, 12);
    while (true) { if (d.getDay() !== 0 && !fer.has(ymd(d))) { n++; if (n === 5) break; } d.setDate(d.getDate() + 1); }
    if (d.getDay() === 6) { do d.setDate(d.getDate() - 1); while (d.getDay() === 0 || d.getDay() === 6 || fer.has(ymd(d))); }
    return new Date(d);
  }
  function referencia(hoje, fer) {
    const y = hoje.getFullYear(), m = hoje.getMonth(); const q = quintoDiaUtil(y, m, fer);
    const hojeD = new Date(y, m, hoje.getDate(), 12);
    if (hojeD >= q) { const nx = quintoDiaUtil(m === 11 ? y + 1 : y, (m + 1) % 12, fer); return { mes: y + "-" + pad(m + 1), proximo: nx, virou: q }; }
    const pm = m === 0 ? 11 : m - 1, py = m === 0 ? y - 1 : y; return { mes: py + "-" + pad(pm + 1), proximo: q, virou: quintoDiaUtil(py, pm, fer) };
  }

  // ---------- leitura da planilha ----------
  function rows(wb, name) {
    const ws = wb.Sheets[name]; if (!ws) throw new Error('Aba "' + name + '" não encontrada');
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  }
  const cell = (wb, sh, addr) => { const c = wb.Sheets[sh] && wb.Sheets[sh][addr]; return c ? c.v : null; };
  const findRow = (rs, pred, from = 0) => { for (let i = from; i < rs.length; i++) if (rs[i] && pred(txt(rs[i][0]))) return i; return -1; };

  function extract(wb) {
    const D = {};
    const C = "Configurações";
    D.ini = ym(cell(wb, C, "B3")); D.refPlanilha = ym(cell(wb, C, "B4"));
    D.versao = txt(cell(wb, C, "E3"));
    D.extras = [];
    if (wb.Sheets["Rendas Extras"]) rows(wb, "Rendas Extras").forEach((r, n) => {
      if (n < 4 || !r) return; const ini = ym(r[0]), v = num(r[2]); if (!ini || !v) return;
      const rec = txt(r[3]) === "Sim", fim = rec ? ym(r[4]) || "9999-12" : ini;
      D.extras.push({ ini, fim, desc: txt(r[1]), valor: v, vr: /VR|Flash/i.test(txt(r[6])), data: toDate(r[7]) });
    });
    D.consumo = [];
    const HS = wb.Sheets["Histórico de contas"] ? "Histórico de contas" : wb.Sheets["Consumo"] ? "Consumo" : null;
    if (HS) { const cr = rows(wb, HS), ch = findRow(cr, (t) => t === "Mês da conta");
      if (ch >= 0) for (let i = ch + 1; i < cr.length; i++) { const r = cr[i]; if (!r) continue; const m = ym(r[0]); if (!m) continue;
        D.consumo.push({ mes: m, conta: txt(r[1]), ref: ym(r[2]), valor: num(r[3]), kwh: num(r[4]) }); } }
    D.tarifas = { hist: {}, band: {} };
    if (wb.Sheets["Tarifas Cemig"]) { const tr = rows(wb, "Tarifas Cemig"); let sec = 0;
      tr.forEach((r) => { if (!r) return; const t0 = txt(r[0]);
        if (/^Data da consulta/i.test(t0)) { sec = 1; return; } if (/^M[eê]s do consumo/i.test(t0)) { sec = 2; return; } if (/^BANDEIRA/i.test(t0)) { sec = 0; return; }
        if (sec === 1) { const d = toDate(r[0]), b = txt(r[1]), v = num(r[2]); if (d && b && v) { const k = ymd(d); (D.tarifas.hist[k] = D.tarifas.hist[k] || {})[b] = v; } }
        if (sec === 2) { const m = ym(r[0]), b = txt(r[1]); if (m && b) D.tarifas.band[m] = b; } }); }
    D.d13 = { "11": toDate(cell(wb, "13º e Férias", "C13")), "12": toDate(cell(wb, "13º e Férias", "C15")) };
    D.reservaInformada = num(cell(wb, C, "B5")); D.pct = num(cell(wb, C, "B6")); D.meta = D.pct > 1 ? D.pct : 0; D.planIni = ym(cell(wb, C, "B8")) || D.ini;
    D.cartoes = []; D.venc = {};
    for (let r = 11; r <= 15; r++) { const n = txt(cell(wb, C, "A" + r)); if (n && n !== "-") { D.cartoes.push(n); D.venc[n] = num(cell(wb, C, "B" + r)) || null; } }
    const PG = "Plano de Gastos";
    D.minSemana = num(cell(wb, PG, "B3")); D.fechamento = num(cell(wb, PG, "B14")) || null; D.minMes = num(cell(wb, PG, "B4")); D.saldo = num(cell(wb, PG, "B16"));
    D.feriados = [];
    D.ferNac = [];
    if (wb.Sheets["Feriados"]) rows(wb, "Feriados").slice(1).forEach((r) => { const d = toDate(r[0]); if (d) { D.feriados.push(ymd(d)); if (!txt(r[2]) || txt(r[2]) === "Nacional") D.ferNac.push(ymd(d)); } });

    // Projeção
    const pj = rows(wb, "Projeção");
    const hi = findRow(pj, (t) => t === "Item");
    D.meses = pj[hi].slice(1).map(ym).filter(Boolean);
    const n = D.meses.length;
    D.tipo = pj[hi - 1].slice(1, n + 1).map(txt);
    const line = (prefix) => { const i = findRow(pj, (t) => t.startsWith(prefix)); return i < 0 ? Array(n).fill(0) : pj[i].slice(1, n + 1).map(num); };
    D.proj = { renda: line("Renda ("), d13: line("(+) 13º"), ferias: line("(+) Férias"), ajuste: line("(−) Ajuste"), fixos: line("(−) Fixos"),
      parcelas: line("(−) Parcelas"), reemb: line("(+) Reembolsos"), variaveis: line("(−) Variáveis"), sobra: line("SOBRA DO MÊS"),
      totFat: line("TOTAL DAS FATURAS"), saldo: line("Saldo acumulado"), vr: line("VR do mês"), comprom: line("TOTAL DE COMPROMISSOS") };
    D.proj.entradas = D.meses.map((_, i) => D.proj.renda[i] + D.proj.d13[i] + D.proj.ferias[i] + D.proj.ajuste[i] + D.proj.reemb[i]);
    D.faturas = {};
    let fi = findRow(pj, (t) => t.startsWith("FATURAS POR CARTÃO"));
    for (let i = fi + 1; i < pj.length; i++) { const t = txt(pj[i][0]); if (t.startsWith("TOTAL")) break; if (t && t !== "-") D.faturas[t] = pj[i].slice(1, n + 1).map(num); }

    // Plano de Gastos
    const pl = rows(wb, PG);
    const ph = findRow(pl, (t) => t === "Mês das compras");
    const K = ["mes","fatura","espaco","teto","semana","jaCartao","jaPix","ja","ainda","fora","vr","total","faturaInter","limite","reserva","reservaAc","meta","livre","livreResta","reservaRend","foraRes"];
    D.plano = {};
    for (let i = ph + 1; i < pl.length; i++) {
      const r = pl[i]; if (!r || txt(r[0]).startsWith("TOTAL")) break; const k = ym(r[0]); if (!k) continue;
      const o = {}; K.forEach((f, j) => (o[f] = j < 2 ? ym(r[j]) : num(r[j]))); if (!o.fatura) continue;
      // a chave é o mês do salário que paga (coluna B): o limite, a reserva e a fatura são desse mês
      o.compras = o.mes; o.mes = o.fatura; o.fora = 0; { const q = D.meses.indexOf(o.mes); o.vr = q >= 0 ? D.proj.vr[q] : 0; } D.plano[o.mes] = o;
    }
    // RESUMO: saldos de hoje, percentual do limite e conferência
    { const rr = rows(wb, "RESUMO"), g = (p) => { const i = findRow(rr, (t) => t.startsWith(p)); return i < 0 ? null : rr[i][1]; };
      D.pctLimite = num(g("Gastos livres"));
      D.hoje = { saldo: num(g("Saldo na conta")), reserva: num(g("Reserva de emergência")), flash: num(g("Saldo do Flash")), data: toDate(g("Data destas")), pend: num(g("Contas deste mês")), antes: num(g("Contas do próximo mês")),
        salario: toDate(g("Próximo salário")), livre: num(g("Livre na conta")), debito: num(g("POSSO GASTAR HOJE no débito")), cartao: num(g("POSSO GASTAR HOJE no cartão")), fatura: ym(g("Compra no cartão hoje")) };
      D.salBase = num(g("Salário líquido de referência")) || 1; D.objPct = num(g("Objetivo: contas essenciais")) || 0.35; D.minGasto = num(g("Mínimo de gastos livres num mês")); D.pctAss = num(g("Limite de assinaturas"));
      // divisão 35 / 15 / 50, mês a mês
      const di = findRow(rr, (t) => /MINHA DIVISÃO/.test(t)); D.div = {}; if (di >= 0) { const hd = rr[di], CH = [[/^PLANO REDUZIDO/, "n"], [/^Gastos livres neste/, "pL"], [/^Reserva neste/, "pR"], [/^Do mínimo de gastos livres, quanto/, "tirar"], [/^Assinaturas no/, "ass"], [/^Limite de assin/, "assLim"], [/^TENHO PARA/, "gastar"], [/^Consigo guardar/, "guarda"], [/^LIVRE PARA/, "livre"], [/^Parte de assinaturas/, "p50"], [/^Já usado dessa parte/, "u50"], [/^Fase/, "fase"]];
        for (let i = di + 1; i < rr.length && txt((rr[i] || [])[0]); i++) { const c = CH.find((x) => x[0].test(txt(rr[i][0]))); if (c) hd.forEach((x, q) => { const m = q ? ym(x) : null; if (m) (D.div[m] = D.div[m] || {})[c[1]] = c[1] === "fase" ? txt(rr[i][q]) : num(rr[i][q]); }); } }
      // conta + reserva no fim de cada mês: vale o número da RESUMO
      const hm = rr[findRow(rr, (t) => t.startsWith("3. MÊS A MÊS"))] || [], fm = rr[findRow(rr, (t) => t.startsWith("Conta + reserva"))] || [];
      hm.forEach((x, q) => { const m = q ? ym(x) : null; if (m && D.plano[m] && typeof fm[q] === "number") D.plano[m].reservaAc = fm[q]; });
      D.comida = {}; D.flashR = {}; { const pega = (re, o) => { const r = rr[findRow(rr, (t) => re.test(t))]; if (r) hm.forEach((x, q) => { const m = q ? ym(x) : null; if (m) o[m] = num(r[q]); }); }; pega(/^Comida \(essencial/, D.comida); pega(/^Flash usado na comida/, D.flashR); D.lim = {}; D.rt = {}; pega(/^Limite para gastar no mês/, D.lim); pega(/^RENDA TOTAL/, D.rt); D.flashLivre = num(g("FLASH LIVRE")); }
      // o mínimo de cada mês, conta por conta (parte 10)
      const mi = findRow(rr, (t) => /O MÍNIMO DE CADA MÊS/.test(t)); D.min = {}; if (mi >= 0) { const hd = rr[mi], CM = [[/^Contas essenciais/, "ess"], [/^Comida/, "com"], [/^Parcelas/, "parc"], [/^Assinaturas/, "ass"], [/^Outras cobranças/, "out"], [/^TOTAL DAS CONTAS/, "contas"], [/^O que entra/, "entra"], [/^SOBRA DEPOIS/, "depois"], [/^Gastos livres/, "liv"], [/^Do mínimo de gastos livres, já/, "usei"], [/^Para ter o mínimo/, "tirar"], [/^Reserva: mínimo/, "res"], [/^Reserva: consigo/, "guarda"]];
        for (let i = mi + 1; i < rr.length && txt((rr[i] || [])[0]); i++) { const c = CM.find((x) => x[0].test(txt(rr[i][0]))); if (c) hd.forEach((x, q) => { const m = q ? ym(x) : null; if (m) (D.min[m] = D.min[m] || {})[c[1]] = num(rr[i][q]); }); } }
      D.pisoL = num(g("Plano reduzido: gastos livres nunca")); D.pisoR = num(g("Plano reduzido: reserva nunca")); D.pisoA = num(g("Plano reduzido: limite de assinaturas nunca"));
      // férias (abas FÉRIAS e FGTS)
      { const f = wb.Sheets["FÉRIAS"] ? rows(wb, "FÉRIAS") : [], L = (re) => f.find((r) => r && re.test(txt(r[0]))) || [];
        const C = { ini: /^Primeiro dia de/, fim: /^Último dia de férias/, dias: /^Dias de férias/, volta: /^Volto a/, cai: /^Dinheiro das férias/, bruto: /^Férias brutas/, inss: /^Desconto: INSS das/, ir: /^Desconto: imposto de renda das/, abono: /^Dias vendidos, com/, liq: /^FÉRIAS: LÍQUIDO/, sCai: /^Salário menor cai/, sBruto: /^Salário bruto dos dias/, sInss: /^Desconto: INSS do/, sIr: /^Desconto: imposto de renda do/, sOut: /^Outros descontos/, sLiq: /^SALÁRIO MENOR/, normal: /^Salário líquido de um/, menos: /^Quanto o salário/, fDias: /^Dias úteis de/, fMenos: /^Flash que deixo/, fRec: /^Recarga do Flash/, fCai: /^Essa recarga/, fCobre: /^O Flash cobre/, mPag: /^Mês em que recebo/, mMenor: /^Mês em que o sal/, sobra: /^Sobra no mês/, sepC: /^Separar para as contas/, sepM: /^Separar para o mínimo/, sep: /^TOTAL PARA SEPARAR/, max: /^Máximo que posso/, lim: /^Limite do meu plano/, posso: /^POSSO GASTAR NAS/, resto: /^Depois disso/, sit: /^Situação/ };
        const DT = ["ini", "fim", "volta", "cai", "sCai", "fCai"], TX = ["fCobre", "sit"], MS = ["mPag", "mMenor"], rot = L(/^1\. DATAS/);
        D.ferias = [1, 2, 3, 4].map((q) => { const o = { nome: q === 4 ? "Simulação" : txt(rot[q]) + " de férias", sim: q === 4 }; Object.keys(C).forEach((k) => { const v = L(C[k])[q]; o[k] = DT.includes(k) ? toDate(v) : TX.includes(k) ? txt(v) : MS.includes(k) ? ym(v) : num(v); }); return o; }).filter((o) => o.ini && o.dias > 0);
        const cf = findRow(f, (x) => /CONFERÊNCIA/.test(x)); D.feriasConf = cf < 0 ? [] : f.slice(cf + 2, cf + 7).filter((r) => r && txt(r[0])).map((r) => [txt(r[0]), txt(r[1])]);
        const w = wb.Sheets["FGTS"] ? rows(wb, "FGTS") : [], G = (re) => (w.find((r) => r && re.test(txt(r[0]))) || [])[1];
        const hi = findRow(w, (x) => x === "Data"), hist = []; for (let i = hi + 1; hi >= 0 && i < w.length; i++) { const r = w[i] || []; if (txt(r[3]) === "OK") hist.push({ data: toDate(r[0]), v: num(r[1]) }); }
        const e = wb.Sheets["EMERGÊNCIA"] ? rows(wb, "EMERGÊNCIA") : [], X = (re) => e.find((r) => r && re.test(txt(r[0]))) || [], N = (re) => num(X(re)[1]);
        D.fgts = { saldo: num(G(/^Saldo do FGTS na/)), data: toDate(G(/^Data desse/)), status: txt(G(/^Esse teto/)), conf: toDate(G(/^Teto conferido/)), fonte: txt(G(/^Fonte/)), hist };
        D.emerg = !e.length ? null : { hoje: toDate(X(/^Data desta/)[1]), adm: toDate(X(/^Contratado/)[1]), aviso: N(/^Dias de aviso/), saldo: N(/^Saldo de sal/), dias: N(/^Dias trabalhados/), avisoV: N(/^Aviso prévio ind/), m13: N(/^13º proporcional: meses/), v13: N(/^13º proporcional$/), r13: N(/^13º deste ano/), dVenc: N(/^Férias vencidas: dias/), venc: N(/^Férias vencidas \+/), mProp: N(/^Férias proporcionais: meses/), prop: N(/^Férias proporcionais \+/), iSal: N(/^Desconto: INSS do saldo/), rSal: N(/^Desconto: imposto de renda do saldo/), i13: N(/^Desconto: INSS do 13/), r13d: N(/^Desconto: imposto de renda do 13/), fixo: N(/^Desconto: fixos/), copa: N(/^Desconto: copart/), resc: N(/^RESCISÃO LÍQUIDA/), paga: toDate(X(/^A empresa paga/)[1]),
          fg: N(/^Saldo do FGTS/), dep: N(/^Depósito de FGTS/), multa: N(/^Multa/), fgT: N(/^TOTAL DO FGTS/), parc: N(/^Valor de cada/), n: N(/^Número de parc/), seg: N(/^TOTAL DO SEG/), pri: toDate(X(/^Primeira parcela/)[1]), saida: N(/^RECEBO NA/), total: N(/^TOTAL QUE AINDA/), div: N(/^Minhas parcelas/), quita: N(/^Se quitar/), custo: N(/^Custo do mês depois/), paga1: txt(X(/^O seguro paga/)[1]), tConta: N(/^Até o acerto cair, tiro da conta/), tRes: N(/^Até o acerto cair, tiro da reserva/), atr: N(/^Até o acerto cair, conta que/), fim: N(/^Dinheiro total depois/), meses: N(/^Meses pagos depois deste, sem/), mesesR: N(/^Meses pagos depois deste, usando/), conta0: N(/^Já tenho na conta/), res0: N(/^Já tenho na reserva/),
          cai: [[/^Salário do mês anterior, pago/, "Salário do mês anterior, pago normalmente"], [/^Acerto \(/, "Acerto (rescisão líquida)"], [/^FGTS com a multa de/, "FGTS com a multa"], ...[1, 2, 3, 4, 5].map((q) => [new RegExp("^Seguro: " + q + "ª"), "Seguro-desemprego, " + q + "ª parcela"])].map(([re, n]) => ({ n, v: N(re), d: typeof X(re)[2] === "number" ? toDate(X(re)[2]) : null })).filter((x) => x.v > 0 && x.d).sort((a, b) => a.d - b.d),
          nota: txt(X(/^O que não está/)[1]), mes: [] };
        if (D.emerg) { const hd = X(/^7\. MÊS A MÊS/), LM = { contas: /^CONTAS PARA PAGAR EM/, antes: /^Dessas, vencem antes de o acerto/, eSal: /^Entra: salário/, eAc: /^Entra: acerto/, eFg: /^Entra: FGTS/, seg: /^Entra: seguro/, dC: /^TIRO DA CONTA/, dR: /^TIRO DA RESERVA/, dA: /^TIRO DO ACERTO/, atr: /^Conta que atrasa/, falta: /^FALTA SEM/, fC: /^Termino o mês com: conta/, fR: /^Termino o mês com: reserva/, fT: /^DINHEIRO TOTAL NO/ }, TX2 = X(/^De onde sai/);
          hd.forEach((v, q) => { const m = q ? ym(v) : null; if (!m) return; const o = { m, de: txt(TX2[q]) }; Object.keys(LM).forEach((k) => (o[k] = num(X(LM[k])[q]))); if (o.contas || q === 1) D.emerg.mes.push(o); }); }
        const dc = wb.Sheets["DOCUMENTOS"] ? rows(wb, "DOCUMENTOS") : [], di = findRow(dc, (x) => x === "Data em que entrou"); D.docs = [];
        for (let i = di + 1; di >= 0 && i < dc.length; i++) { const r = dc[i] || [], link = txt(r[2]); if (!/^https:\/\/(drive|docs)\.google\.com\//.test(link)) continue; D.docs.push({ nome: txt(r[1]), link, tipo: txt(r[3]), conta: txt(r[4]), mes: ym(r[5]), valor: num(r[6]), ok: txt(r[8]) === "OK" }); } }
      { const dr = wb.Sheets["DIÁRIO"] ? rows(wb, "DIÁRIO") : [], h = findRow(dr, (x) => x === "Data"); D.diario = []; D.linhasEntrada = num((dr[2] || [])[3]);
        const hora = (v) => typeof v === "number" ? pad(Math.floor((v % 1) * 24 + 1e-6)) + ":" + pad(Math.round(((v % 1) * 24 % 1) * 60) % 60) : txt(v);
        for (let i = h + 1; h >= 0 && i < dr.length; i++) { const r = dr[i] || []; if (txt(r[6]) === "OK") D.diario.push({ data: toDate(r[0]), hora: hora(r[1]), quem: txt(r[2]), oque: txt(r[3]), analise: txt(r[4]), linhas: num(r[5]) }); } }
      const oi = findRow(rr, (t) => /^\d+\. OBJETIVOS/.test(t)); D.objs = []; for (let i = oi + 1; oi >= 0 && i < rr.length; i++) { const r = rr[i] || []; if (!txt(r[0])) break; const m = ym(r[3]); D.objs.push({ nome: txt(r[0]), hoje: num(r[1]), alvo: num(r[2]), quando: m, quandoTxt: m ? "" : txt(r[3]) }); }
      const ci = findRow(rr, (t) => /CONFERÊNCIA/.test(t)); D.confere = []; for (let i = ci + 1; ci >= 0 && i < rr.length; i++) { const t = txt(rr[i] && rr[i][0]); if (!t) break; D.confere.push([t.replace(/\s*\(.*\)$/, ""), txt(rr[i][1])]); } }
    // Fixos
    const fx = rows(wb, "Fixos"); const fh = findRow(fx, (t) => t === "Descrição");
    D.fixos = [];
    for (let i = fh + 1; i < fx.length; i++) { const r = fx[i]; const d = txt(r && r[0]); if (d.startsWith("TOTAL")) break; if (!d) continue;
      D.fixos.push({ desc: d, cat: txt(r[1]), paga: txt(r[2]), valor: num(r[3]), r1: num(r[4]), q1: txt(r[5]), r2: num(r[6]), q2: txt(r[7]), dia: num(r[8]) || null, ini: ym(r[9]), fim: ym(r[10]), custo: num(r[11]) }); }
    // Parcelas
    const pa = rows(wb, "Parcelas"); const pah = findRow(pa, (t) => t.startsWith("Descrição"));
    D.dividas = [];
    for (let i = pah + 1; i < pa.length; i++) { const r = pa[i]; const d = txt(r && r[0]); if (d.startsWith("TOTAL")) break; if (!d) continue;
      D.dividas.push({ desc: d, cat: txt(r[1]), paga: txt(r[2]), valor: num(r[3]), ini: ym(r[4]), fim: ym(r[5]), r1: num(r[6]), q1: txt(r[7]), r2: num(r[8]), q2: txt(r[9]),
        custo: num(r[10]), totalParc: num(r[13]) || null, compra: toDate(r[19]) }); }
    // Lançamentos
    D.lanc = [];
    if (wb.Sheets["Lançamentos"]) { const lg = rows(wb, "Lançamentos"); const lh = findRow(lg, (t) => t === "Data da compra");
      for (let i = lh + 1; i < lg.length; i++) { const r = lg[i]; if (!r) continue; const dt = toDate(r[0]); if (!dt || !num(r[4])) continue;
        D.lanc.push({ data: ymd(dt), desc: txt(r[1]) || "(sem descrição)", cat: txt(r[2]), paga: txt(r[3]), total: num(r[4]), parcelado: txt(r[5]) === "Sim", n: num(r[6]) || 1,
          ini: ym(r[12]), fim: ym(r[13]), valor: num(r[14]), r1: num(r[15]), q1: txt(r[9]), r2: num(r[16]), q2: txt(r[11]), custo: num(r[17]), meuTotal: num(r[4]) - num(r[8]) - num(r[10]) }); } }
    // Categorias
    const rs = rows(wb, "Resumo mensal"); const rh = findRow(rs, (t) => t === "Mês");
    const rmeses = rs[rh].slice(1, 13).map(ym); const ci = findRow(rs, (t) => t.startsWith("MEU CUSTO REAL POR CATEGORIA"));
    D.cat = { meses: rmeses, itens: {} };
    for (let i = ci + 1; i < rs.length; i++) { const t = txt(rs[i] && rs[i][0]); if (!t) continue; if (t === "TOTAL") break; D.cat.itens[t] = { vals: rs[i].slice(1, 13), media: num(rs[i][13]) }; }
    // Metas e Cortes
    D.mc = { rend: 0, custo: 0, limites: [], metas: [], ass: [] };
    if (wb.Sheets["Metas e Cortes"]) { const mt = rows(wb, "Metas e Cortes");
      D.mc.rend = num(cell(wb, "Metas e Cortes", "B4")); D.mc.custo = num(cell(wb, "Metas e Cortes", "B5"));
      const sec = (pref) => findRow(mt, (t) => t.startsWith(pref));
      let i = sec("LIMITES POR CATEGORIA"); if (i >= 0) for (let r = i + 2; r < mt.length; r++) { const t = txt(mt[r] && mt[r][0]); if (!t || t === "TOTAL") break; D.mc.limites.push({ cat: t, lim: num(mt[r][1]) }); }
      i = sec("METAS DE RESERVA"); if (i >= 0) for (let r = i + 2; r < mt.length; r++) { const x = mt[r] || []; const t = txt(x[0]); if (t.startsWith("INDICADORES")) break; if (!t) continue;
        D.mc.metas.push({ nome: t, obj: num(x[1]), prazo: ym(x[2]), prio: num(x[3]) || 99 }); }
      i = sec("ASSINATURAS"); if (i >= 0) for (let r = i + 2; r < mt.length; r++) { const x = mt[r] || []; const t = txt(x[0]); if (t === "TOTAL") break; if (!t) continue;
        D.mc.ass.push({ nome: t, paga: txt(x[1]), valor: num(x[2]), ano: num(x[3]), ate: ym(x[4]) || txt(x[4]), manter: txt(x[5]) || "Avaliar" }); } }
    D.vrIni = 0;
    if (wb.Sheets["Metas e Cortes"]) { const mt2 = rows(wb, "Metas e Cortes"); const vi = findRow(mt2, (t) => t.startsWith("VR (FLASH)")); if (vi >= 0) D.vrIni = num(mt2[vi + 1] && mt2[vi + 1][1]); }
    // Recebimentos por item
    D.recItens = [];
    if (wb.Sheets["Recebimentos"]) { const rb = rows(wb, "Recebimentos"); const rh2 = findRow(rb, (t) => t.startsWith("Mês da conta"));
      for (let i = rh2 + 1; i < rb.length; i++) { const r = rb[i]; if (!r) continue; const m = ym(r[0]), p = txt(r[1]), it = txt(r[2]); if (!m || !p || !num(r[3])) continue;
        D.recItens.push({ mes: m, pessoa: p, item: it, valor: num(r[3]), data: toDate(r[4]) ? ymd(toDate(r[4])) : "" }); } }
    // Pagamentos feitos
    D.pagos = [];
    if (wb.Sheets["Pagamentos"]) { const pg = rows(wb, "Pagamentos"); const ph2 = findRow(pg, (t) => t.startsWith("Mês da conta"));
      for (let i = ph2 + 1; i < pg.length; i++) { const r = pg[i]; if (!r) continue; const m = ym(r[0]), n = txt(r[1]); if (!m || !n) continue;
        D.pagos.push({ mes: m, nome: n, valor: num(r[2]), data: toDate(r[3]) ? ymd(toDate(r[3])) : "", obs: txt(r[4]) }); } }
    // Faturas (previsto x real)
    D.fats = [];
    if (wb.Sheets["Faturas"]) rows(wb, "Faturas").slice(3).forEach((x) => { const m = ym(x && x[0]); if (m && txt(x[1])) D.fats.push({ mes: m, card: txt(x[1]), valor: num(x[2]), status: txt(x[3]), prev: num(x[4]) }); });
    // Reembolsos recebidos
    D.recebido = {};
    if (wb.Sheets["Reembolsos"]) { const re = rows(wb, "Reembolsos"); const ri = findRow(re, (t) => t.startsWith("RECEBIDO"));
      if (ri >= 0) { const ms = re[ri].slice(1).map(ym); for (let r = ri + 1; r < ri + 6; r++) { const p = txt(re[r] && re[r][0]); if (!p || p === "-") continue; D.recebido[p] = {}; ms.forEach((m, n) => { if (m && num(re[r][n + 1])) D.recebido[p][m] = num(re[r][n + 1]); }); } } }
    // fatura PicPay: é de terceiros (eu não pago nada), fica só no "a receber"
    D.fats = D.fats.filter((f) => f.card !== "PicPay"); delete D.faturas["PicPay"];
    return D;
  }

  // ---------- carregamento ----------
  let DATA = null, REF = null;
  const setStatus = (t) => ($("status").textContent = t);
  function useWorkbook(wb) {
    DATA = extract(wb);
    setStatus("Atualizado em " + new Date().toLocaleString("pt-BR"));
    boot();
  }
  // Os dados vêm do Codigo.gs, que só responde com a senha certa. Nada da planilha fica gravado no navegador, só a chave de acesso.
  const CH = "dash-chave";
  const pegaChave = () => { try { return sessionStorage.getItem(CH) || localStorage.getItem(CH); } catch (_) { return null; } };
  function guardaChave(v, lembrar) { try { sessionStorage.removeItem(CH); localStorage.removeItem(CH); if (v) (lembrar ? localStorage : sessionStorage).setItem(CH, v); } catch (_) {} }
  async function chama(corpo) { // text/plain evita a checagem prévia de CORS, que o Apps Script não responde
    const r = await fetch(CFG.API_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify(corpo), referrerPolicy: "no-referrer" });
    if (!r.ok) throw new Error("HTTP " + r.status); return r.json();
  }
  function montaWb(abas) { const wb = { SheetNames: [], Sheets: {} }; Object.keys(abas).forEach((n) => { wb.SheetNames.push(n); wb.Sheets[n] = XLSX.utils.aoa_to_sheet(abas[n]); }); return wb; }
  async function load() {
    setStatus("Buscando a planilha…");
    try {
      const j = await chama({ acao: "dados", chave: pegaChave() });
      if (!j.ok) { if (j.erro === "acesso") { guardaChave(null); location.reload(); return; } throw new Error(j.erro); }
      if (/^https:\/\/docs\.google\.com\//.test(j.planilha || "")) { $("abrir").href = j.planilha; $("abrir").hidden = false; } // o endereço só chega depois da senha
      useWorkbook(montaWb(j.abas));
    } catch (e) { setStatus("Não consegui ler a planilha agora. Toque em Atualizar para tentar de novo."); console.error(e); }
  }
  $("reload").addEventListener("click", load);

  // ---------- tema ----------
  function aplicaTema(t) { if (t === "light" || t === "dark") document.documentElement.setAttribute("data-theme", t); else document.documentElement.removeAttribute("data-theme");
    try { localStorage.setItem("dash-tema", t); } catch (_) {} if (DATA) renderAll(); }
  try { $("tema").value = localStorage.getItem("dash-tema") || "auto"; } catch (_) {}
  $("tema").addEventListener("change", (e) => aplicaTema(e.target.value));
  window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => DATA && renderAll());

  // ---------- abas ----------
  const ABAS = ["geral", "obj", "contas", "parc", "gastos", "sim", "ferias", "fgts", "docs"];
  let TAB = "geral";
  document.querySelectorAll(".tabs button").forEach((b) => b.addEventListener("click", () => {
    TAB = b.dataset.tab; document.querySelectorAll(".tabs button").forEach((x) => x.classList.toggle("on", x === b));
    ABAS.forEach((t) => ($("tab-" + t).hidden = t !== TAB));
    try { localStorage.setItem("dash-aba", TAB); } catch (_) {} window.scrollTo({ top: 0 });
    $("filtros").style.display = TAB === "sim" ? "none" : ""; renderAll();
  }));

  // ---------- filtros ----------
  const F = { mes: null, de: null, ate: null, cartao: "", divida: "ativas", reemb: "", item: "", unid: "rs" };
  const opt = (sel, items, val) => { sel.innerHTML = items.map(([v, t]) => `<option value="${esc(v)}">${esc(t)}</option>`).join(""); if (val != null) sel.value = val; };
  function itensLista() {
    const a = [["", "— nenhum —"]];
    DATA.fixos.forEach((f) => a.push(["F|" + f.desc, "Conta fixa: " + f.desc]));
    const seen = {};
    DATA.dividas.forEach((d, n) => { const key = d.desc + (d.compra ? " · compra " + fmtD(new Date(d.compra)) : ""); d.key = seen[key] ? key + " #" + n : key; seen[key] = 1; a.push(["P|" + d.key, "Parcelamento: " + d.key + " (" + d.paga + ")"]); });
    [...new Set(DATA.lanc.map((l) => l.desc))].forEach((d) => a.push(["L|" + d, "Lançamento: " + d]));
    return a;
  }
  function boot() {
    const fer = new Set(DATA.feriados);
    REF = referencia(new Date(), fer);
    const ms = DATA.meses.map((k, i) => [k, lab(k) + (DATA.tipo[i] === "Realizado" ? " (real)" : "")]);
    const clamp = (k) => (DATA.meses.includes(k) ? k : k < DATA.meses[0] ? DATA.meses[0] : DATA.meses[DATA.meses.length - 1]);
    const def = clamp(mesAtual());
    let saved = {}; try { saved = JSON.parse(localStorage.getItem("dash-filtros")) || {}; } catch (_) {}
    // o mês sempre abre no mês de referência (regra do 5º dia útil)
    F.mes = def;
    F.de = DATA.meses.includes(saved.de) ? saved.de : def;
    F.ate = DATA.meses.includes(saved.ate) ? saved.ate : clamp(addM(def, 14));
    ["cartao", "divida", "reemb", "unid"].forEach((k) => saved[k] != null && (F[k] = saved[k]));
    F.item = "";
    opt($("fMes"), ms, F.mes); opt($("fDe"), ms, F.de); opt($("fAte"), ms, F.ate);
    const formas = [["", "Todos"]].concat(DATA.cartoes.map((c) => [c, c]), [["Conta (Pix/Boleto/Débito)", "Conta (Pix/Boleto/Débito)"], ["VR", "VR"]]);
    if (!formas.some((f) => f[0] === F.cartao)) F.cartao = "";
    opt($("fCartao"), formas, F.cartao);
    $("fDivida").value = F.divida; $("fReemb").value = F.reemb; $("fUnid").value = F.unid;
    opt($("fItem"), itensLista(), F.item);
    document.querySelectorAll(".cardname").forEach((e) => (e.textContent = DATA.cartoes[0] || "Inter"));
    // simulação
    SIM_DEF = DATA.plano[def] && DATA.plano[def].teto > 0 ? def : clamp(addM(def, 1)); SIM = null;
    renderAll();
  }
  [["fMes","mes"],["fDe","de"],["fAte","ate"],["fCartao","cartao"],["fDivida","divida"],["fReemb","reemb"],["fItem","item"],["fUnid","unid"]].forEach(([id, k]) =>
    $(id).addEventListener("change", (e) => { F[k] = e.target.value;
      if (diffM(F.de, F.ate) < 0) { const t = F.de; F.de = F.ate; F.ate = t; $("fDe").value = F.de; $("fAte").value = F.ate; }
      try { const s = Object.assign({}, F); delete s.mes; delete s.item; localStorage.setItem("dash-filtros", JSON.stringify(s)); } catch (_) {}
      renderAll(); }));
  // filtros recolhíveis (fechados por padrão no celular)
  const isMobile = () => window.matchMedia("(max-width: 700px)").matches;
  let fAberto = null; try { fAberto = localStorage.getItem("dash-filtros-aberto2"); } catch (_) {}
  function setFiltros(open) { $("filtros").classList.toggle("collapsed", !open);
    document.querySelectorAll("#filtros .f:not(.keep)").forEach((el) => (el.style.display = open ? "" : "none"));
    if (isMobile()) $("filtros").style.position = open ? "static" : ""; $("fToggle").setAttribute("aria-expanded", open); $("fToggle").textContent = open ? "Fechar filtros ▴" : "Filtros ▾"; }
  setFiltros(fAberto === "1");
  $("fToggle").addEventListener("click", () => { const open = $("filtros").classList.contains("collapsed"); setFiltros(open); try { localStorage.setItem("dash-filtros-aberto2", open ? "1" : "0"); } catch (_) {} });
  function resumoFiltros() {
    const t = [lab(F.de) + "–" + lab(F.ate)];
    if (F.cartao) t.push(F.cartao); if (F.divida !== "ativas") t.push($("fDivida").selectedOptions[0].text); if (F.reemb) t.push($("fReemb").selectedOptions[0].text);
    if (F.item) t.push(F.item.slice(2)); if (F.unid === "pct") t.push("em %");
    $("fAtivos").textContent = t.join(" · ");
  }
  $("extBtn").addEventListener("click", () => { EXT_OPEN = !EXT_OPEN; renderExtrato(F.mes); if (EXT_OPEN) $("extrato").scrollIntoView({ behavior: "smooth", block: "start" }); });
  $("recPessoa").addEventListener("change", (e) => { RECP = e.target.value; try { localStorage.setItem("rec-pessoa", RECP); } catch (_) {} renderDividas(); });
  $("cabeValor").addEventListener("input", () => renderCabe(F.mes));

  // ---------- cálculos ----------
  const idx = (k) => DATA.meses.indexOf(k);
  const ativo = (o, k) => (!o.ini || o.ini <= k) && (!o.fim || o.fim >= k);
  const range = () => DATA.meses.slice(idx(F.de), idx(F.ate) + 1);
  const passaForma = (paga) => !F.cartao || paga === F.cartao;
  function gastoInter(k) { return { v: (DATA.plano[k] || {}).ja || 0, fonte: "aba Lançamentos" }; }
  function mesAtual() { const h = new Date(); return h.getFullYear() + "-" + pad(h.getMonth() + 1); }
  function semanasRestantes(k) {
    if (!REF) return 0;
    const cal = mesAtual();
    if (k === cal) { const h = new Date(); const ult = new Date(h.getFullYear(), h.getMonth() + 1, 0).getDate(); return (ult - h.getDate() + 1) / 7; }
    if (k < cal) return 0;
    const [y, m] = k.split("-").map(Number); return new Date(y, m, 0).getDate() / 7;
  }
  function dividaInfo(d, k) {
    const at = ativo(d, k); let rest = null; const k1 = addM(k, 1);
    if (d.fim) { const i0 = d.ini && d.ini > k1 ? d.ini : k1; rest = Math.max(0, diffM(i0, d.fim) + 1); }
    const tot = d.totalParc; const pagas = tot && rest != null ? Math.max(0, tot - rest) : null;
    const atual = !tot || rest == null ? null : at ? pagas + "/" + tot : d.ini && d.ini > k ? "0/" + tot : "quitado";
    return { ativa: at, rest, pagas, atual, aPagar: rest == null ? null : rest * d.valor, totalCompra: tot ? tot * d.valor : null };
  }
  function diaVenc(k, dia) { if (!dia) return null; const [y, m] = k.split("-").map(Number); const ult = new Date(y, m, 0).getDate(); return new Date(y, m - 1, Math.min(dia, ult), 12); }
  function receber(k) {
    const out = [], pp = {};
    const push = (pessoa, valor, item, origem, quando, base, paga) => { if (!(pessoa && pessoa !== "-" && valor > 0.004)) return;
      if (paga === "PicPay") { const o = pp[pessoa] || (pp[pessoa] = { pessoa, valor: 0, item: "Fatura PicPay", origem: "Cartão PicPay", quando, base: "Fatura PicPay", semCaixa: true, det: [] }); o.valor += valor; o.det.push({ n: item, v: valor }); return; }
      out.push({ pessoa, valor, item, origem, quando, base: base || item }); };
    DATA.fixos.filter((f) => ativo(f, k)).forEach((f) => { const q = diaVenc(k, f.dia); push(f.q1, f.r1, f.desc, "Conta fixa", q, null, f.paga); push(f.q2, f.r2, f.desc, "Conta fixa", q, null, f.paga); });
    DATA.dividas.filter((d) => ativo(d, k)).forEach((d) => { const q = diaVenc(k, DATA.venc[d.paga]); const inf = dividaInfo(d, k);
      const t = d.desc + (inf.atual ? " (" + inf.atual + ")" : ""); push(d.q1, d.r1, t, "Parcela " + d.paga, q, d.desc, d.paga); push(d.q2, d.r2, t, "Parcela " + d.paga, q, d.desc, d.paga); });
    DATA.lanc.filter((l) => l.ini && l.ini <= k && l.fim >= k).forEach((l) => { const q = diaVenc(k, DATA.venc[l.paga]); push(l.q1, l.r1, l.desc, "Lançamento", q, null, l.paga); push(l.q2, l.r2, l.desc, "Lançamento", q, null, l.paga); });
    Object.values(pp).forEach((o) => out.push(o));
    return out;
  }
  // ---------- aba "Minha parte": só o que é meu (sem a parte dos outros) x meus rendimentos ----------
  function renderMinha(k) {
    const el = $("minhaBody"); if (!el) return; const i = idx(k);
    if (i < 0) { el.innerHTML = `<p class="muted">Sem dados para ${lab(k)}.</p>`; return; }
    const pj = DATA.proj, ab = Math.abs, soma = (a, f) => a.reduce((t, x) => t + f(x), 0);
    const reemb = pj.reemb[i] || 0, meusRend = (pj.entradas[i] || 0) - reemb;
    const fxs = DATA.fixos.filter((f) => ativo(f, k) && f.paga !== "VR" && f.valor > 0), dvs = DATA.dividas.filter((d) => ativo(d, k) && d.valor > 0);
    const rF = soma(fxs, (f) => (f.r1 || 0) + (f.r2 || 0)), rP = soma(dvs, (d) => (d.r1 || 0) + (d.r2 || 0));
    const minha = ab(pj.fixos[i] || 0) + ab(pj.parcelas[i] || 0) + ab(pj.variaveis[i] || 0) - reemb;
    const mF = ab(pj.fixos[i] || 0) - rF, mP = ab(pj.parcelas[i] || 0) - rP, mV = minha - mF - mP;
    const sobra = meusRend - minha, ok = sobra >= -0.005, pct = meusRend > 0 ? minha / meusRend : 0;
    const rc = receber(k), terc = {}; rc.forEach((r) => (terc[r.pessoa] = (terc[r.pessoa] || 0) + r.valor));
    const pic = soma(rc.filter((r) => r.semCaixa), (r) => r.valor);
    const cs = contasMes(k), pagoDe = (f) => cs.find((c) => c.pago && norm(c.nome) === norm(f.desc));
    const noCartao = (f) => DATA.cartoes.includes(f.paga);
    const rendDet = [["Salário + extras", pj.renda[i]], ["13º", pj.d13[i]], ["Férias", pj.ferias[i]], ["Ajuste", pj.ajuste[i]]].filter(([, v]) => ab(v || 0) > 0.005).map(([n, v]) => n + " " + R(v)).join(" · ");
    const resto = (o) => [o.r1 ? esc(o.q1) + " " + R(o.r1) : "", o.r2 ? esc(o.q2) + " " + R(o.r2) : ""].filter(Boolean).join(" + ") || "—";
    fxs.sort((a, b) => b.custo - a.custo);
    const linhasF = fxs.map((f) => { const pg = pagoDe(f), sit = noCartao(f) ? `<span class="tag">no cartão ${esc(f.paga)}</span>` : pg ? `<span class="tag good">Pago</span>` : `<span class="tag bad">Pendente</span>`;
      return `<tr><td>${esc(f.desc)}</td><td>${R(f.valor)}</td><td><b>${R(f.custo)}</b></td><td>${resto(f)}</td><td>${sit}</td></tr>`; }).join("");
    const porCartao = {}; dvs.forEach((d) => { const o = porCartao[d.paga] || (porCartao[d.paga] = { n: 0, v: 0, c: 0 }); o.n++; o.v += d.valor; o.c += d.custo; });
    const linhasP = Object.entries(porCartao).sort((a, b) => b[1].c - a[1].c).map(([c, o]) => `<tr><td>Parcelamentos ${esc(c)} (${o.n})</td><td>${R(o.v)}</td><td><b>${R(o.c)}</b></td><td>${o.v - o.c > 0.005 ? R(o.v - o.c) + " de terceiros" : "—"}</td></tr>`).join("");
    el.innerHTML = `
      <div class="mp-banner ${ok ? "ok" : "warn"}"><b>${ok ? "✅ Dá para pagar a minha parte" : "⚠️ A minha parte não cabe nos meus rendimentos"}</b><br>
        <span class="muted small">${lab(k)} (${esc((DATA.tipo[i] || "").toLowerCase())}) · ${ok ? "sobram" : "faltam"} <b>${R(Math.abs(sobra))}</b> · minha parte usa ${P(pct)} dos meus rendimentos</span></div>
      <div class="kpis">
        <div class="kpi"><div class="l">Meus rendimentos</div><div class="v pos">${R(meusRend)}</div><div class="s">${rendDet || "—"}</div></div>
        <div class="kpi"><div class="l">Minha parte a pagar</div><div class="v">${R(minha)}</div><div class="s">contas ${R(mF)} · parcelas ${R(mP)} · compras/faturas ${R(mV)}</div></div>
        <div class="kpi"><div class="l">${ok ? "Sobra" : "Falta"}</div><div class="v ${ok ? "pos" : "neg"}">${R(Math.abs(sobra))}</div><div class="s">rendimentos − minha parte</div></div></div>
      <div class="meter"><div class="t"><span>Minha parte sobre os meus rendimentos</span><span>${P(pct)}</span></div><div class="bar"><span style="width:${Math.min(100, pct * 100)}%;background:${ok ? css("--good") : css("--bad")}"></span></div></div>
      <p class="muted small">Fora desta conta: ${Object.entries(terc).map(([p2, v]) => esc(p2) + " " + R(v)).join(" · ") || "nada de terceiros"}${pic > 0.005 ? " (inclui a fatura PicPay de terceiros, " + R(pic) + ")" : ""}. O VR (Flash, ${R(pj.vr[i] || 0)}) é só para mercado e também fica de fora.</p>
      <h3 style="margin:14px 0 6px">Contas fixas: só a minha parte</h3>
      <div class="tblwrap"><table class="tbl"><tr><th>Conta</th><th>Valor cheio</th><th>Minha parte</th><th>Quem paga o resto</th><th>Situação</th></tr>${linhasF}
        <tr class="total"><td>Total das contas</td><td>${R(soma(fxs, (f) => f.valor))}</td><td>${R(soma(fxs, (f) => f.custo))}</td><td>${rF > 0.005 ? R(rF) + " de terceiros" : "—"}</td><td></td></tr></table></div>
      <h3 style="margin:14px 0 6px">Parcelas antigas: só a minha parte</h3>
      <div class="tblwrap"><table class="tbl"><tr><th>Cartão</th><th>Valor cheio</th><th>Minha parte</th><th>Terceiros</th></tr>${linhasP || `<tr><td colspan="4" class="muted">Sem parcelamentos ativos.</td></tr>`}
        <tr class="total"><td>Total das parcelas</td><td>${R(soma(dvs, (d) => d.valor))}</td><td>${R(mP)}</td><td>${rP > 0.005 ? R(rP) : "—"}</td></tr></table></div>
      <p class="muted small">Compras do mês e demais cobranças das faturas (minha parte): <b>${R(mV)}</b>. Conta fechada: rendimentos ${R(meusRend)} − minha parte ${R(minha)} = ${ok ? "sobra " : "falta "}${R(Math.abs(sobra))}.</p>`;
    if (typeof rotulaTabelas === "function") setTimeout(rotulaTabelas, 0);
  }
  function abrirPicPay(k) {
    const rc = receber(k).filter((r) => r.det); statusReceber(k, rc); let el = document.getElementById("ppov");
    if (!el) { el = document.createElement("div"); el.id = "ppov"; el.className = "pp-ov"; el.addEventListener("click", (e) => { if (e.target === el || e.target.closest("[data-ppx]")) el.hidden = true; }); document.body.appendChild(el); }
    el.innerHTML = `<div class="pp-box"><button type="button" class="pp-x" data-ppx aria-label="Fechar">✕</button><h3>💳 Fatura PicPay · ${lab(k)}</h3>` +
      (rc.length ? rc.map((r) => `<p class="muted small">${esc(r.pessoa)} · vence ${r.quando ? fmtD(r.quando) : "—"} · ${r.st === "pago" ? "paga" : r.st === "parcial" ? "paga em parte" : "pendente"}</p><table class="tbl"><tr><th>Cobrança no cartão</th><th>Valor</th></tr>` +
        r.det.map((x) => `<tr><td>${esc(x.n)}</td><td>${R(x.v)}</td></tr>`).join("") + `<tr class="total"><td>Total da fatura</td><td>${R(r.valor)}</td></tr></table>`).join("") : `<p class="muted">Sem cobranças do PicPay neste mês.</p>`) +
      `<p class="muted small">Cartão de terceiros: você não paga nada, só acompanha o que a pessoa tem que pagar.</p></div>`;
    el.hidden = false;
  }
  document.addEventListener("click", (e) => { const a = e.target.closest && e.target.closest("[data-pp]"); if (a) { e.preventDefault(); abrirPicPay(a.dataset.pp); } });
  function serieItem(key) {
    const [tp, desc] = [key.slice(0, 1), key.slice(2)];
    const rg = DATA.meses;
    if (tp === "F") { const f = DATA.fixos.find((x) => x.desc === desc); return { obj: f, tipo: "Conta fixa", vals: rg.map((k) => (ativo(f, k) ? f.valor : 0)), meu: rg.map((k) => (ativo(f, k) ? f.custo : 0)) }; }
    if (tp === "P") { const d = DATA.dividas.find((x) => x.key === desc); return { obj: d, tipo: "Parcelamento", vals: rg.map((k) => (ativo(d, k) ? d.valor : 0)), meu: rg.map((k) => (ativo(d, k) ? d.custo : 0)) }; }
    const ls = DATA.lanc.filter((x) => x.desc === desc); const on = (l, k) => l.ini && l.ini <= k && l.fim >= k;
    return { obj: ls[0], tipo: "Lançamento", vals: rg.map((k) => ls.reduce((s, l) => s + (on(l, k) ? l.valor : 0), 0)), meu: rg.map((k) => ls.reduce((s, l) => s + (on(l, k) ? l.custo : 0), 0)) };
  }

  // ---------- gráficos ----------
  const charts = {};
  const pal = () => [css("--s1"), css("--s2"), css("--s3"), css("--s4"), css("--s5"), css("--s6")];
  function baseOpts(stacked, fmtFn, extra = {}) {
    const ink = css("--ink2"), line = css("--grid") || css("--line");
    const o = Object.assign({
      responsive: true, maintainAspectRatio: false, animation: { duration: 250 }, interaction: { mode: "index", intersect: false },
      plugins: {
        legend: { position: "top", labels: { color: ink, boxWidth: 10, boxHeight: 10, usePointStyle: true, pointStyle: "rectRounded", padding: 14 } },
        tooltip: { backgroundColor: css("--tip") || "rgba(8,20,40,.92)", titleColor: "#fff", bodyColor: "#e6eefb", borderColor: css("--accent"), borderWidth: 1, padding: 10, cornerRadius: 10, boxPadding: 4, callbacks: { label: (c) => " " + c.dataset.label + ": " + fmtFn(c.raw) } },
        datalabels: { color: stacked ? "#fff" : ink, font: { size: 10, weight: "600" }, anchor: stacked ? "center" : "end", align: stacked ? "center" : "end", offset: 1, clamp: true,
          formatter: (v) => (v == null || Math.abs(v) < 0.005 ? "" : fmtFn(v)),
          display: (c) => { const v = c.dataset.data[c.dataIndex]; if (!v) return false; if (!stacked) return true;
            const max = Math.max(...c.chart.data.datasets.flatMap((d) => d.data.map((x) => Math.abs(x || 0)))); return Math.abs(v) > max * 0.06; } },
      },
      scales: { x: { stacked, grid: { display: false }, ticks: { color: ink } },
        y: { stacked, grid: { color: line }, border: { display: false }, ticks: { color: ink, callback: (v) => fmtFn(v) } } },
    }, extra);
    if (o.indexAxis === "y") { o.scales.y.ticks = { color: ink, autoSkip: false }; o.scales.x.ticks = { color: ink, callback: (v) => fmtFn(v) }; o.scales.x.grid = { color: line }; o.scales.y.grid = { display: false }; o.layout = { padding: { right: 60 } }; }
    return o;
  }
  function draw(id, type, labels, datasets, opts) {
    if (charts[id]) charts[id].destroy(); charts[id] = new Chart($(id), { type, data: { labels, datasets }, options: opts });
    charts[id]._raw = { type, labels, datasets, opts };
    const box = $(id).parentElement;
    if (!box.querySelector(".zoom")) { const b = document.createElement("button"); b.className = "zoom"; b.type = "button"; b.title = "Ampliar gráfico"; b.setAttribute("aria-label", "Ampliar gráfico"); b.textContent = "⤢"; b.addEventListener("click", (e) => { e.stopPropagation(); abrirZoom(id); }); box.appendChild(b); }
    $(id).onclick = () => abrirZoom(id);
    return charts[id];
  }
  let zoomChart = null;
  function fecharZoom() { if (zoomChart) { zoomChart.destroy(); zoomChart = null; } const o = document.querySelector(".zoomov"); if (o) o.remove(); document.body.style.overflow = ""; }
  function abrirZoom(id) {
    const src = charts[id]; if (!src || !src._raw) return; fecharZoom(); const raw = src._raw;
    const card = $(id).closest(".card"); const titulo = card && card.querySelector("h2") ? card.querySelector("h2").textContent : "Gráfico";
    const fonte = card && card.dataset.fonte ? card.dataset.fonte.split("|") : null;
    const ov = document.createElement("div"); ov.className = "zoomov"; ov.setAttribute("role", "dialog"); ov.setAttribute("aria-modal", "true");
    ov.innerHTML = `<div class="zh"><h3>${esc(titulo)}</h3><div class="zh-a">${fonte ? `<button class="btn ghost" type="button" id="zFonte">Ver detalhes em ${esc(NOME_ABA[fonte[0]] || "outra aba")} ›</button>` : ""}<button class="btn" type="button" id="zClose">Fechar ✕</button></div></div><div class="dica">Dica: gire o celular para ver o gráfico maior.</div><div class="zb"><div class="zc"><canvas id="zCanvas"></canvas></div></div>`;
    document.body.appendChild(ov); document.body.style.overflow = "hidden";
    $("zClose").addEventListener("click", fecharZoom);
    if (fonte) $("zFonte").addEventListener("click", () => { fecharZoom(); vaiPara(fonte[0], fonte[1]); });
    const horiz = raw.opts.indexAxis === "y", n = raw.labels.length, zc = ov.querySelector(".zc");
    if (horiz) zc.style.height = Math.max(ov.querySelector(".zb").clientHeight - 24, n * 30 + 80) + "px";
    else if (raw.type !== "doughnut") { const minW = n * 48; if (minW > zc.clientWidth) zc.style.width = minW + "px"; }
    const data = { labels: raw.labels.slice(), datasets: raw.datasets.map((d) => Object.assign({}, d, { data: d.data.slice() })) };
    const opts = Object.assign({}, raw.opts, { maintainAspectRatio: false, animation: false });
    opts.plugins = Object.assign({}, raw.opts.plugins, { legend: Object.assign({}, raw.opts.plugins.legend, { display: true }), datalabels: Object.assign({}, raw.opts.plugins.datalabels, { font: { size: 12, weight: "600" }, display: (c) => !!c.dataset.data[c.dataIndex] }) });
    zoomChart = new Chart($("zCanvas"), { type: raw.type, data, options: opts });
  }
  document.addEventListener("keydown", (e) => { if (e.key === "Escape") fecharZoom(); });
  // barras com degradê (cor cheia no topo, mais clara na base)
  const grad = (color) => (ctx) => { const ch = ctx.chart, ar = ch.chartArea; if (!ar || typeof color !== "string" || !/^#[0-9a-f]{6}$/i.test(color)) return color;
    const h = ch.options.indexAxis === "y", g = h ? ch.ctx.createLinearGradient(ar.left, 0, ar.right, 0) : ch.ctx.createLinearGradient(0, ar.bottom, 0, ar.top);
    g.addColorStop(0, color + "70"); g.addColorStop(1, color); return g; };
  const ds = (label, data, color, extra = {}) => Object.assign({ label, data, backgroundColor: typeof color === "string" && !("fill" in extra) && extra.type !== "line" ? grad(color) : color, borderColor: color, borderWidth: 0, borderRadius: 7, borderSkipped: "start", maxBarThickness: 42,
    pointBackgroundColor: color, pointBorderColor: css("--surface-solid") || "#fff", pointBorderWidth: 2, pointRadius: 3.5, pointHoverRadius: 6 }, extra);

  // ---------- render ----------
  function renderAll() { if (!DATA) return; resumoFiltros(); renderTopo(); document.querySelectorAll(".mesSel").forEach((e) => (e.textContent = lab(F.mes)));
    if (!SIM) SIM = simLoad();
    if (TAB === "sim") renderSim(); else if (TAB === "ferias") renderFerias(); else if (TAB === "fgts") renderFgts(); else if (TAB === "docs") renderDocs(); else if (TAB === "geral") renderResumo(F.mes); else { renderMinha(F.mes); renderGeral(); renderDividas(); renderMetas(); renderFluxoDia(F.mes); renderObjetivos(F.mes); }
    document.body.dataset.aba = TAB;
    renderSimBanner(); setTimeout(() => { exportaTudo(); rotulaTabelas(); }, 0); }

  function renderTopo() {
    const ms = DATA.meses.filter((k) => DATA.plano[k] && k >= REF.mes).slice(0, 12); if (ms.length < 2) return;
    const v = ms.map((k) => DATA.plano[k].reservaAc || 0), W = 160, H = 40, mn = Math.min(0, ...v), mx = Math.max(...v) || 1;
    const pts = v.map((y, n) => [(n / (v.length - 1)) * W, H - 3 - ((y - mn) / (mx - mn || 1)) * (H - 6)]);
    const d = pts.map((p, n) => (n ? "L" : "M") + p[0].toFixed(1) + " " + p[1].toFixed(1)).join(" ");
    const iRef = ms.indexOf(REF && ms.includes(REF.mes) ? REF.mes : ms[0]), pr = pts[Math.max(0, iRef)];
    $("topSpark").innerHTML = `<div><div class="l">Conta + reserva</div><div class="v">${R0(v[v.length - 1])}</div><div class="l">se respeitar o limite até ${lab(ms[ms.length - 1])}</div></div>
      <svg viewBox="-3 -3 ${W + 6} ${H + 6}" width="${W}" height="${H}" aria-hidden="true"><path d="${d} L${W} ${H} L0 ${H} Z" fill="currentColor" opacity=".12"/><path d="${d}" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/><circle cx="${pr[0]}" cy="${pr[1]}" r="3.2" fill="currentColor"/></svg>`;
    $("topSpark").hidden = false;
  }
  function dataSalario(k) { if (!k) return null; const [y, m] = k.split("-").map(Number); return quintoDiaUtil(y, m - 1, new Set(DATA.feriados || [])); }
  function renderCabe(k) {
    // cada parcela usa o limite do mês em que cai: débito em k usa k; cartão começa na fatura seguinte (ou na de k, até o fechamento)
    const box = $("cabeCard"), h = new Date(), ini = k === mesAtual() && DATA.fechamento && h.getDate() <= DATA.fechamento ? k : addM(k, 1);
    const livre = (m, parc) => { const x = mesRes(m); return !x ? 0 : parc ? (DATA.div[m] || {}).livre || 0 : x.ainda; };
    const ms = []; for (let j = 0; j < 6; j++) { const m = addM(ini, j); if (idx(m) < 0) break; ms.push(m); }
    if (!ms.length) { box.hidden = true; return; } box.hidden = false;
    const val = parseFloat($("cabeValor").value) || 0;
    $("cabeInfo").textContent = "À vista usa o que ainda dá para gastar no mês (no cartão, o mês da fatura). Parcelada só cabe no dinheiro livre de cada mês, depois dos gastos e da reserva, porque vira dívida fixa. Enquanto valer o plano reduzido, o ideal é não parcelar nada novo.";
    const opts = [{ nome: "Débito ou Pix", n: 1, ms: [k] }].concat(ms.map((_, j) => ({ nome: (j + 1) + "x no cartão", n: j + 1, ms: ms.slice(0, j + 1) })));
    $("cabeTbl").innerHTML = `<tr><th>Forma</th><th>Compra máxima</th>${val ? "<th>Sua compra</th><th>Cabe?</th><th>Sobra no mês mais apertado</th>" : "<th>Mês que limita</th>"}</tr>` + opts.map((o) => {
      const lim = o.ms.reduce((a, m) => (livre(m, o.n > 1) < livre(a, o.n > 1) ? m : a), o.ms[0]), max = livre(lim, o.n > 1) * o.n;
      if (!val) return `<tr><td>${o.nome}</td><td class="big3">${R(max)}</td><td class="muted">${lab(lim)}</td></tr>`;
      const parc = val / o.n, sobra = livre(lim, o.n > 1) - parc, ok = sobra >= -0.005;
      return `<tr class="${ok ? "ok" : "no"}"><td>${o.nome}</td><td>${R(max)}</td><td class="big3">${o.n === 1 ? R(val) : o.n + " × " + R(parc)}</td><td class="${ok ? "pos" : "neg"}">${ok ? "Cabe" : "Não cabe"}</td><td class="${sobra < 0 ? "neg" : ""}">${R(sobra)}</td></tr>`; }).join("");
    const all = [...new Set([k].concat(ms))];
    $("cabeMeses").innerHTML = `<tr><th>Mês</th>${all.map((m) => `<th>${lab(m)}</th>`).join("")}</tr><tr><td>Ainda dá para gastar</td>${all.map((m) => `<td><b>${R(livre(m))}</b></td>`).join("")}</tr><tr><td>Livre para parcelar</td>${all.map((m) => `<td><b>${R(livre(m, true))}</b></td>`).join("")}</tr>`;
  }
  function renderFormas() { const el = $("formas"); if (el) { el.innerHTML = ""; el.hidden = true; } }

  function renderGeral(onlyHero) {
    const k = F.mes, i = idx(k), p = DATA.plano[k] || {}, pr = DATA.proj, pct = F.unid === "pct";
    const real = DATA.tipo[i] === "Realizado";
    $("hTag").innerHTML = real ? '<span class="tag">realizado</span>' : '<span class="tag prev">previsto</span>';
    $("hMes").textContent = lab(k);
    const mr = mesRes(k);
    $("hRestante").textContent = R(mr.ainda); $("hRestante").classList.toggle("neg", mr.ainda <= 0.005);
    { const sd = simDelta(k); if (sd && Math.abs(sd.d) > 0.005) $("hTag").innerHTML += ` <span class="tag sim">🧪 com simulação: ${R(Math.max(0, mr.ainda + sd.d))}</span>`; }
    const uso = mr.limite ? mr.usado / mr.limite : 1; $("hBar").style.width = Math.min(100, uso * 100) + "%"; $("hBar").classList.toggle("over", uso > 1);
    $("hResumo").innerHTML = `Limite de ${lab(k)}: <b>${R(mr.limite)}</b> (${(DATA.div[k] || {}).n ? "plano reduzido: " : ""}até ${P((DATA.div[k] || {}).pL || DATA.pctLimite)} da renda, depois de garantir os ${P((DATA.div[k] || {}).pR || DATA.pct)} da reserva, para débito, Pix e cartão à vista juntos).<br>Já usado: ${R(mr.usado)} em gastos no débito, Pix e cartão à vista.<br>` +
      (mr.sobra < -0.005 ? `Neste mês faltam ${R(-mr.sobra)} para pagar as contas, então o limite é zero.` : `Depois das contas sobram ${R(mr.sobra)}. O que você ainda pode gastar nunca passa disso.`);
    const ent = pr.entradas[i] || 0;
    renderCabe(k); renderFormas(k); renderRend(k); renderSaude(k); renderRitmo(k); renderLimites(k); renderVR();
    const kp = [
      ["Limite do mês", R(mr.limite), "até " + P((DATA.div[k] || {}).pL || DATA.pctLimite) + " da renda, depois da reserva"],
      ["VR / Flash do mês", R(p.vr || pr.vr[i]), "usado nas compras do supermercado"],
      ["Limite do Inter a configurar", R(p.limite), "fatura de " + lab(p.fatura) + ": " + R(p.faturaInter)],
      ["Sobra estimada do mês", R(pr.sobra[i]), "antes das compras novas", pr.sobra[i] < 0 ? "neg" : ""],
      ["Renda comprometida", P(ent ? pr.comprom[i] / ent : 0), "fixos + parcelas: " + R(pr.comprom[i])],
      ["Vai para a reserva (se gastar o limite)", R(p.reserva), P(p.meta ? (p.reserva || 0) / p.meta : 0) + " da meta de " + R0(p.meta) + " (" + P(DATA.pct) + ")", (p.reserva || 0) < 0 ? "neg" : ""],
    ];
    $("kpis").innerHTML = kp.map(([l, v, s, c]) => `<div class="kpi"><div class="l">${l}</div><div class="v ${c || ""}">${v}</div><div class="s">${s}</div></div>`).join("");
    if (onlyHero) return;

    // item filtrado
    const rg = range(), L = rg.map(lab), ix = rg.map(idx), cor = pal();
    if (F.item) {
      const si = serieItem(F.item), o = si.obj || {}; $("itemCard").hidden = false;
      $("itemTitulo").textContent = si.tipo + ": " + F.item.slice(2);
      const extra = si.tipo === "Parcelamento" ? (() => { const inf = dividaInfo(o, k); return (inf.atual ? " · parcela " + inf.atual : "") + (o.fim ? " · última em " + lab(o.fim) : " · sem data de fim"); })() : o.dia ? " · vence dia " + o.dia : "";
      $("itemInfo").textContent = (o.paga || "") + (o.cat ? " · " + o.cat : "") + extra;
      const reb = si.vals[i] - si.meu[i];
      $("itemKpis").innerHTML = [["Valor em " + lab(k), R(si.vals[i])], ["Meu custo", R(si.meu[i])], ["Reembolso de terceiros", R(reb)], ["% das entradas do mês", P(ent ? si.vals[i] / ent : 0)], ["Total no período do gráfico", R(ix.reduce((s, j) => s + si.vals[j], 0))]]
        .map(([l, v]) => `<div class="kpi"><div class="l">${l}</div><div class="v">${v}</div></div>`).join("");
      draw("cItem", "bar", L, [ds("Valor cheio", ix.map((j) => si.vals[j]), cor[0]), ds("Meu custo", ix.map((j) => si.meu[j]), cor[2])], baseOpts(false, (v) => R0(v)));
    } else $("itemCard").hidden = true;

    // estimativa
    const pc = (v) => (ent ? P(v / ent) : "—");
    const lin = [["Salário e extras", pr.renda[i]], ["13º salário", pr.d13[i]], ["Férias", pr.ferias[i]], ["Ajuste pós-férias", pr.ajuste[i]], ["Reembolsos de terceiros", pr.reemb[i]]]
      .filter(([, v]) => v).map(([t, v]) => `<tr><td>${/^Salário/.test(t) ? lkDoc("Salário", k, t) : t}</td><td>${R(v)}</td><td>${pc(v)}</td></tr>`).join("");
    const sai = [["Contas fixas", pr.fixos[i]], ["Parcelas", pr.parcelas[i]], ["Outras cobranças e compras", pr.variaveis[i]]].map(([t, v]) => `<tr><td>${t}</td><td class="neg">${R(v)}</td><td>${pc(-v)}</td></tr>`).join("");
    const fat = Object.entries(DATA.faturas).filter(([c]) => passaForma(c)).map(([c, v]) => `<tr><td>Fatura ${esc(c)}</td><td>${R(v[i])}</td><td>${pc(v[i])}</td></tr>`).join("");
    $("tEstimativa").innerHTML = `<tr><th>${lab(k)} ${real ? '<span class="tag">realizado</span>' : '<span class="tag prev">previsto</span>'}</th><th>Valor</th><th class="pc">% das<br>entradas</th></tr>` + lin +
      `<tr class="total"><td>Entradas</td><td>${R(ent)}</td><td>${ent ? "100%" : "—"}</td></tr>` + sai +
      `<tr class="total"><td>Sobra do mês</td><td class="${pr.sobra[i] < 0 ? "neg" : "pos"}">${R(pr.sobra[i])}</td><td>${pc(pr.sobra[i])}</td></tr>` +
      (fat ? `<tr><td colspan="3" class="muted small" style="text-align:left">Faturas (já dentro das saídas)</td></tr>` + fat : "");

    // reserva
    const metaOk = rg.filter((m) => { const q = DATA.plano[m] || {}; return q.meta && q.reserva >= q.meta - 0.01; }).length;
    const ultimo = DATA.meses[idx(F.ate)], pu = DATA.plano[ultimo] || {};
    const aporte = p.reserva || 0, apPct = p.meta ? aporte / p.meta : 0;
    $("reserva").innerHTML = `<div class="kpis" style="grid-template-columns:repeat(auto-fit,minmax(150px,1fr))">
        <div class="kpi"><div class="l">Reserva hoje</div><div class="v">${R(DATA.reservaInformada)}</div></div>
        <div class="kpi"><div class="l">Prevista no fim de ${lab(k)}</div><div class="v">${R(p.reservaAc)}</div></div>
        <div class="kpi"><div class="l">Prevista em ${lab(ultimo)}</div><div class="v">${R(pu.reservaAc)}</div></div></div>
      <div class="meter"><div class="t"><span>Aporte de ${lab(k)}: ${R(aporte)}</span><span>${P(apPct)} da meta</span></div>
      <div class="bar"><span style="width:${Math.max(0, Math.min(100, apPct * 100))}%;background:${apPct >= 0.999 ? css("--good") : css("--s4")}"></span></div></div>
      <p class="${metaOk === rg.length ? "icon-ok" : "icon-warn"}">${metaOk} de ${rg.length} meses do período batem a meta de ${P(DATA.pct)} do salário líquido (${R0(p.meta)} em ${lab(k)}). O que não for gasto no mês também vai para a reserva.</p>`;

    // gráficos
    const den = (j) => (pct ? DATA.proj.entradas[j] || 1 : 1);
    const conv = (arr) => arr.map((v, n) => (v == null ? null : pct ? v / den(ix[n]) : v));
    const fmt = pct ? (v) => P(v) : (v) => R0(v);
    const sel = rg.indexOf(k), hl = (c) => rg.map((_, n) => (n === sel ? c : c + "B3"));
    const pv = (f) => rg.map((m) => (DATA.plano[m] || {})[f] || 0);
    draw("cGastar", "bar", L, [ds("Já usado", conv(rg.map((m) => (mesRes(m) || {}).usado || 0)), hl(cor[2])), ds("Ainda dá para gastar", conv(rg.map((m) => (mesRes(m) || {}).ainda || 0)), hl(cor[0])), ds("VR / Flash", conv(pv("vr")), hl(cor[3]))], baseOpts(true, fmt));
    draw("cReserva", "line", L, [ds("Conta + reserva", pv("reservaAc"), cor[0], { fill: false, tension: 0.2, borderWidth: 2, pointRadius: 4, pointBackgroundColor: cor[0] })], baseOpts(false, (v) => R0(v)));
    draw("cAporte", "bar", L, [ds("Vai para a reserva", pv("reserva"), hl(cor[2])), { type: "line", label: "Meta (" + P(DATA.pct) + " do líquido)", data: pv("meta"), borderColor: css("--muted"), borderDash: [6, 4], borderWidth: 2, pointRadius: 0, datalabels: { display: false } }], baseOpts(false, (v) => R0(v)));
    draw("cLimite", "bar", L, [ds("Limite a configurar", pv("limite"), hl(cor[0])), ds("Fatura que vai chegar", pv("faturaInter"), hl(cor[1]))], baseOpts(false, (v) => R0(v)));
    const cards = Object.keys(DATA.faturas).filter(passaForma);
    draw("cFaturas", "bar", L, cards.map((c, n) => ds(c, conv(ix.map((j) => DATA.faturas[c][j])), cor[n % 6])), baseOpts(true, fmt));
    const pos = (a) => ix.map((j) => Math.abs(a[j]));
    draw("cRenda", "bar", L, [ds("Contas fixas", conv(pos(pr.fixos)), cor[0]), ds("Parcelas", conv(pos(pr.parcelas)), cor[1]), ds("Outras cobranças e compras", conv(pos(pr.variaveis)), cor[2]), ds("Sobra", conv(ix.map((j) => Math.max(0, pr.sobra[j]))), cor[3])], baseOpts(true, fmt));
    draw("cSobra", "bar", L, [ds("Sobra do mês", ix.map((j) => pr.sobra[j]), ix.map((j, n) => (pr.sobra[j] < 0 ? css("--bad") : n === sel ? cor[0] : cor[0] + "B3")))], baseOpts(false, (v) => R0(v)));
    // categorias: realizado do mês se houver; senão, meu custo previsto (fixos + parcelas) por categoria
    const ci = DATA.cat.meses.indexOf(k); let cats, nota;
    const realCats = ci >= 0 ? Object.entries(DATA.cat.itens).map(([n, o]) => [n, num(o.vals[ci])]).filter(([, v]) => v > 0.005) : [];
    if (realCats.length) { cats = realCats; nota = `Realizado em ${lab(k)}, já sem reembolsos.`; }
    else { const m = {}; DATA.fixos.filter((f) => ativo(f, k)).forEach((f) => (m[f.cat] = (m[f.cat] || 0) + f.custo)); DATA.dividas.filter((d) => ativo(d, k)).forEach((d) => (m[d.cat] = (m[d.cat] || 0) + d.custo));
      DATA.lanc.filter((l) => l.ini && l.ini <= k && l.fim >= k).forEach((l) => (m[l.cat || "Outros"] = (m[l.cat || "Outros"] || 0) + l.custo));
      cats = Object.entries(m).filter(([, v]) => v > 0.005); nota = `Previsto para ${lab(k)}: contas fixas, parcelas e lançamentos (meu custo, sem reembolsos).`; }
    cats.sort((a, b) => b[1] - a[1]); $("catNota").textContent = nota;
    const cc = draw("cCat", "bar", cats.map((c) => c[0]), [ds(pct ? "% das entradas" : "Meu custo", cats.map((c) => (pct ? c[1] / (ent || 1) : c[1])), cor[0])], baseOpts(false, fmt, { indexAxis: "y" }));
    cc.options.plugins.legend.display = false; cc.update();
  }

  function statusReceber(k, rc) {
    const n = (t) => txt(t).toLowerCase().replace(/\s+/g, " "), pool = DATA.recItens.filter((r) => r.mes === k).map((r) => Object.assign({ resto: r.valor }, r));
    rc.forEach((r) => { let pago = 0, dt = ""; pool.filter((p) => n(p.pessoa) === n(r.pessoa) && n(p.item) === n(r.base) && p.resto > 0.004).forEach((p) => { const u = Math.min(p.resto, r.valor - pago); if (u > 0) { p.resto -= u; pago += u; dt = dt || p.data; } });
      r.pago = pago; r.dataPago = dt; r.st = pago >= r.valor - 0.1 ? "pago" : pago > 0.004 ? "parcial" : "pendente"; });
    return pool.filter((p) => p.resto > 0.015);
  }
  function renderCompras(k, tid, rid) {
    let lc = DATA.lanc.filter((l) => l.data.slice(0, 7) === k && passaForma(l.paga));
    if (F.item && F.item.startsWith("L|")) lc = lc.filter((l) => l.desc === F.item.slice(2));
    lc.sort((a, b) => (a.data < b.data ? 1 : -1));
    const cart = lc.filter((l) => DATA.cartoes.includes(l.paga)), vr = lc.filter((l) => l.paga === "VR"), out = lc.filter((l) => !DATA.cartoes.includes(l.paga) && l.paga !== "VR");
    const sm = (a) => a.reduce((s, l) => s + l.total, 0);
    $(rid).textContent = lc.length ? `${lc.length} compra(s) em ${lab(k)} · cartão ${R(sm(cart))} · Flash ${R(sm(vr))}${out.length ? " · Pix/débito " + R(sm(out)) : ""}` : "Nenhuma compra lançada neste mês.";
    const cai = (l) => l.paga === "VR" ? "Flash (na hora)" : DATA.cartoes.includes(l.paga) ? "fatura de " + lab(l.ini) + (l.parcelado ? " até " + lab(l.fim) : "") : "na hora";
    $(tid).innerHTML = `<tr><th>Compra</th><th>Data</th><th>Forma</th><th>Categoria</th><th>Valor</th><th>Parcelas</th><th>Cai em</th></tr>` +
      lc.map((l) => `<tr><td>${esc(l.desc)}</td><td>${l.data.split("-").reverse().slice(0, 2).join("/")}</td><td>${esc(l.paga === "VR" ? "Flash (VR)" : l.paga)}</td><td>${esc(l.cat)}</td><td>${R(l.total)}</td><td>${l.parcelado ? l.n + "x de " + R(l.valor) : "à vista"}</td><td>${cai(l)}</td></tr>`).join("");
  }
  function renderDividas() {
    const k = F.mes, i = idx(k), ent = DATA.proj.entradas[i] || 0, cor = pal();
    // a receber
    renderRecPessoaSel();
    let rc = receber(k).filter((r) => passaPessoa(r.pessoa)); if (F.cartao) rc = rc.filter((r) => r.origem.includes(F.cartao) || (F.cartao.startsWith("Conta") && r.origem === "Conta fixa"));
    const porPessoa = {}; rc.forEach((r) => (porPessoa[r.pessoa] = (porPessoa[r.pessoa] || 0) + r.valor));
    $("rResumo").textContent = Object.entries(porPessoa).map(([p, v]) => p + ": " + R(v)).join(" · ") || "nada a receber";
    rc.sort((a, b) => a.pessoa.localeCompare(b.pessoa) || (a.quando || 0) - (b.quando || 0));
    const sobras = statusReceber(k, rc).filter((s) => passaPessoa(s.pessoa));
    rc.sort((a, b) => (a.st === "pago") - (b.st === "pago") || a.pessoa.localeCompare(b.pessoa) || (a.quando || 0) - (b.quando || 0));
    const tag = (r) => r.st === "pago" ? `<span class="tag good">Pago${r.dataPago ? " " + r.dataPago.split("-").reverse().slice(0, 2).join("/") : ""}</span>` : r.st === "parcial" ? `<span class="tag">Parcial: falta ${R(r.valor - r.pago)}</span>` : `<span class="tag bad">Pendente</span>`;
    const tot = {}; rc.forEach((r) => { const o = tot[r.pessoa] || (tot[r.pessoa] = { v: 0, p: 0 }); o.v += r.valor; o.p += r.pago; });
    $("rResumo").textContent = Object.entries(tot).map(([p, o]) => `${p}: recebido ${R(o.p)} · falta ${R(Math.max(0, o.v - o.p))}`).join("  |  ") || "nada a receber";
    $("tReceber").innerHTML = `<tr><th>Item</th><th>Pessoa</th><th>Origem</th><th>Valor</th><th>Receber até</th><th>Situação</th></tr>` +
      rc.map((r) => `<tr class="${r.st === "pago" ? "fora" : ""}"><td>${r.det ? `<a class="pp-link" data-pp="${k}">${esc(r.item)} ▾</a>` : esc(r.item)}</td><td>${esc(r.pessoa)}</td><td>${esc(r.origem)}</td><td>${R(r.valor)}</td><td>${r.quando ? fmtD(r.quando) : "—"}</td><td>${tag(r)}</td></tr>`).join("") +
      Object.entries(tot).map(([p, o]) => `<tr class="total"><td>Total ${esc(p)}</td><td></td><td></td><td>${R(o.v)}</td><td></td><td>${o.p >= o.v - 0.015 ? '<span class="tag good">Tudo pago</span>' : '<span class="tag bad">Falta ' + R(o.v - o.p) + "</span>"}</td></tr>`).join("") +
      (sobras.length ? `<tr><td colspan="6" class="muted small" style="text-align:left">Recebido sem item correspondente: ${sobras.map((s) => esc(s.pessoa) + " " + R(s.resto) + " (" + esc(s.item) + ")").join(", ")}</td></tr>` : "");
    // fixos
    let fx = DATA.fixos.filter((f) => ativo(f, k) && passaForma(f.paga));
    if (F.reemb === "com") fx = fx.filter((f) => f.r1 + f.r2 > 0); else if (F.reemb === "sem") fx = fx.filter((f) => !(f.r1 + f.r2));
    const selItem = F.item && F.item.startsWith("F|") ? F.item.slice(2) : null;
    const tv = fx.reduce((s, f) => s + f.valor, 0), tm = fx.reduce((s, f) => s + f.custo, 0);
    $("fResumo").textContent = `${fx.length} contas · ${R(tv)} no total · minha parte ${R(tm)} (${P(ent ? tm / ent : 0)} das entradas)`;
    $("tFixos").innerHTML = `<tr><th>Conta</th><th>Categoria</th><th>Paga com</th><th>Valor</th><th>Divisão</th><th>Minha parte</th><th>Vence</th></tr>` +
      fx.map((f) => `<tr class="${f.desc === selItem ? "sel" : ""}"><td>${lkDoc(f.desc, k, esc(f.desc))}</td><td>${esc(f.cat)}</td><td>${esc(f.paga)}</td><td>${R(f.valor)}</td><td>${f.r1 + f.r2 ? [f.r1 ? esc(f.q1) + " " + R(f.r1) : "", f.r2 ? esc(f.q2) + " " + R(f.r2) : ""].filter(Boolean).join(" + ") : "—"}</td><td>${R(f.custo)}</td><td>${f.dia ? "dia " + f.dia : "—"}</td></tr>`).join("") +
      `<tr class="total"><td>Total</td><td></td><td></td><td>${R(tv)}</td><td>${R(tv - tm)}</td><td>${R(tm)}</td><td></td></tr>`;
    // parcelamentos
    let dv = DATA.dividas.concat(DATA.lanc.filter((l) => l.parcelado && l.fim).map((l) => ({ desc: l.desc, compra: l.data, paga: l.paga, valor: l.valor, custo: l.custo, r1: l.r1, r2: l.r2, q1: l.q1, q2: l.q2, ini: l.ini, fim: l.fim, totalParc: l.n, key: "L|" + l.desc }))).map((d) => Object.assign({}, d, dividaInfo(d, k))).filter((d) => d.ativa || d.rest || !d.fim).filter((d) => passaForma(d.paga));
    if (F.reemb === "com") dv = dv.filter((d) => d.r1 + d.r2 > 0); else if (F.reemb === "sem") dv = dv.filter((d) => !(d.r1 + d.r2));
    if (F.divida === "ativas") dv = dv.filter((d) => d.ativa); else if (F.divida === "3m") dv = dv.filter((d) => d.ativa && d.fim && diffM(k, d.fim) <= 2);
    if (F.item && F.item.startsWith("P|")) dv = dv.filter((d) => d.key === F.item.slice(2));
    dv.sort((a, b) => ((a.fim || "9999") < (b.fim || "9999") ? -1 : (a.fim || "9999") > (b.fim || "9999") ? 1 : b.valor - a.valor));
    const act = dv.filter((d) => d.ativa); const tMes = act.reduce((s, d) => s + d.valor, 0), tCusto = act.reduce((s, d) => s + d.custo, 0), tPagar = dv.reduce((s, d) => s + (d.aPagar || 0), 0);
    $("dResumo").textContent = `${dv.length} parcelamentos · em ${lab(k)}: ${R(tMes)} na fatura, ${R(tCusto)} é minha parte`;
    const divis = (d) => { const a = []; if (d.r1) a.push(esc(d.q1) + ": " + R(d.r1) + "/parcela" + (d.rest ? " · " + R(d.r1 * d.rest) + " a receber" : "")); if (d.r2) a.push(esc(d.q2) + ": " + R(d.r2) + "/parcela" + (d.rest ? " · " + R(d.r2 * d.rest) + " a receber" : "")); return a.join("<br>") || "—"; };
    $("tDividas").innerHTML = `<tr><th>Compra</th><th>Cartão</th><th>Parcela</th><th>Minha parte</th><th>Pagas</th><th>Última</th><th>Ainda a pagar</th></tr>` +
      dv.map((d) => `<tr><td>${esc(nomeCurto(d.desc))}${d.r1 + d.r2 > 0.004 ? ` <small class="muted">divide com ${[d.r1 > 0.004 ? esc(d.q1) : "", d.r2 > 0.004 ? esc(d.q2) : ""].filter(Boolean).join(" e ")}</small>` : ""}</td><td>${esc(d.paga)}</td><td>${R(d.valor)}</td><td>${R(d.custo)}</td><td>${d.totalParc ? (d.pagas ?? "?") + " de " + d.totalParc : "—"}</td><td>${d.fim ? lab(d.fim) : "sem data"}</td><td>${d.aPagar == null ? "—" : R(d.aPagar)}</td></tr>`).join("") +
      `<tr class="total"><td>Total</td><td></td><td>${R(tMes)}</td><td>${R(tCusto)}</td><td></td><td></td><td>${R(tPagar)}</td></tr>`;
    const dvc = dv.filter((d) => d.aPagar).sort((a, b) => b.aPagar - a.aPagar).slice(0, 12);
    $("cDividas").parentElement.style.height = Math.max(260, dvc.length * 24 + 60) + "px";
    const ch = draw("cDividas", "bar", dvc.map((d) => { const t = d.desc.replace(" (a identificar)", "").replace(" — ", " · "); return (/fim /.test(t) ? t : t + " · até " + lab(d.fim)).slice(0, 50); }),
      [ds("Ainda a pagar", dvc.map((d) => d.aPagar), dvc.map((d) => cor[Math.max(0, DATA.cartoes.indexOf(d.paga)) % 6]))], baseOpts(false, (v) => R0(v), { indexAxis: "y", animation: false }));
    ch.options.plugins.legend.display = false; ch.update();
    renderCompras(k, "tLanc", "lResumo");
    renderContas(k); renderRecebidos(k); renderDevPessoa(k); renderExtrato(k); renderLibera(k); renderPrevReal();
  }

  // ---------- contas do mês: pago x pendente ----------
  const norm = (t) => txt(t).toLowerCase().replace(/\s+/g, " ");
  function contasMes(k) {
    const j = idx(k), out = [];
    DATA.fixos.filter((f) => ativo(f, k) && f.valor > 0 && !DATA.cartoes.includes(f.paga) && f.paga !== "VR").forEach((f) => out.push({ nome: f.desc, valor: f.valor, dia: f.dia, tipo: "Conta" }));
    DATA.dividas.filter((d) => ativo(d, k) && d.valor > 0 && !DATA.cartoes.includes(d.paga) && d.paga !== "VR").forEach((d) => out.push({ nome: d.desc, valor: d.valor, dia: null, tipo: "Parcela" }));
    DATA.cartoes.forEach((c) => { const v = j >= 0 ? (DATA.faturas[c] || [])[j] || 0 : 0; if (v > 0.005) out.push({ nome: "Fatura " + c, valor: v, dia: DATA.venc[c], tipo: "Fatura" }); });
    const pg = DATA.pagos.filter((p) => p.mes === k), usados = new Set();
    out.forEach((o) => { const p = pg.find((x, n) => !usados.has(n) && norm(x.nome) === norm(o.nome)); if (p) { usados.add(pg.indexOf(p)); o.pago = p; } });
    pg.forEach((p, n) => { if (!usados.has(n) && !DATA.fixos.some((f) => norm(f.desc) === norm(p.nome))) out.push({ nome: p.nome, valor: p.valor, dia: null, tipo: "Outro", pago: p }); });
    return out;
  }
  function renderContas(k, pre = "c") {
    const cs = contasMes(k), pagas = cs.filter((c) => c.pago), pend = cs.filter((c) => !c.pago);
    const tP = pagas.reduce((s, c) => s + (c.pago.valor || c.valor), 0), tF = pend.reduce((s, c) => s + c.valor, 0), tot = tP + tF;
    $(pre + "Resumo").textContent = `${lab(k)} · ${pagas.length} de ${cs.length} pagas`;
    const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
    const venc = (c) => { const d = diaVenc(k, c.dia); if (!d) return "—"; const late = !c.pago && d < hoje; return `<span class="${late ? "neg" : ""}">${fmtD(d)}${late ? " (vencida)" : ""}</span>`; };
    $(pre + "Body").innerHTML = `<div class="kpis">
        <div class="kpi"><div class="l">Já pago</div><div class="v pos">${R(tP)}</div><div class="s">${pagas.length} conta(s)</div></div>
        <div class="kpi"><div class="l">Falta pagar</div><div class="v ${tF > 0.005 ? "neg" : ""}">${R(tF)}</div><div class="s">${pend.length} conta(s)</div></div></div>
      <div class="meter"><div class="t"><span>Pago</span><span>${P(tot ? tP / tot : 0)}</span></div><div class="bar"><span style="width:${tot ? (tP / tot) * 100 : 0}%;background:${css("--good")}"></span></div></div>
      <div class="tblwrap"><table class="tbl"><tr><th>Conta</th><th>Valor</th><th>Vence</th><th>Situação</th></tr>` +
      pend.concat(pagas).map((c) => `<tr class="clic" data-conta="${esc(c.nome)}" data-tipo="${c.tipo}" title="Ver evolução mês a mês"><td>${lkDoc(c.nome, k, esc(c.nome))} <span class="muted small">📈</span></td><td>${R(c.pago && c.pago.valor ? c.pago.valor : c.valor)}</td><td>${venc(c)}</td><td>${c.pago ? `<span class="tag good">Pago${c.pago.data ? " " + c.pago.data.split("-").reverse().slice(0, 2).join("/") : ""}</span>` : `<span class="tag bad">Pendente</span>`}</td></tr>`).join("") +
      `</table></div><p class="muted small">Conta com nome sublinhado tem documento: clique no nome para abrir. Clique em 📈 para ver a evolução mês a mês. Pagou? Lance na aba ENTRADA, tipo Paguei. Valores pendentes são os previstos.</p>`;
    $(pre + "Body").querySelectorAll("tr.clic").forEach((tr) => tr.addEventListener("click", (ev) => { if (!ev.target.closest("a")) abrirConta(tr.dataset.conta, tr.dataset.tipo, k); }));
  }
  // ---------- evolução de uma conta ----------
  const baseConta = (n) => txt(n).replace(/\s*\((jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)\/\d{2}\)$/i, "").trim();
  function serieConta(nome, tipo) {
    const b = baseConta(nome), nb = norm(b), energia = /luz|energia/i.test(b);
    const hist = (DATA.consumo || []).filter((x) => norm(baseConta(x.conta)) === nb);
    const meses = [...new Set(hist.map((x) => x.mes).concat(DATA.meses.filter((m) => m >= DATA.planIni)))].sort();
    return meses.map((m) => {
      let v = 0, real = false, est = false;
      if (m >= DATA.planIni) {
        if (tipo === "Fatura") { const card = nome.replace(/^Fatura /, ""); v = (DATA.faturas[card] || [])[idx(m)] || 0; const f = DATA.fats.find((x) => x.card === card && x.mes === m); real = !!(f && f.status === "Fechada"); est = !real; }
        else if (tipo === "Parcela") { const d = DATA.dividas.find((x) => x.desc === nome); if (d && ativo(d, m)) { v = d.valor; real = true; } }
        else { const fs = DATA.fixos.filter((f) => norm(baseConta(f.desc)) === nb && ativo(f, m));
          v = fs.reduce((s, f) => s + f.valor, 0); real = fs.some((f) => f.desc !== b); est = !real && /aluguel|condom|luz|energia/i.test(b); }
        const pg = DATA.pagos.find((p) => p.mes === m && norm(baseConta(p.nome)) === nb);
        if (pg && pg.valor) { v = pg.valor; real = true; est = false; }
      }
      const h = hist.find((x) => x.mes === m);
      if (h && h.valor) { v = h.valor; real = true; est = false; }
      return { m, v, real, est, kwh: energia && h && h.kwh ? h.kwh : null, ref: h ? h.ref : null };
    }).filter((x) => x.v > 0.004);
  }
  function abrirConta(nome, tipo, k) {
    fecharZoom();
    const s = serieConta(nome, tipo), energia = /luz|energia/i.test(nome), cor = pal();
    const ate = s.filter((x) => x.m <= addM(k, 3)); if (!ate.length) return;
    const pct = (a, b) => (a && b ? (b - a) / a : null);
    ate.forEach((x, n) => { const p = n ? ate[n - 1] : null; x.dv = p ? pct(p.v, x.v) : null; x.rk = x.kwh ? x.v / x.kwh : null;
      const pk = p && p.kwh ? p : null; x.dk = pk && x.kwh ? pct(pk.kwh, x.kwh) : null; x.drk = pk && x.rk ? pct(pk.v / pk.kwh, x.rk) : null; });
    const fP = (v) => (v == null ? "—" : (v > 0 ? "+" : "") + (v * 100).toFixed(1).replace(".", ",") + "%");
    const cl = (v) => (v == null ? "" : v > 0.0005 ? "neg" : v < -0.0005 ? "pos" : "");
    const reais = ate.filter((x) => x.real), ult = reais[reais.length - 1], pri = reais[0];
    const ov = document.createElement("div"); ov.className = "zoomov"; ov.setAttribute("role", "dialog"); ov.setAttribute("aria-modal", "true");
    const kpis = [["Último valor real", ult ? R(ult.v) : "—", ult ? lab(ult.m) : ""],
      ["Variação no último mês", fP(ult ? ult.dv : null), "em relação ao mês anterior"],
      ["Variação no período", pri && ult && pri !== ult ? fP(pct(pri.v, ult.v)) : "—", pri && ult ? lab(pri.m) + " → " + lab(ult.m) : ""],
      ["Média dos meses reais", reais.length ? R(reais.reduce((t, x) => t + x.v, 0) / reais.length) : "—", reais.length + " mês(es)"]];
    if (energia) { const ek = ate.filter((x) => x.kwh), ue = ek[ek.length - 1];
      kpis.push(["Consumo (último)", ue ? ue.kwh + " kWh" : "—", ue ? "variação " + fP(ue.dk) : "mande o kWh das contas"], ["Preço por kWh", ue ? "R$ " + ue.rk.toFixed(3).replace(".", ",") : "—", ue ? "variação " + fP(ue.drk) : ""]); }
    ov.innerHTML = `<div class="zh"><h3>${esc(baseConta(nome))} — evolução mês a mês</h3><button class="btn" type="button" id="zClose">Fechar ✕</button></div>
      <div class="zb"><h2 class="exp-tit">${esc(baseConta(nome))} — evolução mês a mês</h2><div class="kpis">${kpis.map(([l, v, sb]) => `<div class="kpi"><div class="l">${l}</div><div class="v ${/^[+-]/.test(v) ? cl(parseFloat(v.replace(",", ".").replace("%", ""))) : ""}">${v}</div><div class="s">${sb}</div></div>`).join("")}</div>
      ${energia ? `<h3 class="h3">Valor da conta (R$) x consumo (kWh)</h3>` : ""}<div class="chart"><canvas id="ctaC1"></canvas></div>${energia ? `<div id="ctaExp" class="cta-exp"></div><div id="ctaCemig" class="cemig"></div>` : ""}
      <div class="tblwrap"><table class="tbl"><tr><th>Mês</th><th>Valor</th><th>Variação</th><th>Tipo</th>${energia ? "<th>Referente a</th><th>kWh</th><th>Variação kWh</th><th>R$/kWh</th><th>Variação R$/kWh</th>" : ""}</tr>` +
      ate.map((x) => `<tr class="${x.m === k ? "sel" : ""}${energia && x.kwh ? " clic" : ""}" data-m="${x.m}"><td>${lkDoc(nome, x.m, lab(x.m))}</td><td>${R(x.v)}${x.est ? "*" : ""}</td><td class="${cl(x.dv)}">${fP(x.dv)}</td><td>${x.real ? "real" : "previsto"}</td>${energia ? `<td>${x.ref ? lab(x.ref) : "—"}</td><td>${x.kwh || "—"}</td><td class="${cl(x.dk)}">${fP(x.dk)}</td><td>${x.rk ? "R$ " + x.rk.toFixed(3).replace(".", ",") : "—"}</td><td class="${cl(x.drk)}">${fP(x.drk)}</td>` : ""}</tr>`).join("") +
      `</table></div><p class="muted small">Variação = comparação com o mês anterior (vermelho = subiu, verde = caiu). * = valor previsto/estimado.${energia ? " Consumo e contas antigas ficam na aba Histórico de contas da planilha." : ""}</p></div>`;
    document.body.appendChild(ov); document.body.style.overflow = "hidden"; $("zClose").addEventListener("click", fecharZoom);
    const zb = ov.querySelector(".zb"); zb.classList.add("exp-alvo"); setTimeout(() => poeExport(zb), 0);
    const L = ate.map((x) => lab(x.m)), o1 = baseOpts(false, (v) => R0(v));
    o1.scales.y1 = { position: "right", grid: { drawOnChartArea: false }, ticks: { color: css("--ink2"), callback: (v) => v + "%" } };
    if (!energia) draw("ctaC1", "bar", L, [ds("Valor", ate.map((x) => x.v), ate.map((x) => (x.real ? cor[0] : cor[0] + "66"))),
      { type: "line", label: "Variação %", data: ate.map((x) => (x.dv == null ? null : Math.round(x.dv * 1000) / 10)), yAxisID: "y1", borderColor: cor[1], backgroundColor: cor[1], borderWidth: 2, pointRadius: 4, tension: 0.2, spanGaps: true,
        datalabels: { align: "top", color: cor[1], formatter: (v) => (v == null ? "" : (v > 0 ? "+" : "") + String(v).replace(".", ",") + "%") } }], o1);
    if (energia) { const ek = ate.filter((x) => x.kwh), o2 = baseOpts(false, (v) => R0(v));
      o2.scales.y.title = { display: true, text: "Valor (R$)", color: cor[0] };
      const mx = Math.max(...ek.map((x) => x.kwh), 1);
      o2.scales.y1 = { position: "right", min: 0, suggestedMax: mx * 1.12, grid: { drawOnChartArea: false }, title: { display: true, text: "Consumo (kWh)", color: cor[2] }, ticks: { color: css("--ink2"), callback: (v) => v + " kWh" } };
      o2.scales.y.suggestedMax = Math.max(...ate.map((x) => x.v)) * 1.7;
      o2.plugins.tooltip.callbacks.label = (c) => " " + c.dataset.label + ": " + (c.dataset.yAxisID === "y1" ? (c.raw == null ? "sem dado" : c.raw + " kWh") : R(c.raw));
      o2.plugins.tooltip.callbacks.afterBody = (it) => { const x = ate[it[0].dataIndex]; if (!x) return "";
        const l = []; if (x.rk) l.push("R$ por kWh: R$ " + x.rk.toFixed(3).replace(".", ",")); if (x.dv != null) l.push("Variação do valor: " + fP(x.dv)); if (x.dk != null) l.push("Variação do consumo: " + fP(x.dk));
        if (x.ref) l.push("Consumo referente a " + lab(x.ref)); if (!x.real) l.push("Valor previsto"); return l; };
      draw("ctaC1", "bar", L, [ds("Valor da conta (R$)", ate.map((x) => x.v), ate.map((x) => (x.real ? cor[0] : cor[0] + "66")), { datalabels: { anchor: "end", align: "end", formatter: (v) => R0(v) } }),
        { type: "line", label: "Consumo (kWh)", data: ate.map((x) => x.kwh || null), yAxisID: "y1", borderColor: cor[2], backgroundColor: cor[2], borderWidth: 3, pointRadius: 5, tension: 0.2, spanGaps: false,
          datalabels: { align: "top", offset: 6, color: "#fff", backgroundColor: cor[2], borderRadius: 4, padding: { top: 2, bottom: 2, left: 5, right: 5 }, font: { weight: "600", size: 11 }, formatter: (v) => (v == null ? "" : v + " kWh") } }], o2);
      const explica = (m) => {
        const i = ate.findIndex((x) => x.m === m), x = ate[i], box = $("ctaExp"); if (!box || !x) return;
        ov.querySelectorAll("tr[data-m]").forEach((tr) => tr.classList.toggle("sel", tr.dataset.m === m));
        const p = ate.slice(0, i).reverse().find((z) => z.kwh);
        if (!x.kwh) { box.innerHTML = `<b>${lab(m)}</b> — valor ${x.real ? "real" : "previsto"} de ${R(x.v)}. Sem kWh desse mês ainda, então não dá para separar consumo e preço. Mande a conta quando chegar.`; return; }
        if (!p) { box.innerHTML = `<b>${lab(m)}</b> — ${x.kwh} kWh a R$ ${x.rk.toFixed(3).replace(".", ",")} por kWh = ${R(x.v)}. É o primeiro mês com kWh, sem mês anterior para comparar.`; return; }
        const pk = p.v / p.kwh, dV = x.v - p.v, efC = (x.kwh - p.kwh) * pk, efP = (x.rk - pk) * x.kwh;
        const up = (v) => v > 0.0005, dn = (v) => v < -0.0005, dk = x.kwh - p.kwh, dr = x.rk - pk;
        const sg = (v, f) => (v > 0 ? "+" : v < 0 ? "−" : "") + f(Math.abs(v));
        let tit, ic;
        if (up(dk) && up(dr)) { tit = "Gastou mais energia e o kWh ficou mais caro"; ic = "🔺🔺"; }
        else if (dn(dk) && dn(dr)) { tit = "Gastou menos energia e o kWh ficou mais barato"; ic = "🔻🔻"; }
        else if (dn(dk) && up(dr)) { tit = dV > 0 ? "Pagou mais caro, mesmo reduzindo o consumo" : "Reduziu o consumo e isso compensou o kWh mais caro"; ic = "🔻🔺"; }
        else if (up(dk) && dn(dr)) { tit = dV > 0 ? "Pagou mais porque aumentou o consumo (o kWh até ficou mais barato)" : "Pagou mais barato, mesmo aumentando o consumo"; ic = "🔺🔻"; }
        else if (up(dk) || dn(dk)) { tit = up(dk) ? "Consumiu mais, com o mesmo preço do kWh" : "Consumiu menos, com o mesmo preço do kWh"; ic = up(dk) ? "🔺" : "🔻"; }
        else { tit = up(dr) ? "Mesmo consumo, mas o kWh ficou mais caro" : dn(dr) ? "Mesmo consumo, e o kWh ficou mais barato" : "Nada mudou em relação ao mês anterior"; ic = "="; }
        const tot = Math.abs(efC) + Math.abs(efP), shC = tot ? Math.abs(efC) / tot : 0;
        const motivo = !tot ? "" : shC >= 0.65 ? "O que mais pesou foi o <b>consumo</b>" : shC <= 0.35 ? "O que mais pesou foi o <b>preço do kWh</b>" : "<b>Consumo e preço</b> pesaram parecido";
        const c = (v) => (v > 0.005 ? "neg" : v < -0.005 ? "pos" : "");
        box.innerHTML = `<div class="cta-exp-t">${ic} <b>${lab(m)}: ${tit}</b></div>
          <div class="cta-exp-s">Comparado com ${lab(p.m)}: a conta foi de ${R(p.v)} para ${R(x.v)} (<span class="${c(dV)}">${sg(dV, R)}, ${fP(pct(p.v, x.v))}</span>).</div>
          <table class="tbl cta-exp-tb"><tr><th>Motivo</th><th>Mudança</th><th>Impacto na conta</th><th>Peso</th></tr>
          <tr><td>⚡ Consumo</td><td>${p.kwh} → ${x.kwh} kWh (${fP(pct(p.kwh, x.kwh))})</td><td class="${c(efC)}">${sg(efC, R)}</td><td>${tot ? Math.round(shC * 100) + "%" : "—"}</td></tr>
          <tr><td>💲 Preço do kWh</td><td>R$ ${pk.toFixed(3).replace(".", ",")} → R$ ${x.rk.toFixed(3).replace(".", ",")} (${fP(pct(pk, x.rk))})</td><td class="${c(efP)}">${sg(efP, R)}</td><td>${tot ? 100 - Math.round(shC * 100) + "%" : "—"}</td></tr>
          <tr><td><b>Total</b></td><td></td><td class="${c(dV)}"><b>${sg(dV, R)}</b></td><td></td></tr></table>
          <div class="cta-exp-s">${motivo}${motivo ? ". " : ""}Se o kWh tivesse ficado no preço de ${lab(p.m)}, essa conta seria ${R(x.kwh * pk)}.</div>
          <div class="muted small">Clique em outra coluna do gráfico ou linha da tabela para ver outro mês.</div>`;
      };
      const mostra = (m) => { explica(m); const cb = $("ctaCemig"); if (cb) cb.innerHTML = htmlCemig(m); setTimeout(rotulaTabelas, 0); };
      const ligaClique = (id, lista) => { const ch = charts[id]; if (!ch) return; $(id).onclick = null; $(id).style.cursor = "pointer";
        ch.options.onClick = (e, els) => { const el = els && els[0]; if (el) mostra(lista[el.index].m); }; ch.update("none"); };
      ligaClique("ctaC1", ate);
      ov.querySelectorAll("tr.clic[data-m]").forEach((tr) => tr.addEventListener("click", () => mostra(tr.dataset.m)));
      const ini = ek.find((x) => x.m === k) || ek[ek.length - 1]; if (ini) mostra(ini.m); }
  }

  // ================= VISÃO GERAL (consolidado) =================
  const NOME_ABA = { geral: "Visão geral", dividas: "Contas e dívidas", rend: "Rendimentos", metas: "Metas e cortes", sim: "Simulação" };
  const fPct = (v) => (v == null || !isFinite(v) ? "—" : (v > 0 ? "+" : "") + (v * 100).toFixed(1).replace(".", ",") + "%");
  const DIAS = ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"];
  const hoje12 = () => { const h = new Date(); h.setHours(12, 0, 0, 0); return h; };
  const diasAte = (d) => Math.round((new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12) - hoje12()) / 864e5);
  const quando = (d) => { const n = diasAte(d); return n === 0 ? "hoje" : n === 1 ? "amanhã" : n > 0 ? "em " + n + " dias" : "há " + -n + " dia" + (n < -1 ? "s" : ""); };
  function vaiPara(tab, id) {
    const alvo = $(id), host = alvo && alvo.closest(".tab"); if (host) tab = host.id.slice(4); // a aba certa é a que contém o quadro
    const dob = alvo && alvo.closest("details"); if (dob) dob.open = true;
    const b = document.querySelector(`.tabs button[data-tab="${tab}"]`); if (b) b.click();
    setTimeout(() => { const el = $(id); if (!el) return; el.scrollIntoView({ behavior: "smooth", block: "start" }); el.classList.remove("piscar"); void el.offsetWidth; el.classList.add("piscar"); }, 120);
  }
  function donutOpts(fmtFn) {
    const ink = css("--ink2");
    return { responsive: true, maintainAspectRatio: false, cutout: "68%", animation: { duration: 300 },
      plugins: { legend: { position: "right", labels: { color: ink, boxWidth: 10, boxHeight: 10, usePointStyle: true, pointStyle: "rectRounded", padding: 10, font: { size: 12 } } },
        tooltip: { backgroundColor: css("--tip") || "rgba(8,20,40,.92)", padding: 10, cornerRadius: 10, callbacks: { label: (c) => " " + c.label + ": " + fmtFn(c.raw) } },
        datalabels: { color: "#fff", font: { size: 11, weight: "700" }, formatter: (v, c) => { const t = c.dataset.data.reduce((s, x) => s + (x || 0), 0); return t && v / t > 0.08 ? Math.round((v / t) * 100) + "%" : ""; } } } };
  }
  function catsMes(k) {
    const ci = DATA.cat.meses.indexOf(k);
    const realCats = ci >= 0 ? Object.entries(DATA.cat.itens).map(([n, o]) => [n, num(o.vals[ci])]).filter(([, v]) => v > 0.005) : [];
    if (realCats.length) return { cats: realCats.sort((a, b) => b[1] - a[1]), real: true };
    const m = {}; DATA.fixos.filter((f) => ativo(f, k)).forEach((f) => (m[f.cat] = (m[f.cat] || 0) + f.custo)); DATA.dividas.filter((d) => ativo(d, k)).forEach((d) => (m[d.cat] = (m[d.cat] || 0) + d.custo));
    DATA.lanc.filter((l) => l.ini && l.ini <= k && l.fim >= k).forEach((l) => (m[l.cat || "Outros"] = (m[l.cat || "Outros"] || 0) + l.custo));
    return { cats: Object.entries(m).filter(([, v]) => v > 0.005).sort((a, b) => b[1] - a[1]), real: false };
  }
  function eventosMes(k) { // o que entra no mês k e quando
    const ev = [], r = rendimentos(k), sd = dataSalario(k), h = hoje12();
    if (r.sal) ev.push({ n: "Salário", v: r.sal, d: sd });
    r.itens.filter((i) => i.c !== "vr").forEach((i) => ev.push({ n: i.desc, v: i.valor, d: i.data || sd }));
    const d13 = (DATA.d13 || {})[k.slice(5)]; if (r.d13) ev.push({ n: "13º salário", v: r.d13, d: d13 || sd });
    if (r.fer) ev.push({ n: "Férias", v: r.fer, d: sd });
    const [y, m] = k.split("-").map(Number), vrd = ultimoDiaUtil(y, m - 1), vrv = vrMes(addM(k, 1)); if (vrv) ev.push({ n: "VR / Flash de " + lab(addM(k, 1)), v: vrv, d: vrd, vr: true });
    ev.forEach((e) => (e.caiu = e.d ? h >= new Date(e.d.getFullYear(), e.d.getMonth(), e.d.getDate(), 12) : false));
    return ev.sort((a, b) => (a.d || 0) - (b.d || 0));
  }
  // ---------- números do mês (mesma conta da aba RESUMO) ----------
  function mesRes(k) {
    const j = idx(k); if (j < 0) return null;
    const pr = DATA.proj, p = DATA.plano[k] || {}, renda = pr.renda[j] + pr.d13[j] + pr.ferias[j] + pr.ajuste[j], volta = pr.reemb[j], sobra = pr.sobra[j];
    const faturas = pr.totFat[j], gastos = p.jaPix || 0, contas = renda + volta - sobra - faturas - gastos;
    const limite = DATA.lim[k] != null ? DATA.lim[k] : Math.max(DATA.minGasto || 0, 0.136 * renda), usado = p.ja || 0, ainda = Math.max(0, Math.min(limite - usado, sobra));
    const extra = pr.ferias[j] > 0.005 ? " (com férias)" : pr.ajuste[j] < -0.005 ? " (menor, depois das férias)" : pr.d13[j] > 0.005 ? " (com 13º)" : (DATA.extras || []).some((e) => !e.vr && e.ini <= k && e.fim >= k && /13º/.test(e.desc)) ? " (com 13º)" : "";
    return { k, extra, renda, volta, sobra, faturas, gastos, contas, limite, usado, ainda, guarda: sobra - ainda, fim: p.reservaAc, parc: parcelasMeu(k), pctFix: pctFixo(k) };
  }
  const semLivre = (k) => { const x = DATA.min[k]; return !!x && k >= REF.mes && x.depois < x.liv - 0.005; };
  function situacao(m) {
    if (m.sobra < -0.005) return ["bad", "Faltam " + R0(-m.sobra)];
    if (semLivre(m.k)) return ["bad", "Sem dinheiro livre"];
    if (m.ainda < 0.01) return ["warn", "Sem espaço para gastar"];
    return m.guarda >= ((DATA.div[m.k] || {}).pR || DATA.pct) * (DATA.rt[m.k] || m.renda) - 0.005 ? ["ok", "Folga"] : ["mid", "Justo"];
  }
  const dm = (d) => pad(d.getDate()) + "/" + pad(d.getMonth() + 1);
  const nomeCurto = (s) => txt(s).replace(/\s*\(.*\)\s*$/, "").replace(/^(MERCADOLIVRE|MERCADO|SHOPEE|EBN|PB|PG|MP|HG WELLS|AIRBNB)\s*\*\s*/i, "$1 ").replace(/\s+/g, " ");

  function htmlHoje() {
    const H = DATA.hoje, ref = mesRes(REF.mes), fat = mesRes(H.fatura), prox = addM(REF.mes, 1), dSal = H.salario;
    const antes = DATA.fixos.filter((f) => ativo(f, prox) && /^Conta/.test(f.paga) && f.dia && dSal && f.dia < dSal.getDate() && !DATA.pagos.some((p) => p.mes === prox && norm(p.nome) === norm(f.desc)));
    const estourou = (m) => m && m.usado > m.limite - 0.005;
    const pqDeb = H.debito > 0.005 ? "Cabe no limite do mês e no dinheiro da conta."
      : H.livre < -0.005 ? `Faltam <b>${R(-H.livre)}</b> na conta para chegar até o salário de ${dm(dSal)}.`
      : estourou(ref) ? `O limite de ${lab(ref.k)} era ${R0(ref.limite)} e você já usou ${R0(ref.usado)}.` : "O dinheiro da conta já tem destino.";
    const pqCar = !fat ? "" : H.cartao > 0.005 ? `Cai na fatura de ${lab(fat.k)}, que ainda tem espaço.`
      : fat.sobra < -0.005 ? `Cairia na fatura de ${lab(fat.k)}, mês em que já faltam <b>${R0(-fat.sobra)}</b>.`
      : `Cairia na fatura de ${lab(fat.k)}, e o limite desse mês já foi usado.`;
    const dias = H.data ? Math.round((hoje12() - new Date(H.data.getFullYear(), H.data.getMonth(), H.data.getDate(), 12)) / 864e5) : 99;
    const linhas = [["Na conta", H.saldo]];
    if (H.pend > 0.005) linhas.push([`Falta pagar em ${lab(REF.mes)}`, -H.pend]);
    antes.forEach((f) => linhas.push([`${esc(f.desc)} vence dia ${pad(f.dia)}/${prox.slice(5)}`, -f.valor]));
    const resto = H.antes - antes.reduce((s, f) => s + f.valor, 0); if (resto > 0.01) linhas.push(["Outras contas antes do salário", -resto]);
    return `<div class="vg-h"><h2>Hoje, ${dm(hoje12())}</h2><span class="vg-dt ${dias > 7 ? "neg" : ""}">${dias > 7 ? "⚠️ saldos desatualizados: " : "saldos de "}${H.data ? fmtD(H.data) : "—"}</span></div>
      <div class="vg-hoje">
        <div class="vg-posso ${H.debito > 0.005 ? "sim" : "nao"}"><span>Posso gastar no débito ou Pix</span><b>${R(H.debito)}</b><p>${pqDeb}</p></div>
        <div class="vg-posso ${H.cartao > 0.005 ? "sim" : "nao"}"><span>Posso comprar no cartão</span><b>${R(H.cartao)}</b><p>${pqCar}</p></div>
        <div class="vg-tenho"><span>O que eu tenho</span><dl><div><dt>Conta</dt><dd>${R(H.saldo)}</dd></div><div><dt>Reserva</dt><dd>${R(H.reserva)}</dd></div><div><dt>Flash</dt><dd>${R(H.flash)}</dd></div><div><dt>Flash livre além da comida</dt><dd>${R(DATA.flashLivre)}</dd></div></dl></div>
        <div class="vg-tenho"><span>Até o salário de ${dSal ? dm(dSal) : "—"}</span><dl>${linhas.map(([n, v]) => `<div><dt>${n}</dt><dd class="${v < 0 ? "neg" : ""}">${v < 0 ? "− " : ""}${R(Math.abs(v))}</dd></div>`).join("")}<div class="tot"><dt>${H.livre < 0 ? "Falta na conta" : "Sobra na conta"}</dt><dd class="${H.livre < 0 ? "neg" : "pos"}">${R(Math.abs(H.livre))}</dd></div></dl></div>
      </div>`;
  }
  function htmlMes(m, n) {
    const [cls, sit] = situacao(m), passado = m.k < REF.mes, atual = m.k === REF.mes, over = m.usado - m.limite;
    const nota = passado ? "mês encerrado" : m.ainda > 0.005 ? "débito, Pix e cartão à vista somados"
      : semLivre(m.k) ? (m.sobra < -0.005 ? `as contas passam da renda e ainda faltam ${R0(-m.sobra)}, que saem da reserva` : `pagas as contas, sobram só ${R0(DATA.min[m.k].depois)}, menos que o mínimo de ${R0(DATA.min[m.k].liv)}`)
      : m.sobra < -0.005 ? "as contas passam da renda" : over > 0.005 ? `passou ${R0(over)} do limite` : "limite todo usado";
    const l = (a, v, c = "") => `<div class="${c}"><dt>${a}</dt><dd class="${c === "tot" ? (v < -0.005 ? "neg" : "pos") : ""}">${v < -0.005 ? "− " : ""}${R(Math.abs(v))}</dd></div>`;
    return `<article class="vg-mes ${cls}"><header><h3>${lab(m.k)}</h3><span class="vg-tag ${cls}">${sit}</span></header>
      <div class="vg-lim"><span>${passado ? "Sobrou do limite" : atual ? "Ainda posso gastar" : "Vou poder gastar"}</span><b class="${m.ainda > 0.005 ? "pos" : ""}">${R(m.ainda)}</b><em>${nota}</em>${semLivre(m.k) ? `<strong class="sem-livre">Não tem dinheiro para gastar livre, a não ser que tire da reserva de emergência.</strong>` : ""}</div>
      ${avisoFerias(m.k)}<div class="vg-fix"><span>Dívidas fixas</span><b>${P(m.pctFix)}</b><em>da renda</em><i class="${m.pctFix > DATA.objPct + 0.0005 ? "" : "ok"}"><u style="width:${Math.min(100, m.pctFix * 100)}%"></u><s style="left:${DATA.objPct * 100}%"></s></i>${(DATA.div[m.k] || {}).n && m.k >= REF.mes ? `<small class="pr">Plano reduzido: gastos até ${P(DATA.div[m.k].pL)}, reserva ${P(DATA.div[m.k].pR)}</small>` : ""}</div>
      <dl>${l(lkDoc("Salário", m.k, "Minha renda") + m.extra, m.renda)}${l("Outras pessoas devolvem", m.volta)}${l("Faturas dos cartões", -m.faturas)}${l("Contas fora do cartão", -m.contas)}${m.gastos > 0.005 ? l("Gastos no débito e Pix", -m.gastos) : ""}${`<div class="tot"><dt>${m.sobra < -0.005 ? "Falta no mês" : "Sobra no mês"}</dt><dd class="${m.sobra < -0.005 ? "neg" : "pos"}">${R(Math.abs(m.sobra))}</dd></div>`}${(() => { const d = DATA.div[m.k]; return !d || m.k < REF.mes ? "" : l("Guardar na reserva", d.guarda) + l(d.n ? "Sobra para quitar parcelas" : "Livre para decidir", d.livre) + (DATA.min[m.k] && m.k > REF.mes ? l("Mínimo de gastos livres", DATA.min[m.k].liv) + (d.tirar > 0.5 ? l("Para ter esse mínimo, tirar da reserva", d.tirar) : "") : ""); })()}</dl>
      <details><summary>De onde vem esse limite</summary><dl>${l("Até " + P((DATA.div[m.k] || {}).pL || DATA.pctLimite) + " da renda, depois da reserva", m.limite)}${l("Já usado: débito, Pix e cartão à vista", -m.usado)}${l("Resta do limite", m.limite - m.usado, "tot")}${l("Sobra depois das contas", m.sobra, "tot")}</dl><p>Vale o menor dos dois últimos valores. Se der negativo, o limite é zero.</p></details>
      <footer><span>Conta + reserva no fim</span><b>${R(m.fim)}</b></footer></article>`;
  }
  // ---------- objetivos e dívidas fixas ----------
  const rendaRef = (m) => DATA.salBase + (DATA.flashR[m] || 0), pctFixo = (m) => (fixosMeu(m) + parcelasMeu(m)) / rendaRef(m);
  const fixosMeu = (k) => contasMeu(k) + (DATA.comida[k] || 0); // essenciais + comida
  const faltaReduzir = () => { const m = horizonte(REF.mes).slice(-1)[0]; return Math.max(0, fixosMeu(m) - DATA.objPct * rendaRef(m)); };
  const semParcelas = () => horizonte(REF.mes).find((m) => parcelasMeu(m) < 0.005);
  function contasMeu(k) { return DATA.fixos.filter((f) => ativo(f, k) && f.paga !== "VR" && f.cat !== "Reserva/Investimento" && f.cat !== "Assinaturas").reduce((s, f) => s + f.custo, 0); }
  const horizonte = (k) => DATA.meses.filter((m) => m >= k);
  function quandoChega(menosParc = null, corteFixo = 0, mais = null) { // primeiro mês a partir do qual as dívidas fixas ficam dentro do objetivo
    const ms = horizonte(REF.mes), teto = (m) => DATA.objPct * rendaRef(m) + 0.01;
    const v = (m) => fixosMeu(m) - corteFixo + parcelasMeu(m) - (menosParc && ativo(menosParc, m) ? menosParc.custo : 0) + ((mais && mais[m]) || 0);
    let r = null; for (let i = ms.length - 1; i >= 0; i--) { if (v(ms[i]) > teto(ms[i])) break; r = ms[i]; } return r;
  }
  const faltaMeses = (m) => { const n = diffM(mesAtual(), m); return n <= 0 ? "já está valendo" : n === 1 ? "mês que vem" : n < 12 ? `em ${n} meses` : `em ${Math.floor(n / 12)} ano${n >= 24 ? "s" : ""}${n % 12 ? " e " + (n % 12) + (n % 12 === 1 ? " mês" : " meses") : ""}`; };
  const OBJ = { min: [/^Ter o mínimo/, () => "Ter o mínimo de gastos livres todo mês", "rs"], res15: [/^Guardar/, () => "Guardar a reserva do plano todo mês", "pct"], fix: [/^Dívidas fixas dentro/, () => "Essenciais, comida e parcelas em até " + P(DATA.objPct) + " da renda", "pct"], fixq: [/^Quitar todas/, () => "Quitar as parcelas com o que sobra do plano reduzido", "divida"],
    ass: [/^Assinaturas/, () => "Assinaturas dentro do limite", "max"], sobra: [/^Fechar/, () => "Fechar todo mês sem faltar dinheiro", "sobra"], res6: [/^Reserva/, () => "Ter 6 meses de reserva, se o que sobra for guardado", "rs"], fim: [/^Terminar/, () => "Terminar as parcelas de hoje", "divida"], tudo: [/^Todas as partes/, () => "Todas as partes juntas", "tudo"] };
  function objetivos(quais) {
    return quais.map((id) => { const c = OBJ[id], o = DATA.objs.find((x) => c[0].test(x.nome)); if (!o) return null;
      const tipo = c[2], m = o.quando;
      const hoje = tipo === "pct" ? P(o.hoje) : tipo === "tudo" ? "falta chegar nos " + P(DATA.objPct) : tipo === "sobra" ? (o.hoje < 0 ? "faltam " + R0(-o.hoje) : "sobram " + R0(o.hoje)) : tipo === "divida" ? "faltam " + R0(o.hoje) : id === "min" ? "restam " + R0(o.hoje) : R0(o.hoje);
      const alvo = tipo === "pct" ? P(o.alvo) : tipo === "tudo" ? [DATA.objPct, DATA.pct, DATA.pctAss, DATA.pctLimite].map(P).join(" + ") : tipo === "sobra" ? "nenhum mês no vermelho" : tipo === "divida" ? "R$ 0" : tipo === "max" ? "até " + R0(o.alvo) : R0(o.alvo);
      return { id, titulo: c[1](), hoje, alvo, m, txtQ: m ? lab(m) : /^só reduzindo/.test(o.quandoTxt) ? "falta cortar" : o.quandoTxt, quando: m ? faltaMeses(m) : /^só reduzindo/.test(o.quandoTxt) ? R0(faltaReduzir()) + " por mês das essenciais" : "" }; }).filter(Boolean);
  }
  // fases: meses seguidos com a mesma regra viram um bloco
  const divTxt = () => `${P(DATA.objPct)} essenciais, ${P(DATA.pct)} reserva, ${P(DATA.pctAss)} assinaturas e ${P(DATA.pctLimite)} gastos livres`;
  const FASES = { 1: ["Segurar", "Falta dinheiro até para as contas, e a diferença sai da reserva. Não tem dinheiro para gastar livre, a não ser que tire mais da reserva de emergência. Não parcele nada."], 2: ["Só o essencial", "As contas ficam pagas, mas o que sobra é menor que o mínimo de gastos livres. Não tem dinheiro para gastar livre, a não ser que tire da reserva de emergência. O que sobrar fica guardado."], 3: ["Mínimo garantido", "Dá para gastar o mínimo e guardar uma parte da reserva. Não parcele."], 4: ["Acelerar", "Os gastos e a reserva do plano reduzido cabem. O que sobra quita parcelas, para voltar antes à divisão normal."], 5: ["Quase completa", "Sem parcelas. Só falta reduzir as contas essenciais ou a comida para caber na meta."], 6: ["Divisão completa", "Volta a divisão normal: {DIV}. É só manter."] };
  function blocosFase(k) {
    const b = []; horizonte(k).forEach((m) => { const d = DATA.div[m], n = d && +String(d.fase).charAt(0); if (!n) return; const u = b[b.length - 1]; if (u && u.n === n) { u.b = m; u.d.push(d); } else b.push({ n, a: m, b: m, d: [d] }); }); return b;
  }
  function serieFixas(id, ms) {
    const cor = pal(), teto = (m) => DATA.objPct * rendaRef(m), tot = ms.map((m) => fixosMeu(m) + parcelasMeu(m)), o = baseOpts(true, (v) => R0(v));
    o.plugins.datalabels = Object.assign({}, o.plugins.datalabels, { display: false });
    o.plugins.tooltip.callbacks = Object.assign({}, o.plugins.tooltip.callbacks, { footer: (it) => P(pctFixo(ms[it[0].dataIndex])) + " da renda" });
    draw(id, "bar", ms.map(lab), [ds("Contas essenciais", ms.map((m) => Math.round(contasMeu(m))), cor[0]), ds("Comida (Flash)", ms.map((m) => Math.round(DATA.comida[m] || 0)), cor[1]),
      Object.assign(ds("Parcelas", ms.map((m) => Math.round(parcelasMeu(m))), cor[3]), { datalabels: { display: "auto", anchor: "end", align: "top", offset: 2, clip: false, color: css("--ink2"), font: { size: 11, weight: "700" }, formatter: (_, c) => Math.round(pctFixo(ms[c.dataIndex]) * 100) + "%" } }),
      { type: "line", label: `Objetivo: ${P(DATA.objPct)} da renda (${R0(teto(ms[0]))})`, data: ms.map((m) => Math.round(teto(m))), borderColor: css("--good"), borderDash: [6, 4], borderWidth: 2.5, pointRadius: 0, stack: "alvo", datalabels: { display: false } }], o);
  }
  function fraseFixas(k) {
    const v = pctFixo, ms = horizonte(k), chega = quandoChega(), meio = ms.find((m) => v(m) <= 0.525), sp = semParcelas();
    return `Em ${lab(k)}, contas essenciais, comida e parcelas usam <b>${P(v(k))}</b> da renda (salário + Flash). ` + (meio && meio !== k ? `Em <b>${lab(meio)}</b> cai para perto da metade. ` : "") +
      (chega ? `O objetivo de ${P(DATA.objPct)} chega em <b>${lab(chega)}</b>.` : sp ? `Em <b>${lab(sp)}</b>, sem parcelas, fica em <b>${P(v(sp))}</b>. Para chegar nos ${P(DATA.objPct)} falta cortar <b>${R0(faltaReduzir())}</b> por mês.` : "");
  }
  function renderObjetivos(k) {
    FASES[6][1] = `Volta a divisão normal: ${divTxt()}. É só manter.`; $("divNormal").textContent = "divisão normal: " + divTxt();
    $("objCards").innerHTML = objetivos(["min", "res15", "fix", "ass"]).map((x) => `<article class="ob ${x.m && x.m <= REF.mes ? "ok" : ""}"><span class="ob-q">${x.txtQ}</span><small>${x.quando}</small><h3>${x.titulo}</h3><p>Hoje: <b>${x.hoje}</b><br>Alvo: <b>${x.alvo}</b></p></article>`).join("");
    $("objOutros").innerHTML = `<tr><th>Objetivo</th><th>Hoje</th><th>Alvo</th><th>Quando</th></tr>` + objetivos(["tudo", "fixq", "sobra", "res6", "fim"]).map((x) => `<tr><td>${x.titulo}</td><td>${x.hoje}</td><td>${x.alvo}</td><td><b>${x.txtQ}</b></td></tr>`).join("");
    { const ms = horizonte(REF.mes).filter((m) => DATA.div[m]), ult = ms.findIndex((m, i) => i > 0 && !DATA.div[m].n), l = ms.slice(0, Math.min(ult > 0 ? ult + 1 : 13, 17));
      $("tPlano").innerHTML = `<tr><th>Mês</th><th>Essenciais</th><th>Gastos livres até</th><th>Reserva</th><th>Assinaturas até</th><th>Cabe gastar</th><th>Sobra para parcelas</th></tr>` + l.map((m) => { const d = DATA.div[m], n = d.n; return `<tr class="${!n && pctFixo(m) <= DATA.objPct + 0.0005 ? "norm" : ""}"><td>${lab(m)} <small class="muted">${n ? (n > 1 && DATA.div[addM(m, -1)] && Math.abs(DATA.div[addM(m, -1)].assLim - d.assLim) < 0.01 && DATA.div[addM(m, -1)].n ? "no piso" : n + "º corte") : pctFixo(m) <= DATA.objPct + 0.0005 ? "volta ao normal" : "antes do corte"}</small></td><td>${P(pctFixo(m))}</td><td>${P(d.pL)}</td><td>${P(d.pR)}</td><td>${R0(d.assLim)}</td><td><b>${R0(d.gastar)}</b>${d.tirar > 0.5 ? ` <small class="muted">não tem dinheiro livre</small>` : ""}</td><td>${R0(d.livre)}</td></tr>`; }).join("");
      const a = DATA.div[l.find((m) => DATA.div[m].n)]; $("planoTxt").innerHTML = a ? `Enquanto essenciais, comida e parcelas passarem de <b>${P(DATA.objPct)}</b> da renda, os outros limites caem pela metade a cada mês, sem zerar: gastos livres até <b>${P(DATA.pisoL)}</b>, reserva até <b>${P(DATA.pisoR)}</b> e assinaturas até <b>${R0(DATA.pisoA)}</b>.` : "Você está dentro da meta de essenciais. Vale a divisão normal."; }
    const prox = addM(REF.mes, 1), faixa = (v) => { const a = Math.min(...v), b = Math.max(...v); return b < 0.5 ? "R$ 0" : b - a < 5 ? R0(b) : R0(a) + " a " + R0(b); };
    $("objFases").innerHTML = blocosFase(prox).map((b) => `<li class="f${b.n}"><div><b>${lab(b.a)}${b.b === horizonte(prox).slice(-1)[0] ? " em diante" : b.b !== b.a ? " a " + lab(b.b) : ""}</b><span class="vg-tag ${b.n === 1 ? "bad" : b.n >= 4 ? "ok" : "mid"}">${FASES[b.n][0]}</span></div><p>${FASES[b.n][1]}</p><dl><div><dt>Posso gastar até</dt><dd>${faixa(b.d.map((x) => x.gastar))}</dd></div><div><dt>Guardar</dt><dd>${faixa(b.d.map((x) => x.guarda))}</dd></div><div><dt>${b.n === 6 ? "Livre para decidir" : "Sobra para quitar parcelas"}</dt><dd>${faixa(b.d.map((x) => x.livre))}</dd></div></dl></li>`).join("");
    { const dm35 = quandoChega() || semParcelas() || horizonte(REF.mes).slice(-1)[0], fx = DATA.fixos.filter((f) => ativo(f, dm35) && f.paga !== "VR" && f.cat !== "Reserva/Investimento" && f.cat !== "Assinaturas").sort((a, b) => b.custo - a.custo), tt = fx.reduce((s, f) => s + f.custo, 0) + (DATA.comida[dm35] || 0), rf = rendaRef(dm35), teto = DATA.objPct * rf;
      $("objFicaT").textContent = `O que fica nos ${P(DATA.objPct)} em ${lab(dm35)}, sem parcelas`;
      $("tFica").innerHTML = `<tr><th>Conta essencial</th><th>Minha parte</th><th>Da renda</th></tr>` + fx.map((f) => `<tr><td>${esc(nomeCurto(f.desc))}</td><td>${R(f.custo)}</td><td>${P(f.custo / rf)}</td></tr>`).join("") + `<tr><td>Comida ${(DATA.flashR[dm35] || 0) >= (DATA.comida[dm35] || 0) ? "(paga pelo Flash)" : "(o Flash não cobre tudo)"}</td><td>${R(DATA.comida[dm35] || 0)}</td><td>${P((DATA.comida[dm35] || 0) / rf)}</td></tr>` + `<tr class="total"><td>Total</td><td>${R(tt)}</td><td>${P(tt / rf)}</td></tr>`;
      $("ficaNota").textContent = (tt > teto ? `O objetivo é ${R(teto)}. Falta cortar ${R(tt - teto)} por mês.` : `Sobram ${R(teto - tt)} por mês para parcelas dentro do objetivo.`) + " A renda aqui é salário + Flash. O IPVA pesa só no mês em que vence."; }
    const ms = horizonte(REF.mes); $("objFrase").innerHTML = fraseFixas(REF.mes); serieFixas("cObjFix", ms.slice(0, Math.max(14, ms.indexOf(quandoChega() || semParcelas() || ms[0]) + 3)));
    // o que acaba em cada mês
    const al = ms.map((m) => { const ant = addM(m, -1), cai = m === REF.mes ? 0 : parcelasMeu(ant) - parcelasMeu(m), fim = DATA.dividas.concat(DATA.lanc.filter((l) => l.parcelado)).filter((d) => d.fim === ant && d.custo > 0.005).sort((a, b) => b.custo - a.custo); return { m, cai, fim }; }).filter((x) => x.cai > 5);
    $("tAlivio").innerHTML = `<tr><th>A partir de</th><th>Alivia por mês</th><th>O que acaba</th><th>Dívidas fixas ficam em</th></tr>` + al.map((x) => `<tr><td>${lab(x.m)}</td><td class="pos">${R(x.cai)}</td><td style="text-align:left">${x.fim.slice(0, 4).map((d) => esc(nomeCurto(d.desc)) + " " + R0(d.custo)).join(", ")}${x.fim.length > 4 ? " e mais " + (x.fim.length - 4) : ""}</td><td><b>${P(pctFixo(x.m))}</b></td></tr>`).join("");
    // como chegar antes
    const chega = quandoChega(), falta = faltaReduzir(), sp = semParcelas(), rm = sp || horizonte(REF.mes).slice(-1)[0], base = fixosMeu(rm), teto = DATA.objPct * rendaRef(rm), li = [];
    li.push(falta > 0.5 ? `Mesmo sem nenhuma parcela, essenciais e comida usam <b>${P(base / rendaRef(rm))}</b> da renda (${R0(base)}). O objetivo é ${R0(teto)}: <b>falta cortar ${R0(falta)} por mês</b>.` : `Essenciais e comida usam <b>${P(base / rendaRef(rm))}</b> da renda (${R0(base)}). Dentro do objetivo de ${R0(teto)}, sobram ${R0(teto - base)} por mês para parcelas.`);
    { const q = objetivos(["fixq"])[0], c = Math.ceil(falta); if (falta > 0.5) { const m = quandoChega(null, c); if (m) li.push(`Cortando esses ${R0(c)}, o objetivo chega em <b>${lab(m)}</b>, quando as parcelas acabam.`); }
      if (q && q.m && sp && q.m < sp) li.push(`Seguir o plano reduzido e usar o que sobra para quitar parcelas acaba com elas em <b>${q.txtQ}</b>, em vez de ${lab(sp)}.${falta > 0.5 ? " Com o corte, o objetivo também chega nesse mês." : ` O objetivo de ${P(DATA.objPct)} também chega nesse mês.`} Depende de o banco aceitar a antecipação.`); }
    const abertas = DATA.dividas.filter((d) => d.fim && d.fim > REF.mes && d.custo > 0.005).map((d) => ({ d, q: quandoChega(d), resta: (diffM(REF.mes, d.fim)) * d.custo })).filter((x) => x.q && (!chega || x.q < chega)).sort((a, b) => (a.q < b.q ? -1 : 1));
    if (abertas[0]) { const x = abertas[0]; li.push(`Quitar <b>${esc(nomeCurto(x.d.desc))}</b> (${R(x.d.custo)} por mês, restam ${R(x.resta)}) antecipa o objetivo para <b>${lab(x.q)}</b>.`); }
    (falta > 0.5 ? [] : [200, 400]).forEach((c) => { const q = quandoChega(null, c); if (q && (!chega || q < chega)) li.push(`Cortar ${R0(c)} por mês de contas essenciais antecipa para <b>${lab(q)}</b>.`); });
    li.push("Cada parcelamento novo empurra as datas para frente. Antes de comprar, pergunte ao Gemini em quantas vezes cabe.");
    $("objAntes").innerHTML = li.map((x) => `<li>${x}</li>`).join("");
  }
  // ---------- férias e FGTS ----------
  const d2 = (d) => (d ? dm(d) : "—"), ln2 = (a, v, c = "") => `<div class="${c}"><dt>${a}</dt><dd class="${typeof v === "number" && v < -0.005 ? "neg" : ""}">${typeof v === "number" ? (v < -0.005 ? "− " : "") + R(Math.abs(v)) : v}</dd></div>`;
  function avisoFerias(k) { // aparece no cartão dos meses com férias, pagamento ou salário menor
    return (DATA.ferias || []).filter((f) => !f.sim).map((f) => { const t = [];
      if (mesDe(f.ini) <= k && mesDe(f.fim) >= k) t.push(`<b>Férias de ${d2(f.ini)} a ${d2(f.fim)}</b>`);
      if (f.mPag === k) t.push(`recebo ${R(f.liq)} até ${d2(f.cai)}`, f.posso > 0.005 ? `posso gastar até ${R(f.posso)}` : "sem dinheiro para gastar nas férias"); if (f.mPag === k && f.sep > 0.005) t.push(`separar ${R(f.sep)} para a volta`);
      if (f.mMenor === k) t.push(`${t.length ? "salário" : "<b>Salário menor</b>"} de ${R(f.sLiq)} em ${d2(f.sCai)}, por causa das férias de ${d2(f.ini)}`);
      return t.length ? `<p class="fer-av">🏖️ ${t.join(" · ")}</p>` : ""; }).join("");
  }
  const mesDe = (d) => d.getFullYear() + "-" + pad(d.getMonth() + 1);
  function renderFerias() {
    const l = DATA.ferias || [], cart = (f) => `<article class="card vg fer ${f.sim ? "sim" : ""}"><div class="vg-h"><h2>${f.nome}: ${d2(f.ini)} a ${fmtD(f.fim)}</h2><span class="vg-tag ${/^D[ÁA]/.test(f.sit) ? "ok" : "bad"}">${esc(f.sit.split(":")[0] === "DÁ" ? "Dá para ir tranquilo" : f.sit)}</span></div><p class="vg-dt">${f.dias} dias · volto em ${fmtD(f.volta)}${f.sim ? " · só simulação, não muda a projeção" : ""}</p>
      <div class="vg-hoje fer-g"><div class="vg-posso ${f.posso > 0.005 ? "sim" : "nao"}"><span>Posso gastar nas férias</span><b>${R(f.posso)}</b><p>${f.sep > 0.005 ? `Antes de sair, separar <b>${R(f.sep)}</b> para a volta.` : "Não precisa separar nada para a volta."}</p><p>${f.sobra < f.sep - 0.005 ? "Não tem dinheiro para gastar livre, a não ser que tire da reserva de emergência." : f.lim < f.max - 0.005 ? `Com todas as contas pagas. O máximo sem apertar a volta é ${R(f.max)}, mas o meu plano limita a ${R(f.lim)}.` : "Com todas as contas pagas. É o máximo sem apertar a volta."}</p></div>
      <div class="vg-tenho"><span>Férias, até ${d2(f.cai)}</span><dl>${ln2("Bruto (dias + 1/3)", f.bruto)}${ln2("INSS", -f.inss)}${ln2("Imposto de renda", -f.ir)}${f.abono > 0.005 ? ln2("Dias vendidos", f.abono) : ""}${ln2("Recebo", f.liq, "tot")}</dl></div>
      <div class="vg-tenho"><span>Salário menor, em ${d2(f.sCai)}</span><dl>${ln2("Bruto dos dias trabalhados", f.sBruto)}${ln2("INSS", -f.sInss)}${ln2("Imposto de renda", -f.sIr)}${ln2("Outros descontos", -f.sOut)}${ln2("Recebo", f.sLiq, "tot")}${ln2("Diferença do normal", f.menos)}</dl></div>
      <div class="vg-tenho"><span>Flash do mês das férias</span><dl>${ln2("Dias úteis sem Flash", String(f.fDias))}${ln2("Deixo de receber", -f.fMenos)}${ln2("Recarga em " + d2(f.fCai), f.fRec, "tot")}</dl><p class="muted small">Cobre a comida? ${esc(f.fCobre)}</p></div></div></article>`;
    $("ferLista").innerHTML = l.length ? l.map(cart).join("") : `<section class="card vg"><p class="vg-frase">Nenhuma férias marcada. Preencha as datas na aba FÉRIAS da planilha.</p></section>`;
    const c = DATA.feriasConf || [], ruim = c.filter((x) => x[1] !== "OK"); $("ferConf").innerHTML = `<div class="vg-h"><h2>Regras das férias</h2></div>` + (ruim.length ? `<ul class="ob-antes">${ruim.map((x) => `<li class="neg">${esc(x[0])}: ${esc(x[1])}</li>`).join("")}</ul>` : `<p class="vg-frase">As datas somam 30 dias e seguem as regras de divisão e de início.</p>`) + `<p class="muted small">Descontos calculados com a tabela da aba Impostos. O contracheque pode variar alguns reais.</p>`;
  }
  function holerite(e) {
    const v = [["Saldo de salário", e.dias + " dias", e.saldo], ["Aviso prévio indenizado", e.aviso + " dias", e.avisoV], ["13º proporcional", e.m13 + "/12", e.v13], ["Férias vencidas", e.dVenc + " dias", e.venc * 0.75], ["1/3 das férias vencidas", "", e.venc * 0.25], ["Férias proporcionais", e.mProp + "/12", e.prop * 0.75], ["1/3 das férias proporcionais", "", e.prop * 0.25]].filter((x) => x[2] > 0.005);
    const d = [["INSS do salário", "", e.iSal], ["Imposto de renda do salário", "", e.rSal], ["INSS do 13º", "", e.i13], ["Imposto de renda do 13º", "", e.r13d], ["13º já recebido no ano", "", e.r13], ["Descontos fixos do contracheque", "", e.fixo], ["Coparticipação do plano de saúde", "", e.copa]].filter((x) => x[2] > 0.005);
    const soma = (l) => l.reduce((a, x) => a + x[2], 0), tr = (x, c) => `<tr><td>${x[0]}</td><td>${x[1]}</td><td>${c ? "" : R(x[2])}</td><td class="neg">${c ? R(x[2]) : ""}</td></tr>`;
    return `<section class="card vg"><div class="vg-h"><h2>Acerto, verba por verba</h2><span class="vg-dt">contratado em ${e.adm ? fmtD(e.adm) : "—"} · pago até ${e.paga ? fmtD(e.paga) : "—"}</span></div><div class="tblwrap"><table class="tbl" id="tHolerite"><tr><th>Descrição</th><th>Referência</th><th>Recebo</th><th>Desconto</th></tr>${v.map((x) => tr(x, 0)).join("")}${d.map((x) => tr(x, 1)).join("")}<tr class="total"><td>Total</td><td></td><td>${R(soma(v))}</td><td class="neg">${R(soma(d))}</td></tr><tr class="total liq"><td>Líquido a receber</td><td></td><td>${R(e.resc)}</td><td></td></tr></table></div><p class="muted small">O INSS sai só do saldo de salário e do 13º, cada um calculado separado. Aviso prévio indenizado e férias da rescisão não têm INSS nem imposto. Se o desligamento for no começo do mês, antes do pagamento, o salário do mês anterior cai normalmente e fica fora desta conta. O FGTS com a multa e o seguro-desemprego são pagos à parte.</p></section>`;
  }
  function renderFgts() {
    const f = DATA.fgts, e = DATA.emerg, el = $("fgtsBox"); if (!f || !e) { el.innerHTML = `<section class="card vg"><p class="vg-frase">Falta a aba EMERGÊNCIA na planilha.</p></section>`; return; }
    const dias = f.conf ? Math.round((hoje12() - f.conf) / 864e5) : 99, dS = f.data ? Math.round((hoje12() - f.data) / 864e5) : 0, l = e.mes.slice(0, 12), col = (g) => l.map(g).join("");
    const tl = (n, k, c = "", q = 1) => q ? `<tr class="${c}"><td>${n}</td>${col((x) => `<td class="${(k === "falta" || k === "atr") && x[k] > 0.5 ? "neg" : ""}">${x[k] > 0.5 || k[0] === "f" ? R0(x[k]) : "—"}</td>`)}</tr>` : "", tem = (k) => l.some((x) => x[k] > 0.5);
    const sp = (n) => `<tr class="sep"><td style="font-weight:700;padding-top:18px">${n}</td>${col(() => "<td></td>")}</tr>`, ate = (n) => lab(addM(e.mes[0].m, n));
    const p1 = e.cai.find((x) => /^Acerto/.test(x.n)), sal = e.cai.find((x) => /^Salário/.test(x.n));
    el.innerHTML = `<section class="card vg"><div class="vg-h"><h2>Se eu fosse desligado hoje</h2><span class="vg-dt">simulação de ${e.hoje ? fmtD(e.hoje) : "—"}, sem justa causa</span></div>
      <div class="vg-hoje em-top"><div class="vg-posso"><span>Acerto, até ${d2(e.paga)}</span><b>${R(e.resc)}</b></div><div class="vg-posso"><span>FGTS com a multa</span><b>${R(e.fgT)}</b></div><div class="vg-posso"><span>Seguro-desemprego</span><b>${R(e.seg)}</b><p>${e.n}x de ${R(e.parc)}, a partir de ${e.pri ? d2(e.pri) : "—"}</p></div><div class="vg-posso"><span>Total que vai entrar</span><b>${R(e.total)}</b></div></div>
      <p class="vg-frase"><b>Até o acerto cair${p1 ? ", em " + d2(p1.d) : ""}:</b> pago as contas com <b>${R(e.tConta)}</b> da conta e <b>${R(e.tRes)}</b> da reserva.${sal ? ` O salário do mês anterior (${R(sal.v)}) cai normalmente em ${d2(sal.d)}.` : ""}${e.atr > 0.5 ? ` <b class="neg">Faltam ${R(e.atr)}</b>, que atrasam até o acerto.` : ""}</p>
      <p class="vg-frase"><b>Depois:</b> acerto, FGTS e seguro entram na conta e viram um dinheiro só. ${/^SIM/.test(e.paga1) ? "O seguro paga as contas do mês sozinho." : `O seguro sozinho <b class="neg">não paga</b> as contas do mês; o resto sai desse dinheiro.`} Quando o seguro acabar, ainda tenho <b>${R(e.fim)}</b>, contando a reserva. As contas ficam pagas até <b>${ate(e.meses)}</b> sem mexer de novo na reserva${e.mesesR > e.meses ? `, ou até <b>${ate(e.mesesR)}</b> usando ela` : ""}.</p></section>
      <section class="card vg"><div class="vg-h"><h2>Quando cada dinheiro cai</h2><span class="vg-dt">hoje tenho ${R(e.conta0)} na conta e ${R(e.res0)} na reserva</span></div><div class="tblwrap"><table class="tbl" id="tCai"><tr><th>O que entra</th><th>Dia</th><th>Valor</th></tr>${e.cai.map((x) => `<tr><td>${x.n}</td><td>${fmtD(x.d)}</td><td>${R(x.v)}</td></tr>`).join("")}<tr class="total"><td>Total</td><td></td><td>${R(e.total)}</td></tr></table></div></section>
      ${holerite(e)}
      <section class="card vg"><div class="vg-h"><h2>Mês a mês: de onde sai o dinheiro</h2><span class="vg-dt">primeiro a conta, depois a reserva, depois o que cair</span></div><div class="min-meses" id="emMeses"></div><div class="tblwrap"><table class="tbl" id="tEmerg"><tr><th>Mês</th>${col((x) => `<th>${lab(x.m)}</th>`)}</tr>${tl("Contas para pagar <small>minha parte, com comida e parcelas</small>", "contas", "total")}${tl("Vencem antes do acerto", "antes")}${sp("De onde eu tiro")}${tl("Da conta <small>o que eu já tinha</small>", "dC")}${tl("Da reserva", "dR")}${tl("Do acerto, FGTS e seguro", "dA")}${tl("Atrasa até o acerto cair", "atr", "", tem("atr"))}${tl("Falta dinheiro", "falta", "total", tem("falta"))}${sp("O que entra na conta")}${tl("Salário do mês anterior", "eSal", "", tem("eSal"))}${tl("Acerto", "eAc")}${tl("FGTS com a multa", "eFg")}${tl("Seguro-desemprego", "seg")}${sp("Como termino o mês")}${tl("Conta <small>tudo junto</small>", "fC")}${tl("Reserva", "fR")}${tl("Dinheiro total", "fT", "total")}</table></div></section>
      <section class="card vg"><div class="vg-h"><h2>FGTS e quitar as parcelas</h2></div><div class="vg-hoje em-2">
      <div class="vg-tenho"><span>FGTS</span><dl>${ln2(`Saldo em ${f.data ? fmtD(f.data) : "—"}`, e.fg)}${ln2("Depósito sobre a rescisão (8%)", e.dep)}${ln2("Multa de 40%", e.multa)}${ln2("Total", e.fgT, "tot")}</dl><p class="muted small">${dS > 45 ? "⚠️ Saldo com mais de 45 dias. Mande o novo ao Gemini." : f.hist.length > 1 ? `${R(f.saldo - f.hist[f.hist.length - 2].v)} a mais que o saldo anterior.` : ""}</p><p class="muted small">Teto do seguro: ${esc(f.status.toLowerCase())}, conferido em ${f.conf ? fmtD(f.conf) : "—"} (${esc(f.fonte)}).${dias > 45 ? " ⚠️ Peça ao Gemini para conferir de novo." : ""}</p></div>
      <div class="vg-tenho"><span>Se eu quitar todas as parcelas na saída</span><dl>${ln2("Acerto + FGTS com a multa", e.saida)}${ln2("Minhas parcelas que faltam", -e.div)}${ln2(e.quita < 0 ? "Falta" : "Sobra", e.quita, "tot")}${ln2("Custo do mês depois disso", e.custo)}${ln2("Parcela do seguro", e.parc)}</dl><p class="muted small">Só compensa quitar antes se o banco der desconto. Sem desconto, é mais seguro ficar com o dinheiro na mão.</p></div></div><p class="muted small">${esc(e.nota)}</p></section>`;
    const bs = $("emMeses"), mostra = (q) => { bs.querySelectorAll("button").forEach((b, i) => b.classList.toggle("on", i === q)); $("tEmerg").querySelectorAll("tr").forEach((tr) => [...tr.children].forEach((c, i) => { if (i) c.classList.toggle("mes-on", i === q + 1); })); };
    bs.innerHTML = l.map((x) => `<button type="button">${lab(x.m)}</button>`).join(""); bs.querySelectorAll("button").forEach((b, i) => b.addEventListener("click", () => mostra(i))); mostra(0);
  }
  // ---------- documentos ----------
  const chaveDoc = (n) => norm(baseConta(txt(n)).replace(/^fatura (do |da |de )?/i, ""));
  const docsDe = (nome, m) => (DATA.docs || []).filter((d) => d.ok && chaveDoc(d.conta) === chaveDoc(nome) && (!m || d.mes === m));
  const lkDoc = (nome, m, texto) => { const d = docsDe(nome, m)[0]; return d ? `<a class="doc-lk" href="${esc(d.link)}" target="_blank" rel="noopener noreferrer" title="Abrir o documento">${texto}</a>` : texto; };
  function renderDocs() {
    const l = (DATA.docs || []).slice(), ok = l.filter((d) => d.ok).sort((a, b) => (a.mes === b.mes ? a.conta.localeCompare(b.conta) : a.mes < b.mes ? 1 : -1)), pend = l.filter((d) => !d.ok), ms = [...new Set(ok.map((d) => d.mes))];
    const a = (d, n) => `<a class="doc-lk" href="${esc(d.link)}" target="_blank" rel="noopener noreferrer" title="Abrir o documento">${esc(n)}</a>`;
    $("docsBox").innerHTML = (pend.length ? `<section class="card vg"><p class="ia-av">⚠️ ${pend.length} ${pend.length === 1 ? "documento está incompleto" : "documentos estão incompletos"} na planilha. Peça ao Gemini para completar.</p><div class="doc-l">${pend.map((d) => a(d, d.nome || "documento sem nome")).join("")}</div></section>` : "") +
      (ms.length ? ms.map((m) => `<section class="card vg"><div class="vg-h"><h2>${lab(m)}</h2><span class="vg-dt">clique no nome para abrir</span></div><div class="tblwrap"><table class="tbl tDocs"><tr><th>Conta</th><th>Tipo</th><th>Valor</th></tr>${ok.filter((d) => d.mes === m).map((d) => `<tr><td>${a(d, d.conta)}</td><td>${esc(d.tipo)}</td><td>${d.valor ? R(d.valor) : "—"}</td></tr>`).join("")}</table></div></section>`).join("")
        : `<section class="card vg"><div class="vg-h"><h2>Documentos</h2></div><p class="vg-frase">Ainda não há documentos. Suba o PDF no Drive e mande ao Gemini com o link: ele aparece aqui e no nome da conta, no mês dela.</p></section>`);
  }
  // última atualização e análise da IA
  function renderDiario() {
    const l = DATA.diario || [], u = l[l.length - 1], el = $("vgIA"); if (!u) { el.innerHTML = `<div class="vg-h"><h2>Análise da IA</h2></div><p class="vg-frase">Ainda não há análise. Ela aparece aqui quando a IA registra uma linha na aba DIÁRIO.</p>`; return; }
    const q = (x) => `${x.data ? fmtD(x.data) : "—"}${x.hora ? " às " + esc(x.hora) : ""}`, dias = u.data ? Math.round((hoje12() - new Date(u.data.getFullYear(), u.data.getMonth(), u.data.getDate(), 12)) / 864e5) : 0, novas = DATA.linhasEntrada - u.linhas;
    const av = novas > 0 ? `${novas} ${novas === 1 ? "lançamento entrou" : "lançamentos entraram"} depois desta análise. Peça uma nova ao Gemini.` : dias > 7 ? `Esta análise tem ${dias} dias. Peça uma nova ao Gemini.` : "";
    el.innerHTML = `<div class="vg-h"><h2>Análise da IA</h2><span class="vg-dt">Última atualização: <b>${q(u)}</b>${u.quem ? " · " + esc(u.quem) : ""}</span></div>${av ? `<p class="ia-av">⚠️ ${av}</p>` : ""}<p class="ia-txt">${esc(u.analise)}</p><p class="ia-oque"><b>O que foi atualizado:</b> ${esc(u.oque)}</p>` +
      (l.length > 1 ? `<details class="min-ess"><summary>Ver atualizações anteriores</summary><ul class="ia-hist">${l.slice(0, -1).reverse().slice(0, 15).map((x) => `<li><b>${q(x)}</b> ${esc(x.oque)}</li>`).join("")}</ul></details>` : "");
  }
  function renderMinimo() {
    const ms = horizonte(addM(REF.mes, 1)).filter((m) => DATA.min[m]).slice(0, 6), M = DATA.min, a = ms[0]; if (!a) return;
    const x = M[a], ln = (n, f, c = "") => `<tr class="${c}"><td>${n}</td>${ms.map((m) => { const v = f(m); return `<td class="${c === "dif" ? (v < 0 ? "neg" : "pos") : ""}">${c === "dif" ? (v < 0 ? "faltam " : "sobram ") + R0(Math.abs(v)) : R0(v)}</td>`; }).join("")}</tr>`;
    const nao = ms.filter(semLivre), sim = ms.filter((m) => !semLivre(m)), lista = (l) => l.map(lab).join(", ").replace(/, ([^,]*)$/, " e $1");
    $("minTxt").innerHTML = `Primeiro as contas. Só tem dinheiro livre se, com tudo pago, sobrar pelo menos o mínimo de ${P(DATA.pisoL)} da renda.` + (nao.length ? ` Em <b>${lista(nao)}</b> não sobra: <b class="neg">não tem dinheiro para gastar livre, a não ser que tire da reserva de emergência.</b>` : "") + (sim.length ? ` Em <b>${lista(sim)}</b> dá para gastar.` : "");
    $("tMinimo").innerHTML = `<tr><th>1. Contas do mês</th>${ms.map((m) => `<th>${lab(m)}</th>`).join("")}</tr>` + ln("Contas essenciais", (m) => M[m].ess) + ln("Comida <small>paga pelo Flash</small>", (m) => M[m].com) + ln("Parcelas nas faturas", (m) => M[m].parc) + ln("Assinaturas que pago hoje", (m) => M[m].ass) +
      (ms.some((m) => Math.abs(M[m].out) > 0.5) ? ln("Outras cobranças da fatura <small>o banco informou, ainda sem item</small>", (m) => Math.abs(M[m].out) < 0.5 ? 0 : M[m].out) : "") + ln("Total das contas", (m) => M[m].contas, "total") + ln("O que entra <small>renda + Flash</small>", (m) => M[m].entra) + ln("Depois das contas", (m) => M[m].depois, "dif") +
      `<tr class="sep"><td>2. Gastos livres</td>${ms.map(() => "<td></td>").join("")}</tr>` + ln(`Mínimo <small>${P(DATA.pisoL)} da renda</small>`, (m) => M[m].liv) +
      `<tr class="tem"><td>Tem dinheiro para gastar livre?</td>${ms.map((m) => semLivre(m) ? '<td class="neg">NÃO</td>' : '<td class="pos">SIM</td>').join("")}</tr>` + ln("Posso gastar", (m) => DATA.div[m].gastar) + (ms.some((m) => M[m].usei > 0.5) ? ln("Já gastei no cartão", (m) => M[m].usei) : "") + ln("Se quiser o mínimo, tirar da reserva", (m) => M[m].tirar) +
      `<tr class="sep"><td>3. Reserva</td>${ms.map(() => "<td></td>").join("")}</tr>` + ln(`Mínimo para guardar <small>${P(DATA.pisoR)} da renda</small>`, (m) => M[m].res) + ln("Consigo guardar", (m) => M[m].guarda);
    // no celular aparece um mês por vez
    const bs = $("minMeses"); const mostra = (q) => { bs.querySelectorAll("button").forEach((b, i) => b.classList.toggle("on", i === q)); ["tMinimo", "tMinEss"].forEach((id) => $(id).querySelectorAll("tr").forEach((tr) => [...tr.children].forEach((c, i) => { if (i) c.classList.toggle("mes-on", i === q + 1); }))); };
    bs.innerHTML = ms.map((m) => `<button type="button">${lab(m)}</button>`).join(""); bs.querySelectorAll("button").forEach((b, i) => b.addEventListener("click", () => mostra(i))); setTimeout(() => mostra(0), 0);
    const fx = DATA.fixos.filter((f) => f.paga !== "VR" && f.cat !== "Reserva/Investimento" && f.cat !== "Assinaturas" && f.custo > 0 && ms.some((m) => ativo(f, m)));
    const nm = {}; fx.forEach((f) => { const n = nomeCurto(f.desc); nm[n] = nm[n] || []; nm[n].push(f); });
    $("tMinEss").innerHTML = `<tr><th>Conta essencial, minha parte</th>${ms.map((m) => `<th>${lab(m)}</th>`).join("")}</tr>` + Object.entries(nm).map(([n, fs]) => `<tr><td>${esc(n)}</td>${ms.map((m) => { const v = fs.filter((f) => ativo(f, m)).reduce((s, f) => s + f.custo, 0); return `<td>${v ? R(v) : "—"}</td>`; }).join("")}</tr>`).join("");
  }
  function renderResumo(k) {
    renderDiario(); renderMinimo();
    const meses = [0, 1, 2, 3].map((n) => mesRes(addM(k, n))).filter(Boolean);
    $("vgHoje").innerHTML = htmlHoje();
    $("vgMeses").innerHTML = `<div class="vg-h"><h2>${lab(k)} e os próximos meses</h2><span class="vg-dt">compra no cartão usa o limite do mês da fatura</span></div><div class="vg-grid">${meses.map(htmlMes).join("")}</div>`;
    // quando chego lá
    $("vgAliT").innerHTML = fraseFixas(k);
    $("vgObjs").innerHTML = objetivos(["min", "res15", "res6", "fixq", "fix"]).map((x) => `<li><b>${x.titulo}</b><span>${x.txtQ}</span><small>hoje: ${x.hoje}${x.quando ? " · " + x.quando : ""}</small></li>`).join("");
    { const ms = horizonte(k), ch = quandoChega() || semParcelas(), n = ch && ch > k ? diffM(k, ch) + 1 : 12; serieFixas("cAlivio", ms.slice(0, Math.max(12, Math.min(18, n)))); }
    // atenção: só o que pede ação
    const h = hoje12(), av = [], cs = contasMes(k).filter((c) => !c.pago), venc = cs.filter((c) => { const d = diaVenc(k, c.dia); return d && d < h; });
    DATA.confere.filter((c) => c[1] && c[1] !== "OK").forEach((c) => av.push(["bad", `Planilha: ${esc(c[0])}. ${esc(c[1])}`]));
    venc.forEach((c) => av.push(["bad", `Conta vencida: ${esc(c.nome)}, ${R(c.valor)}`]));
    if (k <= REF.mes) { const rc = receber(k).filter((r) => !r.semCaixa); statusReceber(k, rc); const g = {}; rc.forEach((r) => { const f = r.valor - Math.min(r.valor, r.pago || 0); if (f > 0.1) g[r.pessoa] = (g[r.pessoa] || 0) + f; });
      Object.entries(g).forEach(([p, v]) => av.push(["warn", `${esc(p)} ainda deve ${R(v)} de ${lab(k)}`])); }
    $("vgAtencao").hidden = !av.length;
    $("vgAtencao").innerHTML = `<div class="vg-h"><h2>Precisa de ação</h2></div><ul class="vg-av">${av.map(([c, t]) => `<li class="${c}">${t}</li>`).join("")}</ul>`;
    if ($("vgMais").open) renderGraficos(k);
  }
  $("vgVerObj").addEventListener("click", (e) => { e.preventDefault(); vaiPara("obj", "objCards"); });
  document.querySelectorAll("details.vg-mais").forEach((d) => d.addEventListener("toggle", () => { if (!d.open || !DATA) return; if (d.id === "vgMais") renderGraficos(F.mes); else renderAll(); }));
  function renderGraficos(k) {
    const cor = pal(), cs = contasMes(k), pagas = cs.filter((c) => c.pago), pend = cs.filter((c) => !c.pago);
    const tPago = pagas.reduce((s, c) => s + (c.pago.valor || c.valor), 0), tPend = pend.reduce((s, c) => s + c.valor, 0);
    // ---- gráficos (clique = tela cheia com link para a fonte)
    const rg = range(), L = rg.map(lab), ix = rg.map(idx), pr = DATA.proj;
    const sai = ix.map((q) => Math.abs(pr.fixos[q] || 0) + Math.abs(pr.parcelas[q] || 0) + Math.abs(pr.variaveis[q] || 0));
    draw("ovFluxo", "bar", L, [ds("Entradas", ix.map((q) => pr.entradas[q] || 0), cor[0]), ds("Saídas", sai, cor[5]),
      ds("Sobra", ix.map((q) => pr.sobra[q] || 0), cor[1], { type: "line", fill: false, borderWidth: 2.5, tension: 0.35, datalabels: { display: false } })], baseOpts(false, (v) => R0(v)));
    charts.ovFluxo.options.plugins.datalabels.display = false; charts.ovFluxo.update("none");
    $("ovContasT").textContent = `${pagas.length} de ${cs.length} pagas`;
    draw("ovContas", "doughnut", ["Pago", "Falta pagar"], [{ data: [Math.round(tPago * 100) / 100, Math.round(tPend * 100) / 100], backgroundColor: [cor[1], cor[5]], borderWidth: 0, hoverOffset: 6 }], donutOpts(R));
    const rs = rg.map(rendimentos), cats = CAT_REND.filter(([c]) => c !== "vr" && rs.some((x) => x[c])), cc = [cor[0], cor[2], cor[3], cor[1], cor[4], css("--muted")];
    const or = draw("ovRend", "bar", L, cats.map(([c, n], z) => ds(n, rs.map((x) => Math.round(x[c] * 100) / 100), cc[z % cc.length])), baseOpts(true, (v) => R0(v)));
    or.options.plugins.datalabels.display = false; or.update("none");
    const ct = catsMes(k), top = ct.cats.slice(0, 6), resto = ct.cats.slice(6).reduce((s, c) => s + c[1], 0); if (resto > 0.005) top.push(["Outros", resto]);
    $("ovCatT").textContent = (ct.real ? "realizado" : "previsto") + " em " + lab(k);
    draw("ovCat", "doughnut", top.map((c) => c[0]), [{ data: top.map((c) => Math.round(c[1] * 100) / 100), backgroundColor: top.map((_, z) => [cor[0], cor[1], cor[2], cor[3], cor[4], cor[5], css("--muted")][z % 7]), borderWidth: 0, hoverOffset: 6 }], donutOpts(R));
    const ms = DATA.meses.filter((m) => DATA.plano[m] && m >= REF.mes).slice(0, 14);
    const orr = draw("ovRes", "line", ms.map(lab), [ds("Conta + reserva", ms.map((m) => (DATA.plano[m] || {}).reservaAc || 0), cor[1], { fill: true, backgroundColor: (ctx) => { const ar = ctx.chart.chartArea; if (!ar) return cor[1] + "33"; const g = ctx.chart.ctx.createLinearGradient(0, ar.top, 0, ar.bottom); g.addColorStop(0, cor[1] + "66"); g.addColorStop(1, cor[1] + "00"); return g; }, borderWidth: 3, tension: 0.35, pointRadius: 0, datalabels: { display: (c) => c.dataIndex === ms.length - 1, align: "top" } })], baseOpts(false, (v) => R0(v)));
    orr.options.plugins.legend.display = false; orr.update("none");
    const pend2 = pendencias(k).mes, pes = Object.keys(pend2).filter((p) => pend2[p].d > 0.005);
    $("ovRecT").textContent = lab(k);
    const orc = draw("ovRec", "bar", pes, [ds("Recebido", pes.map((p) => Math.round(pend2[p].r * 100) / 100), cor[1]), ds("Falta", pes.map((p) => Math.round(pend2[p].pend * 100) / 100), cor[5])], baseOpts(true, (v) => R0(v), { indexAxis: "y" }));
    orc.update("none");
    const ml = DATA.meses.filter((m) => m >= k).slice(0, 14), vl = ml.map((m) => Math.round(parcelasMeu(m) * 100) / 100);
    const ol = draw("ovLibera", "line", ml.map(lab), [ds("Minhas parcelas", vl, cor[3], { fill: true, backgroundColor: cor[3] + "26", stepped: true, borderWidth: 2.5, pointRadius: 0, datalabels: { display: (c) => c.dataIndex === 0 || vl[c.dataIndex - 1] - vl[c.dataIndex] > 150, align: "top" } })], baseOpts(false, (v) => R0(v)));
    ol.options.plugins.legend.display = false; ol.update("none");
    document.querySelectorAll("#tab-geral .ov-c").forEach((c) => { const cv = c.querySelector("canvas"); if (!cv) return; cv.onclick = () => abrirZoom(cv.id); });
  }

  // ================= FLUXO DIÁRIO DO MÊS =================
  // Fluxo do mês: tudo o que entra soma (acumula), cada conta sai no dia em que vence (paga em dia).
  // Começa do zero no dia 1. O que foi pago antes do dia 1 não pesa neste mês (saiu do dinheiro do mês anterior).
  function fluxoDiario(k) {
    const [y, m] = k.split("-").map(Number), nd = new Date(y, m, 0).getDate(), h = hoje12(), cal = mesAtual();
    const atual = k === cal, passado = k < cal, dHoje = atual ? h.getDate() : passado ? nd + 1 : 0; let antes = 0;
    const dia = (d) => Math.min(nd, Math.max(1, d.getDate())), ev = [];
    const naData = (d, fallback) => (d && d.getFullYear() === y && d.getMonth() + 1 === m ? dia(d) : fallback);
    const dt = (s) => (s ? new Date(s + "T12:00:00") : null);
    // entradas do mês (o Flash fica fora: é cartão de alimentação)
    eventosMes(k).filter((e) => !e.vr).forEach((e) => { const d = naData(e.d, 5); ev.push({ d, n: e.n, v: e.v, feito: atual ? d < dHoje : passado }); });
    // reembolsos de terceiros: o que já pagaram entra na data do pagamento; o que falta entra no vencimento
    const rc = receber(k); statusReceber(k, rc); const por = {};
    const soma = (d, n, v, feito) => { const key = n + "|" + d + "|" + feito; (por[key] = por[key] || { d, n, v: 0, feito }).v += v; };
    rc.forEach((r) => { if (r.semCaixa) return; const pago = Math.min(r.valor, r.pago || 0), falta = r.valor - pago, dv = naData(r.quando, 15);
      if (pago > 0.009) soma(naData(dt(r.dataPago), dv), "Reembolso " + r.pessoa, pago, true);
      if (falta > 0.1) soma(dv, "Reembolso " + r.pessoa, falta, false); });
    Object.values(por).forEach((o) => ev.push(o));
    // contas do mês: todas consideradas pagas no vencimento (as já pagas, na data do pagamento)
    contasMes(k).forEach((c) => { const dv = naData(diaVenc(k, c.dia), 10), v = c.pago && c.pago.valor ? c.pago.valor : c.valor;
      if (c.tipo === "Outro") return;
      if (c.pago && c.pago.data && c.pago.data.slice(0, 7) < k) { antes += v; return; }
      if (c.pago) ev.push({ d: naData(dt(c.pago.data), dv), n: c.nome, v: -v, feito: true });
      else ev.push({ d: dv, n: c.nome, v: -v, vencida: atual && dv < dHoje }); });
    DATA.lanc.filter((l) => l.ini === k && l.paga !== "VR" && !DATA.cartoes.includes(l.paga)).forEach((l) => { if (l.data.slice(0, 7) < k) { antes += l.valor; return; } ev.push({ d: naData(dt(l.data), 1), n: l.desc, v: -l.valor, feito: true }); });
    const ini = k === addM(cal, 1) ? Math.max(0, DATA.hoje.saldo - DATA.hoje.pend) : 0, dias = []; let s = ini;
    for (let d = 1; d <= nd; d++) {
      const doDia = ev.filter((e) => e.d === d), ent = doDia.filter((e) => e.v > 0).reduce((t, e) => t + e.v, 0), sai = doDia.filter((e) => e.v < 0).reduce((t, e) => t + e.v, 0);
      s += ent + sai; dias.push({ d, ent, sai, saldo: Math.round(s * 100) / 100, ev: doDia });
    }
    // mês atual: a linha parte do que existe na conta hoje; o que já passou não gera alerta
    if (atual) { let c = DATA.hoje.saldo + ev.filter((e) => !e.feito && e.d < dHoje).reduce((t, e) => t + e.v, 0); dias.forEach((x) => { if (x.d < dHoje) { x.saldo = null; return; } c += x.ev.filter((e) => !e.feito).reduce((t, e) => t + e.v, 0); x.saldo = Math.round(c * 100) / 100; }); }
    const d0 = atual ? dHoje : Math.min(...ev.map((e) => e.d), nd), min = dias.filter((x) => x.d >= d0).reduce((a, x) => (a == null || x.saldo < a.saldo ? x : a), null);
    const hojeS = atual ? DATA.hoje.saldo : null;
    return { k, nd, dias, ev, ini, antes, passado, atual, dHoje, min, hojeS, fim: dias[nd - 1].saldo };
  }
  function renderFluxoDia(k) {
    const box = $("fluxoDia"); if (!box) return; const f = fluxoDiario(k), cor = pal(), mm = k.slice(5);
    const L = f.dias.map((x) => pad(x.d) + "/" + mm);
    const prox = f.ev.filter((e) => !f.atual || !e.feito).sort((a, b) => a.d - b.d || b.v - a.v);
    let run = f.atual ? f.hojeS : f.ini; const lista = prox.map((e) => { run += e.v; return Object.assign({ depois: run }, e); });
    const neg = !f.passado && f.min && f.min.saldo < -0.005;
    $("fdInfo").innerHTML = `<div class="fd-k"><span>Início do mês</span><b>${R(f.ini)}</b><em>${f.atual ? "o gráfico parte do saldo de hoje" : f.ini ? "o que resta na conta" : "começa do zero"}</em></div>
      ${f.atual ? `<div class="fd-k"><span>Hoje (${pad(f.dHoje)}/${mm})</span><b class="${f.hojeS < -0.005 ? "neg" : ""}">${R(f.hojeS)}</b><em>saldo da conta</em></div>` : ""}
      <div class="fd-k"><span>Menor saldo${f.atual ? " daqui para frente" : ""}</span><b class="${neg ? "neg" : ""}">${f.min ? R(f.min.saldo) : "—"}</b><em>${f.min ? "em " + pad(f.min.d) + "/" + mm : ""}</em></div>
      <div class="fd-k"><span>Sobra no fim do mês</span><b class="${f.fim < 0 ? "neg" : "pos"}">${R(f.fim)}</b><em>já com os gastos lançados</em></div>${f.antes > 0.005 ? `<div class="fd-k"><span>Pago antes do dia 1</span><b>${R(f.antes)}</b><em>saiu do dinheiro do mês anterior</em></div>` : ""}`;
    const ds1 = ds("Entradas", f.dias.map((x) => (x.ent ? Math.round(x.ent * 100) / 100 : null)), cor[1], { stack: "m", datalabels: { display: false } });
    const ds2 = ds("Saídas", f.dias.map((x) => (x.sai ? Math.round(x.sai * 100) / 100 : null)), cor[5], { stack: "m", datalabels: { display: false } });
    const ds3 = { type: "line", label: "Sobra acumulada (contas pagas em dia)", data: f.dias.map((x) => x.saldo), borderColor: cor[0], backgroundColor: cor[0], borderWidth: 3, stepped: true, pointRadius: f.dias.map((x) => (x.ev.length ? 4 : 0)), pointBackgroundColor: f.dias.map((x) => (x.saldo != null && x.saldo < 0 ? css("--bad") : cor[0])), pointBorderColor: css("--surface-solid"), pointBorderWidth: 2, spanGaps: false, order: 0,
      datalabels: { align: "top", offset: 4, color: (c) => (c.dataset.data[c.dataIndex] < 0 ? css("--bad") : css("--ink2")), font: { size: 10, weight: "700" }, display: (c) => { const x = f.dias[c.dataIndex]; return !isMobile() && x.ev.length && Math.abs(x.ent + x.sai) > 150; }, formatter: (v) => R0(v) } };
    const o = baseOpts(false, (v) => R0(v));
    o.scales.x.stacked = true; o.scales.y.stacked = false; o.scales.x.ticks = { color: css("--ink2"), maxRotation: 0, autoSkip: true, autoSkipPadding: 8, callback: (v, i) => L[i].slice(0, 2) };
    o.plugins.tooltip.callbacks = { title: (it) => "Dia " + L[it[0].dataIndex], label: () => null,
      afterBody: (it) => { const x = f.dias[it[0].dataIndex], out = x.ev.map((e) => (e.v > 0 ? "▲ " : "▼ ") + e.n + ": " + R(Math.abs(e.v)) + (e.feito ? " ✓" : e.vencida ? " (vencida)" : ""));
        out.push("", "Sobra acumulada no fim do dia: " + R(x.saldo)); return out.length ? out : ["Sem movimento"]; } };
    o.plugins.tooltip.filter = (t) => t.datasetIndex === 0; o.interaction = { mode: "index", intersect: false };
    if (f.atual) o.plugins.annotation = undefined;
    const ch = draw("cFluxoDia", "bar", L, [ds3, ds1, ds2], o);
    ch.$hoje = f.atual ? f.dHoje - 1 : null;
    $("fdLista").innerHTML = lista.length ? lista.slice(0, 10).map((e) => `<div class="fd-ev ${e.v > 0 ? "in" : "out"} ${e.vencida ? "venc" : ""}"><span class="d">${pad(e.d)}/${mm}</span><span class="n">${esc(e.n)}${e.vencida ? " · vencida" : ""}</span><span class="v">${e.v > 0 ? "+" : "−"} ${R(Math.abs(e.v))}</span><span class="s ${e.depois < 0 ? "neg" : ""}">saldo ${R(e.depois)}</span></div>`).join("") + (lista.length > 10 ? `<p class="muted small">+ ${lista.length - 10} movimento(s) no gráfico</p>` : "")
      : `<p class="muted small">Nenhum movimento previsto para o resto do mês.</p>`;
    $("fdAviso").innerHTML = neg ? `<span class="icon-bad">Em ${pad(f.min.d)}/${mm} faltam ${R(-f.min.saldo)} na conta para pagar o que vence até esse dia.</span>` : `<span class="icon-ok">${f.passado ? "Mês encerrado." : "O dinheiro da conta cobre tudo que vence até o fim do mês."}</span>`;
  }
  // linha vertical "hoje" no fluxo diário
  Chart.register({ id: "linhaHoje", afterDatasetsDraw(ch) { if (ch.$hoje == null || !ch.scales.x) return; const x = ch.scales.x.getPixelForValue(ch.$hoje), a = ch.chartArea, c = ch.ctx;
    c.save(); c.strokeStyle = css("--warn"); c.setLineDash([4, 4]); c.lineWidth = 1.5; c.beginPath(); c.moveTo(x, a.top); c.lineTo(x, a.bottom); c.stroke();
    c.setLineDash([]); c.fillStyle = css("--warn"); c.font = "600 11px Inter, sans-serif"; c.fillText("hoje", x + 4, a.top + 12); c.restore(); } });

  // ================= TARIFAS DA CEMIG =================
  const ORD_B = ["verde", "amarela", "vermelha 1", "vermelha 2"];
  const bandK = (b) => { const t = txt(b).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, ""); return /verm.*(2|ii)/.test(t) ? "vermelha 2" : /verm/.test(t) ? "vermelha 1" : /amarel/.test(t) ? "amarela" : /verde/.test(t) ? "verde" : null; };
  const f5 = (v) => (v == null ? "—" : "R$ " + v.toFixed(5).replace(".", ","));
  const f3 = (v) => (v == null ? "—" : "R$ " + v.toFixed(3).replace(".", ","));
  function tarifaCemig() {
    const T = DATA.tarifas; if (!T || !T.hist) return null; const ds_ = Object.keys(T.hist).sort(); if (!ds_.length) return null;
    const pega = (d) => { const o = {}; Object.entries(T.hist[d]).forEach(([b, v]) => { const k = bandK(b); if (k) o[k] = v; }); return o; };
    return { data: ds_[ds_.length - 1], t: pega(ds_[ds_.length - 1]), ant: ds_.length > 1 ? { data: ds_[ds_.length - 2], t: pega(ds_[ds_.length - 2]) } : null, band: T.band || {} };
  }
  function checaCemig() {
    const tc = tarifaCemig(); if (!tc) return null;
    const al = [], dt = (s) => s.split("-").reverse().join("/");
    for (let i = 1; i < ORD_B.length; i++) { const x = tc.t[ORD_B[i - 1]], y = tc.t[ORD_B[i]]; if (x && y && y <= x) al.push({ nv: "bad", t: `A tabela da Cemig não faz sentido: ${ORD_B[i]} (${f5(y)}) deveria ser mais cara que ${ORD_B[i - 1]} (${f5(x)}). Confira a aba Tarifas Cemig.` }); }
    if (!tc.t.verde) al.push({ nv: "bad", t: "Falta a tarifa da bandeira verde na aba Tarifas Cemig." });
    if (tc.t.verde && (tc.t.verde < 0.4 || tc.t.verde > 2)) al.push({ nv: "bad", t: `Tarifa verde de ${f5(tc.t.verde)} por kWh parece errada (esperado entre R$ 0,40 e R$ 2,00). Confira se não foi copiada por 1.000 kWh.` });
    if (tc.ant && tc.ant.t.verde && tc.t.verde) { const v = tc.t.verde / tc.ant.t.verde - 1;
      if (Math.abs(v) > 0.15) al.push({ nv: "bad", t: `A tarifa verde mudou ${fPct(v)} entre ${dt(tc.ant.data)} e ${dt(tc.data)}. Reajuste da Cemig costuma ser bem menor: confira se o valor está certo.` });
      else if (Math.abs(v) > 0.00001) al.push({ nv: "info", t: `Tarifa nova desde ${dt(tc.data)}: verde ${fPct(v)} em relação à tabela de ${dt(tc.ant.data)}.` }); }
    const serie = serieConta("Luz / Energia", "Conta").filter((x) => x.kwh && x.real);
    const L = serie.map((x) => { const ref = x.ref || addM(x.m, -1), bd = tc.band[ref] ? bandK(tc.band[ref]) : null, base = bd ? tc.t[bd] || null : null, rk = x.v / x.kwh;
      return { m: x.m, ref, bd, base, rk, v: x.v, kwh: x.kwh, fator: base ? rk / base : null }; });
    const med = (arr) => { if (!arr.length) return null; const s = arr.slice().sort((a, b) => a - b), n = s.length; return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; };
    L.forEach((l, i) => { l.fatorRef = med(L.filter((o, j) => j !== i && o.fator).map((o) => o.fator));
      if (!l.bd) l.st = "semband"; else if (l.base && l.fatorRef) { l.esp = l.base * l.fatorRef * l.kwh; l.dif = l.v - l.esp; l.difP = l.dif / l.esp; l.st = l.difP > 0.04 ? "acima" : l.difP < -0.04 ? "abaixo" : "ok"; } else l.st = "ok"; });
    L.forEach((l, i) => { const p = L[i - 1], msgs = [];
      if (l.st === "semband") al.push({ nv: "warn", m: l.m, t: `Conta de ${lab(l.m)}: falta a bandeira de ${lab(l.ref)} na aba Tarifas Cemig, então não dá para conferir.` });
      if (l.st === "acima") msgs.push(`veio ${R(l.dif)} (${fPct(l.difP)}) acima do esperado pela tarifa com bandeira ${l.bd} em ${lab(l.ref)} (esperado ≈ ${R(l.esp)})`);
      if (p && p.bd && l.bd && ORD_B.indexOf(l.bd) < ORD_B.indexOf(p.bd) && l.rk > p.rk * 1.01) msgs.push(`a bandeira ficou mais barata (${p.bd} → ${l.bd}), mas o kWh pago subiu ${fPct(l.rk / p.rk - 1)}; pela tabela deveria ter caído ${fPct(l.base / p.base - 1)}`);
      if (p && p.bd && l.bd && ORD_B.indexOf(l.bd) > ORD_B.indexOf(p.bd) && l.rk < p.rk * 0.99) msgs.push(`a bandeira ficou mais cara (${p.bd} → ${l.bd}), mas o kWh pago caiu: confira se a bandeira do mês está certa`);
      if (l.fator && (l.fator < 1.15 || l.fator > 1.5)) msgs.push(`impostos e encargos equivalem a ${fPct(l.fator - 1)} sobre a tarifa (o normal fica perto de 25% a 35%)`);
      if (msgs.length) { l.alerta = msgs; al.push({ nv: "bad", m: l.m, t: `Conta de energia de ${lab(l.m)}: ${msgs.join("; ")}. Confira na fatura ICMS, PIS/COFINS, iluminação pública, multa/juros ou outros itens.` }); }
      else if (l.st === "abaixo") al.push({ nv: "info", m: l.m, t: `Conta de energia de ${lab(l.m)} veio ${R(-l.dif)} abaixo do esperado pela tarifa.` });
    });
    return { tc, L, al };
  }
  function htmlCemig(sel) {
    const c = checaCemig(); if (!c) return `<p class="muted small">Cadastre a aba Tarifas Cemig na planilha para conferir as contas com a tarifa.</p>`;
    const dt = c.tc.data.split("-").reverse().join("/"), cl = (l) => (l.alerta ? "neg" : l.st === "abaixo" ? "pos" : "");
    const tag = (l) => l.alerta ? `<span class="tag bad">Conferir</span>` : l.st === "semband" ? `<span class="tag">Sem bandeira</span>` : l.st === "abaixo" ? `<span class="tag good">Abaixo</span>` : `<span class="tag good">Dentro</span>`;
    return `<h3 class="h3">⚡ Conferência com a tarifa da Cemig</h3>
      <div class="tarifas">${ORD_B.filter((b) => c.tc.t[b]).map((b) => `<span class="tf tf-${b.replace(" ", "")}"><i></i>${b[0].toUpperCase() + b.slice(1)} <b>${f5(c.tc.t[b])}</b></span>`).join("")}<span class="muted small">por kWh, sem impostos · tabela de ${dt}</span></div>
      ${c.al.length ? `<div class="alertas">${c.al.map((x) => `<div class="al ${x.nv}">${x.nv === "bad" ? "⚠️ " : x.nv === "warn" ? "❕ " : "ℹ️ "}${x.t}</div>`).join("")}</div>` : `<p class="icon-ok">Todas as contas batem com a tarifa da Cemig.</p>`}
      <div class="tblwrap"><table class="tbl"><tr><th>Conta</th><th>Consumo de</th><th>Bandeira</th><th>Tarifa (sem impostos)</th><th>R$/kWh pago</th><th>Impostos e encargos</th><th>Esperado</th><th>Pago</th><th>Diferença</th><th>Situação</th></tr>` +
      c.L.map((l) => `<tr class="${l.m === sel ? "sel" : ""}"><td>${lab(l.m)}</td><td>${lab(l.ref)}</td><td>${l.bd ? `<span class="tf tf-${l.bd.replace(" ", "")}"><i></i>${l.bd}</span>` : "—"}</td><td>${f5(l.base)}</td><td>${f3(l.rk)}</td><td>${l.fator ? fPct(l.fator - 1) : "—"}</td><td>${l.esp ? R(l.esp) : "—"}</td><td>${R(l.v)}</td><td class="${cl(l)}">${l.dif != null ? (l.dif > 0 ? "+" : "") + R(l.dif) : "—"}</td><td>${tag(l)}</td></tr>`).join("") + `</table></div>
      <p class="muted small">Esperado = kWh × tarifa da bandeira do mês do consumo × impostos e encargos típicos (mediana das outras contas). Contas de consumo antes de jun/26 podem ter outra tarifa (a Cemig reajusta todo ano no fim de maio). Quando a Cemig mudar a tarifa, mande o PDF que eu atualizo a aba Tarifas Cemig.</p>`;
  }

  // ================= SIMULAÇÃO EM QUALQUER QUADRO =================
  function simDelta(row) { // diferença no dinheiro livre da linha do plano com a simulação ativa
    if (!SIM || !SIM.itens.length || !DATA.plano[row]) return null;
    const ln = simCalc().linhas, l = ln.find((x) => x.k === row), u = ln[ln.length - 1];
    return l ? { d: l.tetoD - l.tetoA, accA: u.accA, accD: u.accD, u } : null;
  }
  function renderSimBanner() {
    const el = $("simBanner"); if (!el) return; const n = SIM && SIM.itens.length;
    if (!n || TAB === "sim") { el.hidden = true; return; }
    const tot = SIM.itens.reduce((s, it) => s + (it.t === "div" ? (+it.valor || 0) * (+it.n || 1) : +it.valor || 0), 0), ln = simCalc().linhas, u = ln[ln.length - 1];
    el.hidden = false;
    el.innerHTML = `<span>🧪 <b>Prévia de simulação ativa</b>: ${n} item(ns), ${R(tot)} no total · reserva em ${lab(u.k)}: ${R0(u.accA)} → <b>${R0(u.accD)}</b>. Nada mudou na planilha.</span><span class="sb-a"><button type="button" class="btn sm" id="sbVer">Ver detalhes</button><button type="button" class="btn ghost sm" id="sbLimpar">Limpar</button></span>`;
    $("sbVer").onclick = () => vaiPara("sim", "sRes"); $("sbLimpar").onclick = () => { SIM.itens = []; simSave(); renderAll(); };
  }
  function abrirSimRapida(alvo) {
    fecharSimRapida(); const h = alvo.querySelector("h2, h3"), tit = h ? h.textContent.trim() : "este quadro";
    const ov = document.createElement("div"); ov.className = "qs-ov"; ov.innerHTML = `<form class="qs" id="qsF"><div class="row-between"><h3>🧪 Simular a partir de “${esc(tit.slice(0, 40))}”</h3><button type="button" class="btn ghost sm" id="qsX">✕</button></div>
      <p class="muted small">Teste antes de fazer. É uma prévia: a planilha não muda.</p>
      <div class="qs-g"><div class="f"><label>O que</label><select id="qsT"><option value="pix">Compra no débito/Pix</option><option value="cartao">Compra no cartão</option><option value="div">Nova dívida (parcela mensal)</option></select></div>
      <div class="f"><label id="qsVl">Valor total (R$)</label><input id="qsV" type="number" inputmode="decimal" step="0.01" min="0" required placeholder="ex.: 600"></div>
      <div class="f"><label>Nº de vezes</label><input id="qsN" type="number" inputmode="numeric" min="1" max="60" value="1"></div>
      <div class="f"><label>Mês</label><select id="qsM">${DATA.meses.filter((k) => k >= DATA.planIni && DATA.plano[k]).map((k) => `<option value="${k}" ${k === SIM_DEF ? "selected" : ""}>${lab(k)}</option>`).join("")}</select></div>
      <div class="f wide"><label>Descrição (opcional)</label><input id="qsD" type="text" placeholder="ex.: tênis"></div></div>
      <div id="qsOut" class="qs-out"></div>
      <div class="qs-a"><button class="btn" type="submit">Ver prévia</button><button class="btn ghost" type="button" id="qsDesf" hidden>Desfazer</button><button class="btn ghost" type="button" id="qsOk" hidden>Manter na simulação</button></div></form>`;
    document.body.appendChild(ov); setTimeout(() => $("qsV").focus(), 50);
    let ult = null;
    $("qsT").onchange = () => { $("qsVl").textContent = $("qsT").value === "div" ? "Valor da parcela (R$)" : "Valor total (R$)"; if ($("qsT").value === "div" && +$("qsN").value < 2) $("qsN").value = 12; };
    $("qsX").onclick = fecharSimRapida; ov.addEventListener("click", (e) => { if (e.target === ov) fecharSimRapida(); });
    $("qsDesf").onclick = () => { if (ult) { SIM.itens = SIM.itens.filter((x) => x.id !== ult); simSave(); ult = null; renderAll(); } $("qsOut").innerHTML = ""; $("qsDesf").hidden = $("qsOk").hidden = true; };
    $("qsOk").onclick = fecharSimRapida;
    $("qsF").addEventListener("submit", (e) => { e.preventDefault(); const t = $("qsT").value, v = +$("qsV").value || 0; if (!v) return;
      const antes = simCalc().linhas;
      if (ult) SIM.itens = SIM.itens.filter((x) => x.id !== ult);
      const it = novoItem(t === "div" ? "div" : "compra"); it.valor = v; it.n = Math.max(1, +$("qsN").value || 1); it.mes = $("qsM").value; it.desc = $("qsD").value || "Simulação rápida";
      if (t === "pix") it.cartao = PIX; SIM.itens.push(it); ult = it.id; simSave();
      const depois = simCalc().linhas, cb = cobrancas(it).lista.map((c) => c.row), ms = [...new Set(cb)].filter((m) => depois.some((x) => x.k === m));
      const u0 = antes[antes.length - 1], u1 = depois[depois.length - 1];
      const piores = ms.map((m) => { const a0 = antes.find((x) => x.k === m) || {}, a1 = depois.find((x) => x.k === m) || {}; return { m, a: a0.tetoD ?? a0.tetoA, d: a1.tetoD }; });
      const estoura = piores.some((x) => x.d < -0.005);
      $("qsOut").innerHTML = `<div class="qs-res ${estoura ? "no" : "ok"}"><b>${estoura ? "⚠️ Não cabe: algum mês fica no vermelho" : "✅ Cabe no planejamento"}</b>
        <table class="tbl"><tr><th>Dinheiro de</th><th>Livre antes</th><th>Livre depois</th></tr>${piores.slice(0, 6).map((x) => `<tr><td>${lab(addM(x.m, 1))}</td><td>${R(x.a)}</td><td class="${x.d < 0 ? "neg" : "pos"}">${R(x.d)}</td></tr>`).join("")}</table>
        <p class="small">Reserva em ${lab(u1.k)}: ${R0(u0.accD)} → <b>${R0(u1.accD)}</b></p></div>`;
      $("qsDesf").hidden = $("qsOk").hidden = false; renderAll(); });
  }
  function fecharSimRapida() { const o = document.querySelector(".qs-ov"); if (o) o.remove(); }

  // ================= ASSINATURAS: prévia de cancelamento =================
  let ASS_OFF = new Set(); try { ASS_OFF = new Set(JSON.parse(localStorage.getItem("ass-off") || "[]")); } catch (_) {}
  const assOff = (n) => ASS_OFF.has(n);
  const assSave = () => { try { localStorage.setItem("ass-off", JSON.stringify([...ASS_OFF])); } catch (_) {} };
  function assToggle(n) { ASS_OFF.has(n) ? ASS_OFF.delete(n) : ASS_OFF.add(n); assSave(); }

  // ================= TABELAS SEM ROLAGEM LATERAL =================
  function rotulaTabelas() {
    document.querySelectorAll("table.tbl").forEach((t) => {
      const rows = [...t.rows]; const hr = rows.find((r) => r.querySelector("th")); if (!hr) return;
      const heads = []; [...hr.cells].forEach((c) => { for (let i = 0; i < (c.colSpan || 1); i++) heads.push(c.textContent.trim()); });
      if (t.id === "tEmerg" || t.id === "tHolerite" || t.id === "tCai" || t.classList.contains("tDocs")) { t.classList.remove("tstack", "wide", "xwide"); return; } t.classList.toggle("tstack", heads.length >= 4); t.classList.toggle("wide", heads.length >= 8); t.classList.toggle("xwide", heads.length >= 11); hr.classList.add("hrow");
      rows.forEach((r) => { if (r === hr || r.querySelector("th")) return; let i = 0; [...r.cells].forEach((c) => { if (!c.dataset.label) c.dataset.label = heads[i] || ""; if ((c.colSpan || 1) > 1) c.classList.add("span"); i += c.colSpan || 1; }); });
    });
  }

  // ---------- VR (Flash) ----------
  const isVR = (l) => l.paga === "VR";
  function ultimoDiaUtil(y, m0) { const fer = new Set(DATA.ferNac || DATA.feriados || []); const d = new Date(y, m0 + 1, 0, 12);
    while (d.getDay() === 0 || d.getDay() === 6 || fer.has(ymd(d))) d.setDate(d.getDate() - 1); return d; }
  function proxRecargaVR() { const h = new Date(); h.setHours(12, 0, 0, 0); let d = ultimoDiaUtil(h.getFullYear(), h.getMonth());
    if (d < h) d = ultimoDiaUtil(h.getFullYear(), h.getMonth() + 1);
    const uso = addM(d.getFullYear() + "-" + pad(d.getMonth() + 1), 1), dias = Math.round((d - h) / 864e5);
    return { data: d, uso, valor: vrMes(uso), dias }; }
  const CAT_REND = [["sal", "Salário líquido"], ["d13", "13º salário"], ["fer", "Férias"], ["abono", "Abono"], ["retro", "Retroativos"], ["outras", "Outras rendas"], ["vr", "VR / Flash"]];
  function rendimentos(m) {
    const j = idx(m), pr = DATA.proj, o = { sal: 0, d13: 0, fer: 0, abono: 0, retro: 0, outras: 0, vr: 0, itens: [] };
    if (j < 0) return o;
    const ex = (DATA.extras || []).filter((e) => e.ini <= m && e.fim >= m);
    let exConta = 0;
    ex.forEach((e) => { if (e.vr) return; exConta += e.valor; const c = /abono/i.test(e.desc) ? "abono" : /retroativ/i.test(e.desc) ? "retro" : "outras"; o[c] += e.valor; o.itens.push({ c, desc: e.desc, valor: e.valor, data: e.data }); });
    o.sal = (pr.renda[j] || 0) - exConta + (pr.ajuste[j] || 0); o.d13 = pr.d13[j] || 0; o.fer = pr.ferias[j] || 0; o.vr = pr.vr[j] || 0;
    o.dinheiro = o.sal + o.d13 + o.fer + o.abono + o.retro + o.outras; o.total = o.dinheiro + o.vr;
    ex.filter((e) => e.vr).forEach((e) => o.itens.push({ c: "vr", desc: e.desc, valor: e.valor }));
    return o;
  }
  function renderRend(k) {
    const r = rendimentos(k), cor = pal(), cores = [cor[0], cor[3], cor[5], cor[1], cor[4], css("--muted"), cor[2]];
    $("rendTit").textContent = lab(k) + (DATA.tipo[idx(k)] === "Realizado" ? " (realizado)" : " (previsto)");
    $("rendKpis").innerHTML = `<div class="kpi"><div class="l">Total em dinheiro</div><div class="v">${R(r.dinheiro)}</div><div class="s">tudo o que cai na conta no mês (líquido)</div></div>` +
      `<div class="kpi"><div class="l">+ VR / Flash</div><div class="v">${R(r.vr)}</div><div class="s">só para alimentação · total ${R(r.total)}</div></div>` +
      CAT_REND.filter(([c]) => c !== "vr" && r[c]).map(([c, n]) => `<div class="kpi"><div class="l">${n}</div><div class="v">${R(r[c])}</div><div class="s">${c === "sal" ? "salário fixo do mês" : (r.itens.filter((i) => i.c === c).map((i) => esc(i.desc)).join(" · ") || "")}</div></div>`).join("");
    const rg = range(), L = rg.map(lab), rs = rg.map(rendimentos);
    draw("cRend", "bar", L, CAT_REND.filter(([c]) => rs.some((x) => x[c])).map(([c, n]) => ds(n, rs.map((x) => Math.round(x[c] * 100) / 100), cores[CAT_REND.findIndex((z) => z[0] === c)])), baseOpts(true, (v) => R0(v)));
    $("tRend").innerHTML = `<tr><th>Mês</th>${CAT_REND.map(([, n]) => `<th>${n}</th>`).join("")}<th>Total em dinheiro</th></tr>` +
      rg.map((m, n) => `<tr class="${m === k ? "sel" : ""}"><td>${lab(m)}</td>${CAT_REND.map(([c]) => `<td>${rs[n][c] ? R(rs[n][c]) : "—"}</td>`).join("")}<td><b>${R(rs[n].dinheiro)}</b></td></tr>`).join("");
  }
  function vrMes(m) { const j = idx(m); return j >= 0 ? DATA.proj.vr[j] || 0 : 0; }
  const vrGasto = (m) => DATA.lanc.filter((l) => isVR(l) && l.ini === m).reduce((s, l) => s + l.total, 0);
  function vrSaldoIni(m) { let s = DATA.vrIni || 0; for (const k of DATA.meses) { if (k < DATA.planIni) continue; if (k >= m) break; s += vrMes(k) - vrGasto(k); } return s; }
  function diasRestantes(m) { const [y, mo] = m.split("-").map(Number), fim = new Date(y, mo, 0, 12), hoje = new Date(); hoje.setHours(12, 0, 0, 0);
    const ini = hoje.getFullYear() === y && hoje.getMonth() + 1 === mo ? hoje : new Date(y, mo - 1, 1, 12); const fer = new Set(DATA.ferNac || DATA.feriados);
    let cor = 0, ut = 0; for (let d = new Date(ini); d <= fim; d.setDate(d.getDate() + 1)) { cor++; const w = d.getDay(); if (w > 0 && w < 6 && !fer.has(ymd(d))) ut++; } return { cor, ut, total: fim.getDate() }; }
  function renderVR() {
    const hoje = new Date(), cal = hoje.getFullYear() + "-" + pad(hoje.getMonth() + 1);
    let m = F.mes > cal ? F.mes : cal; if (m < DATA.planIni) m = DATA.planIni; if (!DATA.meses.includes(m)) { $("vrCard").hidden = true; return; } $("vrCard").hidden = false;
    const futuro = m > cal, ini = futuro ? 0 : vrSaldoIni(m), rec = vrMes(m), g = vrGasto(m), saldo = futuro ? rec : DATA.hoje.flash, dr = diasRestantes(m);
    const usado = ini + rec ? g / (ini + rec) : 0;
    $("vrTit").textContent = lab(m) + (futuro ? " (previsto)" : "");
    const pv = proxRecargaVR();
    $("vrBody").innerHTML = `<div class="vr-prox">📅 <b>Próxima recarga: ${fmtD(pv.data)}</b> (${["dom", "seg", "ter", "qua", "qui", "sex", "sáb"][pv.data.getDay()]}, ${pv.dias === 0 ? "hoje" : "em " + pv.dias + " dia" + (pv.dias > 1 ? "s" : "")}) · <b>${R(pv.valor)}</b> para usar em ${lab(pv.uso)} <span class="muted small">(último dia útil do mês)</span></div><div class="kpis">
        <div class="kpi"><div class="l">${futuro ? "VR previsto do mês" : "Saldo no Flash agora"}</div><div class="v ${saldo < 0 ? "neg" : ""}">${R(saldo)}</div><div class="s">${futuro ? "mais o que sobrar dos meses anteriores" : "saldo do app em " + (DATA.hoje.data ? fmtD(DATA.hoje.data) : "—")}</div></div>
        <div class="kpi"><div class="l">Por semana</div><div class="v">${R(saldo / Math.max(1, dr.cor / 7))}</div><div class="s">${(dr.cor / 7).toFixed(1).replace(".", ",")} semanas ${futuro ? "no mês" : "até o fim do mês"}</div></div>
        <div class="kpi"><div class="l">Por dia útil</div><div class="v">${R(dr.ut ? saldo / dr.ut : 0)}</div><div class="s">${dr.ut} dias úteis (seg a sex, sem feriados nacionais) ${futuro ? "no mês" : "restantes, com hoje"}</div></div>
        <div class="kpi"><div class="l">Por dia corrido</div><div class="v">${R(saldo / Math.max(1, dr.cor))}</div><div class="s">${dr.cor} dias ${futuro ? "no mês" : "restantes (com hoje)"}</div></div></div>
      <div class="meter"><div class="t"><span>Usado em ${lab(m)}: ${R(g)}</span><span>${P(usado)} do disponível</span></div><div class="bar"><span style="width:${Math.min(100, usado * 100)}%;background:${usado > 1 ? css("--bad") : css("--s3")}"></span></div></div>
      <p class="muted small">Só o VR do mês daria ${R(rec / (dr.total / 7))}/semana. O que sobra no Flash passa para o mês seguinte (não vira reserva em dinheiro).${DATA.vrIni ? "" : " Saldo que sobrou antes do plano: R$ 0 (ajuste em Metas e Cortes se tinha algo)."}</p>` +
      (DATA.lanc.some((l) => isVR(l) && l.ini === m) ? `<div class="tblwrap"><table class="tbl"><tr><th>Compra no Flash</th><th>Data</th><th>Valor</th></tr>` + DATA.lanc.filter((l) => isVR(l) && l.ini === m).map((l) => `<tr><td>${esc(l.desc)}</td><td>${l.data.split("-").reverse().join("/")}</td><td>${R(l.total)}</td></tr>`).join("") + `</table></div>` : "");
  }

  // ---------- saúde financeira, ritmo, limites ----------
  const semVR = (l) => l.paga !== "VR";
  const lancMes = (k) => DATA.lanc.filter((l) => l.data.slice(0, 7) === k && semVR(l));
  const custoEss = () => DATA.mc.custo || (DATA.fixos.filter((f) => ativo(f, F.mes)).reduce((s, f) => s + f.custo, 0) + (DATA.minMes || 0));
  function parcelasMeu(m) { return DATA.dividas.filter((d) => ativo(d, m)).reduce((s, d) => s + d.custo, 0) + DATA.lanc.filter((l) => l.parcelado && l.ini && l.ini <= m && l.fim >= m).reduce((s, l) => s + l.custo, 0); }
  function semaforo(v, bom, medio, maior) { const ok = maior ? v >= bom : v <= bom, mid = maior ? v >= medio : v <= medio; return ok ? "ok" : mid ? "mid" : "bad"; }
  function renderSaude(k) {
    const Fm = k, sal = (mesRes(k) || {}).renda || 0, p = DATA.plano[k] || {};
    const parc = parcelasMeu(Fm), pp = sal ? parc / sal : 0, meses = (k === REF.mes ? DATA.reservaInformada : p.reservaAc || 0) / (custoEss() || 1), poup = sal ? (p.reserva || 0) / sal : 0;
    const it = [
      ["Parcelas ÷ renda do mês", P(pp), "minha parte " + R0(parc) + " de " + R0(sal) + " · ideal até 30%", semaforo(pp, 0.3, 0.45, false)],
      ["Meses cobertos pela reserva", meses.toFixed(1).replace(".", ","), "reserva " + R0(k === REF.mes ? DATA.reservaInformada : p.reservaAc) + " ÷ custo essencial " + R0(custoEss()) + " · ideal 6", semaforo(meses, 6, 3, true)],
      ["Renda que vai para a reserva", P(poup), R0(p.reserva) + " no mês · meta " + P(DATA.pct), semaforo(poup, DATA.pct - 0.001, 0.05, true)]];
    $("saude").innerHTML = `<div class="row-between"><h2>Saúde financeira</h2><p class="muted small">${lab(k)}</p></div><div class="kpis">` +
      it.map(([l, v, s, c]) => `<div class="kpi sem ${c}"><div class="l"><i></i>${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`).join("") + "</div>";
  }
  function renderRitmo(k) {
    const [y, m] = k.split("-").map(Number), dias = new Date(y, m, 0).getDate(), hoje = new Date();
    const atual = hoje.getFullYear() === y && hoje.getMonth() + 1 === m, passado = new Date(y, m, 0, 23) < hoje;
    const ate = atual ? hoje.getDate() : passado ? dias : 0;
    const p = DATA.plano[k] || {}, ref = (p.teto != null ? p.teto : DATA.minMes || 0), refNome = "limite";
    const ls = lancMes(k), porDia = Array(dias).fill(0); ls.forEach((l) => (porDia[+l.data.slice(8, 10) - 1] += l.meuTotal));
    let acc = 0; const cum = porDia.map((v, n) => (acc += v, n < ate ? Math.round(acc * 100) / 100 : null));
    const gasto = ate ? cum[ate - 1] : 0, ideal = porDia.map((_, n) => Math.round((ref * (n + 1)) / dias * 100) / 100);
    const cor = pal(), labs = porDia.map((_, n) => String(n + 1));
    draw("cRitmo", "line", labs, [
      ds("Gasto acumulado", cum, cor[0], { fill: false, borderWidth: 2.5, pointRadius: 0, tension: 0.15, datalabels: { display: (c) => c.dataIndex === ate - 1, align: "top" } }),
      ds("Ritmo ideal (" + refNome + " " + R0(ref) + ")", ideal, css("--muted"), { fill: false, borderWidth: 2, borderDash: [6, 4], pointRadius: 0, datalabels: { display: false } })],
      baseOpts(false, (v) => R0(v)));
    let t;
    if (!ate) t = `Mês ainda não começou. O ritmo ideal é ${R0(ref / (dias / 7))} por semana.`;
    else { const proj = atual ? (gasto / ate) * dias : gasto, idealHoje = ideal[ate - 1];
      t = `Até ${atual ? "hoje (dia " + ate + ")" : "o fim do mês"}: ${R(gasto)} gastos (sem VR), contra ${R(idealHoje)} do ritmo ideal. ` +
        (atual ? `Nesse ritmo você fecha ${lab(k)} em <b>${R(proj)}</b> (${refNome} ${R0(ref)}). ` : "") +
        (proj > ref + 0.5 ? `<span class="icon-bad">${atual ? "Vai passar" : "Passou"} ${R(proj - ref)} do ${refNome}.</span>` : `<span class="icon-ok">Dentro do ${refNome}.</span>`); }
    $("ritmoTxt").innerHTML = t + (ls.length ? "" : ` <span class="muted">Sem lançamentos neste mês na aba Lançamentos.</span>`);
  }
  function renderLimites(k) {
    const ls = lancMes(k), g = {}; ls.forEach((l) => (g[l.cat || "Outros"] = (g[l.cat || "Outros"] || 0) + l.meuTotal));
    const lims = DATA.mc.limites.slice(); Object.keys(g).forEach((c) => { if (!lims.some((x) => x.cat === c)) lims.push({ cat: c, lim: 0, extra: 1 }); });
    // o limite do mês dividido entre as categorias, na proporção da aba Metas e Cortes
    { const som = lims.reduce((s, x) => s + x.lim, 0), alvo = Math.max(DATA.lim[k] || 0, (DATA.min[k] || {}).liv || 0); if (som > 0 && alvo > 0) lims.forEach((x, i) => (lims[i] = Object.assign({}, x, { lim: x.lim * alvo / som }))); }
    const totL = lims.reduce((s, x) => s + x.lim, 0), totG = Object.values(g).reduce((s, v) => s + v, 0);
    $("limResumo").textContent = `${lab(k)} · ${R0(totG)} de ${R0(totL)} (${P(totL ? totG / totL : 0)})`;
    $("limites").innerHTML = lims.filter((x) => x.lim > 0 || g[x.cat]).map((x) => { const v = g[x.cat] || 0, u = x.lim ? v / x.lim : v > 0 ? 2 : 0;
      const c = u > 1 ? css("--bad") : u >= 0.8 ? css("--s4") : css("--good");
      return `<div class="meter"><div class="t"><span>${esc(x.cat)}${x.extra ? ' <span class="muted small">(sem limite)</span>' : ""}</span><span>${R0(v)} / ${x.lim ? R0(x.lim) : "—"}${u > 1 && x.lim ? ' <b style="color:' + css("--bad") + '">+' + R0(v - x.lim) + "</b>" : ""}</span></div>
        <div class="bar"><span style="width:${Math.min(100, u * 100)}%;background:${c}"></span></div></div>`; }).join("") ||
      `<p class="muted">Defina os limites na aba Metas e Cortes da planilha.</p>`;
  }
  // ---------- reembolsos recebidos, parcelas que acabam, previsto x real ----------
  function devidoPessoa(m) { const o = {}; receber(m).filter((r) => !r.semCaixa).forEach((r) => (o[r.pessoa] = (o[r.pessoa] || 0) + r.valor)); return o; }
  function pendencias(k) {
    const pessoas = new Set(Object.keys(DATA.recebido)); DATA.meses.forEach((m) => Object.keys(devidoPessoa(m)).forEach((p) => pessoas.add(p)));
    const mes = {}, atras = {};
    pessoas.forEach((p) => { const d = devidoPessoa(k)[p] || 0, r = (DATA.recebido[p] || {})[k] || 0; mes[p] = { d, r, pend: Math.max(0, d - r) };
      atras[p] = DATA.meses.filter((m) => m < REF.mes).reduce((s, m) => s + Math.max(0, (devidoPessoa(m)[p] || 0) - ((DATA.recebido[p] || {})[m] || 0)), 0); });
    return { mes, atras };
  }
  let RECP = ""; try { RECP = localStorage.getItem("rec-pessoa") || ""; } catch (_) {}
  const passaPessoa = (p) => !RECP || p === RECP;
  function pessoasTodas() {
    const s = new Set(); const add = (p) => { if (p && p !== "-") s.add(p); };
    DATA.fixos.forEach((f) => { add(f.q1); add(f.q2); }); DATA.dividas.forEach((d) => { add(d.q1); add(d.q2); }); DATA.lanc.forEach((l) => { add(l.q1); add(l.q2); }); DATA.recItens.forEach((r) => add(r.pessoa));
    return [...s].sort();
  }
  function renderRecPessoaSel() {
    const el = $("recPessoa"), ps = pessoasTodas(); if (RECP && !ps.includes(RECP)) RECP = "";
    el.innerHTML = `<option value="">Todas as pessoas</option>` + ps.map((p) => `<option ${p === RECP ? "selected" : ""}>${esc(p)}</option>`).join("");
  }
  // dívidas das pessoas comigo (itens com fim): parcelas pagas x pendentes
  function renderDevPessoa(k) {
    const n = (t) => txt(t).toLowerCase().replace(/\s+/g, " "), itens = [];
    const ppAte = DATA.recItens.filter((r) => n(r.item) === "fatura picpay").map((r) => r.mes).filter(Boolean).sort().pop() || "";
    const add = (p, v, desc, ini, fim, tot, paga) => { if (!p || p === "-" || !(v > 0.004) || !fim) return; if (!passaPessoa(p)) return;
      const N = tot || diffM(ini, fim) + 1, i0 = tot ? addM(fim, -(N - 1)) : ini || addM(fim, -(N - 1));
      itens.push({ p, v, desc, ini: i0, fim, N, paga }); };
    DATA.dividas.forEach((d) => { add(d.q1, d.r1, d.desc, d.ini, d.fim, d.totalParc, d.paga); add(d.q2, d.r2, d.desc, d.ini, d.fim, d.totalParc, d.paga); });
    DATA.lanc.filter((l) => l.parcelado).forEach((l) => { add(l.q1, l.r1, l.desc, l.ini, l.fim, l.n); add(l.q2, l.r2, l.desc, l.ini, l.fim, l.n); });
    const rows = itens.map((it) => {
      let antes = 0; for (let m = it.ini; m <= it.fim; m = addM(m, 1)) if (m < DATA.planIni) antes++;
      let rec = DATA.recItens.filter((r) => n(r.pessoa) === n(it.p) && n(r.item) === n(it.desc)).reduce((s, r) => s + r.valor, 0);
      if (it.paga === "PicPay") { let q = 0; for (let m = it.ini; m <= it.fim && m <= ppAte; m = addM(m, 1)) if (m >= DATA.planIni) q++; rec = q * it.v; } // a fatura do PicPay é paga inteira
      const pagas = Math.min(it.N, antes + Math.floor((rec + 0.05) / it.v)), pend = it.N - pagas;
      let devidas = 0; for (let m = it.ini; m <= it.fim && m <= k; m = addM(m, 1)) devidas++;
      const st = pend === 0 ? `<span class="tag good">Quitado</span>` : pagas > devidas ? `<span class="tag good">Adiantado ${pagas - devidas}</span>` : pagas < devidas ? `<span class="tag bad">Atrasado ${devidas - pagas}</span>` : `<span class="tag">Em dia</span>`;
      const falta = pend ? (diffM(k, it.fim) >= 0 ? `${lab(it.fim)} (${diffM(k, it.fim) ? "faltam " + (diffM(k, it.fim) + 1) + " meses" : "último mês"})` : lab(it.fim)) : "—";
      return { it, pagas, pend, pago: antes * it.v + rec, pendV: Math.max(0, it.N * it.v - antes * it.v - rec), st, falta };
    }).sort((a, b) => a.it.p.localeCompare(b.it.p) || (a.pend === 0) - (b.pend === 0) || a.it.fim.localeCompare(b.it.fim));
    $("tDevPessoa").innerHTML = `<tr><th>Pessoa</th><th>Dívida</th><th>Parcela</th><th>Pagas</th><th>Pendentes</th><th>Total pago</th><th>Total pendente</th><th>Última parcela</th><th>Situação</th></tr>` +
      (rows.map((r) => `<tr class="${r.pend === 0 ? "fora" : ""}"><td>${esc(r.it.p)}</td><td style="text-align:left">${esc(r.it.desc)}</td><td>${R(r.it.v)}</td><td>${r.pagas} de ${r.it.N}</td><td>${r.pend}</td><td class="pos">${R(r.pago)}</td><td class="${r.pendV > 0.005 ? "neg" : ""}">${R(r.pendV)}</td><td>${r.falta}</td><td>${r.st}</td></tr>`).join("") || `<tr><td colspan="9" class="muted">Nenhuma dívida parcelada${RECP ? " de " + esc(RECP) : ""}.</td></tr>`) +
      (rows.length > 1 ? `<tr class="total"><td>Total</td><td></td><td></td><td></td><td></td><td>${R(rows.reduce((s, r) => s + r.pago, 0))}</td><td>${R(rows.reduce((s, r) => s + r.pendV, 0))}</td><td></td><td></td></tr>` : "");
  }
  // extrato para enviar à pessoa (mês a mês)
  let EXT_OPEN = false;
  function carregaLib(nome) { return new Promise((ok, err) => { if (window.html2canvas) return ok();
    const tries = ["vendor/" + nome, nome]; (function t(i) { if (i >= tries.length) return err(new Error("lib")); const s = document.createElement("script"); s.src = tries[i]; s.onload = () => ok(); s.onerror = () => t(i + 1); document.head.appendChild(s); })(0); }); }
  // exportar qualquer quadro: copiar imagem / baixar imagem / PDF
  async function capturaImagem(alvo, modo, nome, st) {
    const msg = (t) => { if (st) st.textContent = t; else toast(t); };
    try { msg("Gerando imagem…"); await carregaLib("html2canvas.min.js");
      document.body.classList.add("capturando"); const mk = marcaRelatorio(alvo);
      const cv = await window.html2canvas(alvo, { backgroundColor: getComputedStyle(document.body).backgroundColor, scale: 2, width: alvo.scrollWidth, windowWidth: Math.max(alvo.scrollWidth + 40, window.innerWidth) });
      document.body.classList.remove("capturando"); mk.remove();
      const blob = await new Promise((r) => cv.toBlob(r, "image/png"));
      if (modo === "copiar" && navigator.clipboard && window.ClipboardItem) { await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]); msg("Imagem copiada! É só colar."); }
      else { const u = URL.createObjectURL(blob), l = document.createElement("a"); l.href = u; l.download = (nome || "dashboard") + ".png"; l.click(); setTimeout(() => URL.revokeObjectURL(u), 2000); msg(modo === "copiar" ? "Este navegador não deixa copiar: baixei a imagem." : "Imagem baixada."); }
    } catch (e) { document.body.classList.remove("capturando"); document.querySelectorAll(".cap-brand").forEach((x) => x.remove()); msg("Não consegui gerar a imagem. Use o print ou o PDF."); }
  }
  function marcaRelatorio(alvo) { const d = document.createElement("div"); d.className = "cap-brand";
    d.innerHTML = `<img src="img/marca.png" alt=""><div><b>Controle Financeiro</b><span>Nathan · ${fmtD(new Date())}</span></div>`; alvo.insertBefore(d, alvo.firstChild); return d; }
  function imprimeAlvo(alvo) { const mk = marcaRelatorio(alvo); setTimeout(() => mk.remove(), 900); alvo.classList.add("print-alvo"); document.body.classList.add("print-one"); window.print(); setTimeout(() => { document.body.classList.remove("print-one"); alvo.classList.remove("print-alvo"); }, 600); }
  function toast(t) { let el = document.querySelector(".toast"); if (!el) { el = document.createElement("div"); el.className = "toast"; document.body.appendChild(el); } el.textContent = t; el.classList.add("on"); clearTimeout(el._t); el._t = setTimeout(() => el.classList.remove("on"), 2500); }
  const slug = (t) => txt(t).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 40);
  function poeExport(alvo) {
    if (!alvo || alvo.hidden || alvo.querySelector(":scope > .exp-bar")) return;
    const bar = document.createElement("div"); bar.className = "exp-bar";
    const podeSim = false;
    bar.innerHTML = (podeSim ? `<button type="button" title="Simular uma compra ou dívida a partir daqui" data-x="sim">🧪</button>` : "") + `<button type="button" title="Copiar como imagem" data-x="copiar">📋</button><button type="button" title="Baixar imagem (PNG)" data-x="baixar">🖼️</button><button type="button" title="Imprimir / salvar PDF" data-x="pdf">PDF</button>`;
    bar.addEventListener("click", (e) => { const b = e.target.closest("button"); if (!b) return; e.stopPropagation();
      const h = alvo.querySelector("h2, h3"), nome = slug((h ? h.textContent : "quadro") + " " + lab(F.mes));
      if (b.dataset.x === "sim") abrirSimRapida(alvo); else if (b.dataset.x === "pdf") imprimeAlvo(alvo); else capturaImagem(alvo, b.dataset.x, nome); });
    alvo.appendChild(bar);
  }
  function exportaTudo() { document.querySelectorAll("section.card, .grid2 > .card, .ov-grid > .card").forEach(poeExport); }
  async function extratoImagem(modo) {
    const el = $("extrato"), st = $("extStatus");
    try { st.textContent = "Gerando imagem…"; await carregaLib("html2canvas.min.js");
      el.classList.add("ext-cap");
      const alvo = el.querySelector(".ext-docs"); const cv = await window.html2canvas(alvo, { width: alvo.scrollWidth, windowWidth: alvo.scrollWidth + 40, backgroundColor: getComputedStyle(document.body).backgroundColor, scale: 2 });
      el.classList.remove("ext-cap");
      const blob = await new Promise((r) => cv.toBlob(r, "image/png"));
      if (modo === "copiar" && navigator.clipboard && window.ClipboardItem) { await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]); st.textContent = "Imagem copiada! É só colar no WhatsApp."; }
      else { const u = URL.createObjectURL(blob), l = document.createElement("a"); l.href = u; l.download = "extrato-" + (RECP || "todos").toLowerCase() + ".png"; l.click(); setTimeout(() => URL.revokeObjectURL(u), 2000); st.textContent = modo === "copiar" ? "Este navegador não deixa copiar: baixei a imagem." : "Imagem baixada."; }
    } catch (e) { el.classList.remove("ext-cap"); st.textContent = "Não consegui gerar a imagem (" + e.message + "). Use o print ou o PDF."; }
  }
  function renderExtrato(k) {
    const box = $("extrato"); $("extBtn").textContent = EXT_OPEN ? "Fechar extrato" : "📄 Extrato para enviar";
    if (!EXT_OPEN) { box.hidden = true; box.innerHTML = ""; return; } box.hidden = false;
    const ini = addM(k, -1), fimJ = addM(k, 6), ms = DATA.meses.filter((m) => m >= ini);
    const porMes = ms.map((m) => { const rc = receber(m); statusReceber(m, rc); return { m, rc }; });
    const pessoas = RECP ? [RECP] : [...new Set(porMes.filter((x) => x.m <= fimJ).flatMap((x) => x.rc.map((r) => r.pessoa)))].sort();
    const hoje = new Date(), cor = pal();
    const estim = (b) => DATA.fixos.some((f) => f.desc === b && !f.fim && /aluguel|condom|luz|energia/i.test(b));
    const fixo = (b) => DATA.fixos.some((f) => f.desc === b && !f.fim);
    const curto = (b) => b.replace(/\s*—.*$/, "").replace(/\s*\((anual|ingressos)[^)]*\)/gi, "").replace(/\s*\(\w{3}\/\d{2}\)$/, "").trim();
    const charts = [];
    box.innerHTML = `<div class="ext-docs">` + pessoas.map((p, pi) => {
      const linhas = porMes.map((x) => ({ m: x.m, it: x.rc.filter((r) => r.pessoa === p) })).filter((x) => x.it.length);
      const itens = {}; linhas.forEach((x) => x.it.forEach((r) => { const o = itens[r.base] || (itens[r.base] = { base: r.base, fim: x.m, valores: [], n: 0, pend: 0 });
        o.fim = x.m; if (r.valor - (r.pago || 0) > 0.015) o.n++; o.valores.push(r.valor); o.pend += r.valor - (r.pago || 0); }));
      const finitos = Object.values(itens).filter((o) => !fixo(o.base)), recorr = Object.values(itens).filter((o) => fixo(o.base));
      const totFin = finitos.reduce((s, o) => s + o.pend, 0);
      const jan = linhas.filter((x) => x.m <= fimJ);
      const cols = [...new Set(jan.flatMap((x) => x.it.map((r) => r.base)))].sort((a2, b2) => fixo(a2) - fixo(b2));
      const nomeCol = {}; cols.forEach((c) => (nomeCol[c] = curto(c))); const uniq = [...new Set(cols.map((c) => nomeCol[c]))];
      const resumoM = jan.map((x) => { const tm = x.it.reduce((s, r) => s + r.valor, 0), pg = x.it.reduce((s, r) => s + (r.st === "pago" ? r.valor : Math.min(r.valor, r.pago || 0)), 0); return { m: x.m, tm, pg, pend: Math.max(0, tm - pg) }; });
      const totJan = resumoM.reduce((s, x) => s + x.pend, 0), pagoJan = resumoM.reduce((s, x) => s + x.pg, 0);
      const temEst = jan.some((x) => x.it.some((r) => estim(r.base) && r.st !== "pago"));
      charts.push({ id: "extC" + pi, resumoM });
      return `<div class="ext-doc">
        <div class="ext-h"><div><h3>Valores a receber — ${esc(p)}</h3><div class="muted small">${lab(jan.length ? jan[0].m : ini)} a ${lab(jan.length ? jan[jan.length - 1].m : fimJ)} · gerado em ${fmtD(hoje)}</div></div>
          <div class="ext-tots"><div class="ext-tot"><div class="l">Já pago no período</div><div class="v pos">${R(pagoJan)}</div></div>
          <div class="ext-tot"><div class="l">Falta pagar no período${temEst ? "*" : ""}</div><div class="v neg">${R(totJan)}</div></div></div></div>
        <div class="ext-chart"><canvas id="extC${pi}"></canvas></div>
        <div class="tblwrap"><table class="tbl ext-t"><tr><th>Mês</th>${uniq.map((u) => `<th>${esc(u)}</th>`).join("")}<th>Total do mês</th><th>Situação</th></tr>` +
        jan.map((x, n) => { const rm = resumoM[n];
          const cel = (u) => { const rs = x.it.filter((r) => nomeCol[r.base] === u); if (!rs.length) return "—"; const v = rs.reduce((s, r) => s + r.valor, 0), pago = rs.every((r) => r.st === "pago"),
            par = rs.map((r) => (r.item.match(/\((\d+\/\d+)\)/) || [])[1]).filter(Boolean)[0], est = rs.some((r) => estim(r.base)) && !pago;
            return `<span class="${pago ? "ok" : "pend"}">${R(v)}${est ? "*" : ""}</span>` + (par ? `<div class="muted small">${par}</div>` : ""); };
          const st = rm.pend < 0.015 ? '<span class="tag good">Pago</span>' : rm.pg > 0.004 ? `<span class="tag bad">Falta ${R(rm.pend)}</span>` : x.m < mesAtual() ? '<span class="tag bad">Atrasado</span>' : '<span class="tag bad">Pendente</span>';
          return `<tr class="${x.m === k ? "sel" : ""}"><td><b>${lab(x.m)}</b></td>${uniq.map((u) => `<td>${cel(u)}</td>`).join("")}<td><b>${R(rm.tm)}</b></td><td>${st}</td></tr>`; }).join("") +
        `<tr class="total"><td>Total</td>${uniq.map(() => "<td></td>").join("")}<td>${R(resumoM.reduce((s, x) => s + x.tm, 0))}</td><td><span class="pend">falta ${R(totJan)}</span></td></tr></table></div>
        <p class="ext-leg"><span class="ok">■ verde = pago</span> · <span class="pend">■ vermelho = pendente</span>${temEst ? " · * valor estimado (aluguel, condomínio e luz mudam todo mês; vale o valor da conta quando chegar)" : ""}</p>
        <h4>Resumo por item</h4>
        <table class="tbl ext-t"><tr><th>Item</th><th>Valor por mês</th><th>Até</th><th>Meses restantes</th><th>Total restante</th></tr>` +
        finitos.filter((o) => o.pend > 0.5).map((o) => `<tr><td style="text-align:left">${esc(curto(o.base))}</td><td>${R(o.valores[o.valores.length - 1])}</td><td><b>${lab(o.fim)}</b> (última)</td><td>${o.n}</td><td class="pend"><b>${R(o.pend)}</b></td></tr>`).join("") +
        recorr.map((o) => `<tr><td style="text-align:left">${esc(curto(o.base))}</td><td>${R(o.valores[o.valores.length - 1])}${estim(o.base) ? "*" : ""}</td><td>todo mês (sem fim)</td><td>—</td><td>${R(o.valores[o.valores.length - 1])}/mês</td></tr>`).join("") +
        `</table>${finitos.some((o) => o.pend > 0.5) ? `<p class="muted small">Parcelas com fim: falta <b>${R(totFin)}</b> no total até a última parcela.</p>` : ""}
      </div>`;
    }).join("") + `</div><div class="ext-act"><span class="muted small" id="extStatus"></span><button type="button" class="btn sm" id="extCopy">📋 Copiar imagem</button><button type="button" class="btn ghost sm" id="extPng">Baixar imagem</button><button type="button" class="btn ghost sm" id="extPrint">Imprimir / salvar PDF</button></div>`;
    const ok = css("--good"), bad = css("--bad");
    charts.forEach((c) => { const ch = draw(c.id, "bar", c.resumoM.map((x) => lab(x.m)), [ds("Pago", c.resumoM.map((x) => Math.round(x.pg * 100) / 100), ok), ds("Pendente", c.resumoM.map((x) => Math.round(x.pend * 100) / 100), bad)], baseOpts(true, (v) => R0(v)));
      ch.options.animation = false; ch.update(); });
    $("extPrint").addEventListener("click", () => { document.body.classList.add("print-ext"); window.print(); setTimeout(() => document.body.classList.remove("print-ext"), 500); });
    $("extCopy").addEventListener("click", () => extratoImagem("copiar"));
    $("extPng").addEventListener("click", () => extratoImagem("baixar"));
  }
  function renderRecebidos(k) {
    const { mes, atras } = pendencias(k);
    $("tRecebido").innerHTML = `<tr><th>Pessoa</th><th>Devido em ${lab(k)}</th><th>Recebido</th><th>Pendente</th><th>Atrasado (meses anteriores)</th></tr>` +
      Object.entries(mes).filter(([p, o]) => passaPessoa(p) && (o.d || o.r || atras[p])).map(([p, o]) => `<tr><td>${esc(p)}</td><td>${R(o.d)}</td><td class="${o.r >= o.d - 0.005 && o.d ? "pos" : ""}">${R(o.r)}</td><td class="${o.pend > 0.005 ? "neg" : ""}">${R(o.pend)}</td><td class="${atras[p] > 0.005 ? "neg" : ""}">${R(atras[p])}</td></tr>`).join("") || `<tr><td colspan="5" class="muted">Nada a receber neste mês.</td></tr>`;
    const tA = Object.entries(atras).filter(([p]) => passaPessoa(p)).reduce((s, [, v]) => s + v, 0);
    $("recAviso").innerHTML = tA > 0.005 ? `<span class="icon-bad">Tem ${R(tA)} de reembolso atrasado. Cobre e, quando cair, lance na aba ENTRADA, tipo Recebi.</span>` : `<span class="muted small">Quando alguém te pagar, lance na aba ENTRADA, tipo Recebi.</span>`;
  }
  function renderLibera(k) {
    const ms = DATA.meses.filter((m) => m >= addM(k, 1)), v = ms.map((m) => Math.round(parcelasMeu(m) * 100) / 100), cor = pal();
    const cl = draw("cLibera", "line", ms.map(lab), [ds("Minhas parcelas por mês", v, cor[1], { fill: true, backgroundColor: cor[1] + "33", stepped: true, borderWidth: 2, pointRadius: 0,
      datalabels: { display: (c) => c.dataIndex === 0 || v[c.dataIndex] !== v[c.dataIndex - 1], align: "top" } })], baseOpts(false, (x) => R0(x)));
    cl.options.plugins.legend.display = false; cl.update();
    const quedas = [];
    for (let n = 1; n < ms.length; n++) { const dif = v[n - 1] - v[n]; if (dif > 5) {
      const fim = ms[n - 1], itens = DATA.dividas.filter((d) => d.fim === fim && d.custo > 0).map((d) => d.desc).concat(DATA.lanc.filter((l) => l.parcelado && l.fim === fim).map((l) => l.desc));
      quedas.push(`<tr><td>${lab(ms[n])}</td><td class="pos">+${R(dif)}/mês</td><td>${R(v[n])}</td><td style="text-align:left">${esc(itens.slice(0, 4).join(", "))}${itens.length > 4 ? " +" + (itens.length - 4) : ""}</td></tr>`); } }
    $("tLibera").innerHTML = `<tr><th>A partir de</th><th>Libera</th><th>Parcelas no mês</th><th>O que termina</th></tr>` + (quedas.join("") || `<tr><td colspan="4" class="muted">Nenhuma parcela termina no período.</td></tr>`);
  }
  function renderPrevReal() {
    const fs = DATA.fats.filter((f) => f.prev > 0);
    const linhas = fs.map((f) => { const j = idx(f.mes), atual = f.status === "Fechada" ? f.valor : (DATA.faturas[f.card] || [])[j] ?? f.valor, dif = atual - f.prev;
      return `<tr><td>${lab(f.mes)}</td><td>${esc(f.card)}</td><td>${R(f.prev)}</td><td>${R(atual)}</td><td class="${dif > 0.005 ? "neg" : dif < -0.005 ? "pos" : ""}">${dif > 0 ? "+" : ""}${R(dif)} (${P(f.prev ? dif / f.prev : 0)})</td><td>${f.status === "Fechada" ? "real (fechada)" : "previsão atual"}</td></tr>`; });
    const ms = DATA.meses.filter((m) => m <= REF.mes && (DATA.plano[m] || {}).mes);
    const gl = ms.map((m) => { const p = DATA.plano[m], g = lancMes(m).reduce((s, l) => s + l.meuTotal, 0), ref = (p.teto != null ? p.teto : DATA.minMes || 0);
      return `<tr><td>${lab(m)}</td><td>${R(ref)}</td><td>${R(g)}</td><td class="${g > ref + 0.005 ? "neg" : "pos"}">${g > ref ? "+" : ""}${R(g - ref)}</td></tr>`; });
    $("tPrevFat").innerHTML = `<tr><th>Fatura</th><th>Cartão</th><th>Previsto antes</th><th>Agora</th><th>Diferença</th><th>Situação</th></tr>` + (linhas.join("") || `<tr><td colspan="6" class="muted">Preencha "Previsão anterior" na aba Faturas para comparar.</td></tr>`);
    $("tPrevGasto").innerHTML = `<tr><th>Mês das compras</th><th>Planejado</th><th>Gasto lançado (valor das compras, sem VR)</th><th>Diferença</th></tr>` + gl.join("");
  }
  // ---------- metas e cortes ----------
  function renderMetas() {
    const k = F.mes, ms = DATA.meses.filter((m) => DATA.plano[m]), cor = pal();
    const metas = DATA.mc.metas.slice().sort((a, b) => a.prio - b.prio); let cum = 0;
    const acM = (m) => (DATA.plano[m] || {}).reservaAc || 0, rdM = (m) => (DATA.plano[m] || {}).reservaRend || 0;
    const quando = (alvo, f) => ms.find((m) => f(m) >= alvo - 0.005);
    $("metas").innerHTML = metas.map((mt) => { const ini = cum; cum += mt.obj;
      const hoje = Math.max(0, Math.min(mt.obj, DATA.reservaInformada - ini)), noMes = Math.max(0, Math.min(mt.obj, acM(k) - ini));
      const q = quando(cum, acM), qr = quando(cum, rdM), noPrazo = mt.prazo ? acM(mt.prazo) : null, ok = noPrazo != null && noPrazo >= cum - 0.005;
      return `<div class="meta-it"><div class="row-between"><b>${esc(mt.nome)}</b><span class="muted small">prioridade ${mt.prio} · objetivo ${R0(mt.obj)}${mt.prazo ? " até " + lab(mt.prazo) : ""}</span></div>
        <div class="bar"><span style="width:${mt.obj ? (noMes / mt.obj) * 100 : 0}%;background:${noMes >= mt.obj - 0.01 ? css("--good") : cor[0]}"></span></div>
        <div class="meta-l"><span>Hoje: <b>${R0(hoje)}</b> (${P(mt.obj ? hoje / mt.obj : 0)})</span><span>Fim de ${lab(k)}: <b>${R0(noMes)}</b> (${P(mt.obj ? noMes / mt.obj : 0)})</span>
        <span>Atinge em <b>${q ? lab(q) : "depois de " + lab(ms[ms.length - 1])}</b>${qr && qr !== q ? ` <span class="muted">(com rendimento estimado: ${lab(qr)})</span>` : ""}</span>
        ${mt.prazo ? `<span class="${ok ? "icon-ok" : "icon-warn"}">${ok ? "No prazo" : "Faltariam " + R0(cum - (noPrazo || 0)) + " no prazo"}</span>` : ""}</div></div>`; }).join("") || `<p class="muted">Cadastre metas na aba Metas e Cortes da planilha.</p>`;
    const alvo = []; cum = 0; metas.forEach((mt) => { cum += mt.obj; alvo.push([mt.nome, cum]); });
    draw("cMetas", "line", ms.map(lab), [
      ds("Reserva prevista (plano)", ms.map(acM), cor[0], { fill: false, borderWidth: 2.5, pointRadius: 2, tension: 0.2, datalabels: { display: (c) => c.dataIndex % 4 === 3 || c.dataIndex === ms.length - 1, align: "top" } }),
      ds("Com rendimento estimado de " + P(DATA.mc.rend) + " a.a. (projeção)", ms.map(rdM), cor[2], { fill: false, borderWidth: 2, borderDash: [6, 4], pointRadius: 0, tension: 0.2, datalabels: { display: false } })]
      .concat(alvo.map(([n, v], z) => ds("Meta: " + n.replace(/\s*\(.*\)/, ""), ms.map(() => v), css("--muted"), { fill: false, borderWidth: 1.5, borderDash: [2, 3], pointRadius: 0, datalabels: { display: false } }))),
      baseOpts(false, (v) => R0(v), { layout: { padding: { right: 44, top: 8 } } }));
    $("rendNota").textContent = `A linha tracejada verde é só uma projeção com ${P(DATA.mc.rend)} ao ano (ajuste na aba Metas e Cortes). O rendimento real depende da economia e não entra no plano.`;
    // assinaturas
    const as = DATA.mc.ass, tot = as.reduce((s, a) => s + a.valor, 0), ano = as.reduce((s, a) => s + a.ano, 0);
    const eco = as.filter((a) => a.manter === "Não").reduce((s, a) => s + a.ano, 0), aval = as.filter((a) => a.manter === "Avaliar").reduce((s, a) => s + a.ano, 0);
    const off = as.filter((a) => assOff(a.nome)), ecoM = off.reduce((s, a) => s + a.valor, 0), ecoA = off.reduce((s, a) => s + a.ano, 0);
    $("assResumo").textContent = `${as.length} assinaturas · ${R(tot)}/mês · ${R0(ano)} nos próximos 12 meses`;
    $("assEco").innerHTML = off.length ? `<div class="eco"><div><div class="l">Se cancelar ${off.length === 1 ? "esta" : "estas " + off.length}</div><div class="v pos">− ${R(ecoM)}/mês</div><div class="s">${R(ecoA)} nos próximos 12 meses · assinaturas passam de ${R(tot)} para <b>${R(tot - ecoM)}</b>/mês</div></div><button type="button" class="btn ghost sm" id="assReset">Manter todas de novo</button></div>` : "";
    $("tAss").innerHTML = `<tr><th>Assinatura</th><th>Paga com</th><th>Por mês</th><th>Próximos 12 meses</th><th>Até</th><th>Na planilha</th><th>Manter?</th></tr>` +
      as.slice().sort((a, b) => b.ano - a.ano).map((a) => { const o = assOff(a.nome); return `<tr class="${o ? "fora riscado" : ""}"><td>${esc(a.nome)}</td><td>${esc(a.paga)}</td><td>${R(a.valor)}</td><td>${R(a.ano)}</td><td>${/^\d{4}-\d\d$/.test(a.ate) ? lab(a.ate) : esc(a.ate)}</td><td><span class="tag ${a.manter === "Não" ? "bad" : a.manter === "Sim" ? "good" : ""}">${esc(a.manter)}</span></td><td><button type="button" class="sw ${o ? "" : "on"}" data-ass="${esc(a.nome)}" aria-pressed="${!o}"><i></i>${o ? "Cancelar" : "Manter"}</button></td></tr>`; }).join("") +
      `<tr class="total"><td>Total</td><td></td><td>${off.length ? `<span class="muted">${R(tot)}</span> → ${R(tot - ecoM)}` : R(tot)}</td><td>${off.length ? `<span class="muted">${R(ano)}</span> → ${R(ano - ecoA)}` : R(ano)}</td><td></td><td></td><td></td></tr>`;
    $("tAss").querySelectorAll("[data-ass]").forEach((b) => b.addEventListener("click", () => { assToggle(b.dataset.ass); renderMetas(); setTimeout(rotulaTabelas, 0); }));
    if ($("assReset")) $("assReset").addEventListener("click", () => { ASS_OFF = new Set(); assSave(); renderMetas(); setTimeout(rotulaTabelas, 0); });
    $("assAviso").innerHTML = (eco ? `<span class="icon-ok">Cancelando as marcadas "Não" você economiza ${R0(eco)} em 12 meses.</span><br>` : "") +
      (aval ? `<span class="icon-warn">${R0(aval)} em 12 meses estão marcadas "Avaliar". Marque Sim ou Não na aba Metas e Cortes.</span>` : "");
    // recorrentes
    const fim = REF.mes, ini = addM(fim, -2), g = {};
    DATA.lanc.filter((l) => semVR(l) && l.data.slice(0, 7) >= ini && l.data.slice(0, 7) <= fim).forEach((l) => { const n = l.desc.toUpperCase().replace(/\s+/g, " ").trim();
      const o = g[n] || (g[n] = { n: l.desc, cat: l.cat, qt: 0, tot: 0 }); o.qt++; o.tot += l.meuTotal; });
    const lst = Object.values(g).sort((a, b) => b.tot - a.tot).slice(0, 12);
    $("recResumo").textContent = `compras de ${lab(ini)} a ${lab(fim)} (aba Lançamentos, sem VR)`;
    $("tRec").innerHTML = `<tr><th>Onde</th><th>Categoria</th><th>Vezes</th><th>Total</th><th>Média por compra</th><th>Por mês</th></tr>` +
      (lst.map((o) => `<tr><td>${esc(o.n)}</td><td>${esc(o.cat)}</td><td>${o.qt}</td><td>${R(o.tot)}</td><td>${R(o.tot / o.qt)}</td><td>${R(o.tot / Math.max(1, new Set(DATA.lanc.filter((l) => l.desc.toUpperCase().replace(/\s+/g, " ").trim() === o.n.toUpperCase().replace(/\s+/g, " ").trim()).map((l) => l.data.slice(0, 7))).size))}</td></tr>`).join("") || `<tr><td colspan="6" class="muted">Sem lançamentos no período.</td></tr>`);
    const freq = lst.filter((o) => o.qt >= 3);
    $("recAviso2").innerHTML = freq.length ? `<span class="icon-warn">Compras frequentes: ${freq.map((o) => esc(o.n) + " (" + o.qt + "x, " + R0(o.tot) + ")").join(" · ")}. Pequenos gastos repetidos somam rápido.</span>` : "";
  }

  // ---------- simulação: novas compras e dívidas ----------
  const TIPOS = { compra: "Compra (cartão, Pix ou débito — à vista ou parcelada)", div: "Nova dívida (boleto, empréstimo, financiamento)" };
  const PIX = "Pix/débito";
  let SIM = null, SIM_DEF = null;
  const cent = (x) => Math.round(x * 100) / 100;
  function simLoad() {
    let s = null; try { localStorage.removeItem("sim-v2"); } catch (_) {}
    if (!s || !Array.isArray(s.itens)) s = { itens: [], modo: "orc" };
    s.itens.forEach((it) => { if (it.t === "parc" || it.t === "vista") { if (it.t === "vista") it.n = 1; it.t = "compra"; }
      if (!DATA.meses.includes(it.mes)) it.mes = SIM_DEF; if (it.cartao && it.cartao !== PIX && !DATA.cartoes.includes(it.cartao)) it.cartao = DATA.cartoes[0]; });
    return s;
  }
  const simSave = () => { try { localStorage.setItem("sim-v2", JSON.stringify(SIM)); } catch (_) {} };
  function novoItem(t) {
    const base = { id: Date.now() + "" + Math.random().toString(36).slice(2, 6), t, desc: "", valor: 0, pct: 0 };
    if (t === "compra") return Object.assign(base, { n: 1, cartao: DATA.cartoes[0], mes: SIM_DEF });
    return Object.assign(base, { n: 12, mes: DATA.meses.includes(addM(SIM_DEF, 1)) ? addM(SIM_DEF, 1) : SIM_DEF });
  }
  // cobranças do item: row = mês do plano (teto) que a parcela ocupa; pag = salário que paga
  function cobrancas(it) {
    const n = Math.max(1, Math.round(+it.n || 1)), out = [], pix = it.cartao === PIX;
    const parcela = it.t === "div" ? +it.valor || 0 : (+it.valor || 0) / n;
    const meu = parcela * (1 - Math.min(100, Math.max(0, +it.pct || 0)) / 100);
    for (let i = 0; i < n; i++) {
      if (it.t === "div") out.push({ row: addM(it.mes, i), pag: addM(it.mes, i), valor: parcela, meu, div: true });
      else out.push({ row: pix ? addM(it.mes, i) : addM(it.mes, i + 1), pag: pix ? addM(it.mes, i) : addM(it.mes, i + 1), valor: parcela, meu, div: n > 1 });
    }
    return { n, parcela, meu, lista: out };
  }
  function simCalc() {
    const pool = {}, divs = {};
    SIM.itens.forEach((it) => cobrancas(it).lista.forEach((c) => { const o = c.div ? divs : pool; o[c.row] = (o[c.row] || 0) + c.meu; }));
    const meses = DATA.meses.filter((k) => DATA.plano[k] && k >= REF.mes);
    let acc = 0;
    const linhas = meses.map((k) => {
      const p = DATA.plano[k], F = k, j = idx(k), pr = DATA.proj, mr = mesRes(k);
      const nPool = cent(pool[k] || 0), nDiv = cent(divs[k] || 0), nova = cent(nPool + nDiv);
      // à vista usa o limite e a sobra do mês; parcela e dívida nova usam só a sobra
      const aindaA = mr.ainda, aindaD = SIM.modo === "res" || !nova ? aindaA : Math.min(mr.limite - mr.usado - nPool, mr.sobra - nova) - Math.min(0, mr.limite - mr.usado, mr.sobra);
      const resD = mr.sobra - nova - Math.max(0, aindaD);
      acc += resD - (p.reserva || 0);
      const ent = j >= 0 ? pr.entradas[j] : 0;
      const obrig = j >= 0 ? Math.abs(pr.fixos[j]) + Math.abs(pr.parcelas[j]) + Math.abs(pr.variaveis[j]) - pr.reemb[j] : 0;
      return { k, F, nova, nPool, nDiv, ent, obrig, compA: ent ? obrig / ent : null, compD: ent ? (obrig + nova) / ent : null,
        sobraA: j >= 0 ? pr.sobra[j] : null, sobraD: j >= 0 ? pr.sobra[j] - nova : null,
        tetoA: cent(aindaA), tetoD: cent(aindaD), resA: p.reserva || 0, resD: cent(resD), accA: p.reservaAc || 0, accD: cent((p.reservaAc || 0) + acc), meta: p.meta || 0, p };
    });
    return { linhas };
  }
  function renderSimEditor() {
    const mesOpts = (sel) => DATA.meses.filter((k) => k >= DATA.planIni || k === sel).map((k) => `<option value="${k}" ${k === sel ? "selected" : ""}>${lab(k)}</option>`).join("");
    const carOpts = (sel) => DATA.cartoes.concat([PIX]).map((c) => `<option ${c === sel ? "selected" : ""}>${esc(c)}</option>`).join("");
    $("sItens").innerHTML = SIM.itens.length ? SIM.itens.map((it, n) => `
      <div class="simit" data-i="${n}">
        <div class="simit-h"><b>${n + 1}. ${TIPOS[it.t]}</b><button type="button" class="btn ghost sm" data-rm="${n}" aria-label="Remover">Remover</button></div>
        <div class="simit-g">
          <div class="f wide"><label>Descrição</label><input data-k="desc" type="text" value="${esc(it.desc)}" placeholder="${it.t === "div" ? "ex.: empréstimo, financiamento" : "ex.: tênis, passagem"}"></div>
          <div class="f"><label>${it.t === "div" ? "Valor da parcela (R$)" : "Valor total da compra (R$)"}</label><input data-k="valor" type="number" inputmode="decimal" step="0.01" min="0" value="${it.valor || ""}"></div>
          <div class="f"><label>${it.t === "div" ? "Nº de parcelas" : "Nº de vezes (1 = à vista)"}</label><input data-k="n" type="number" inputmode="numeric" step="1" min="1" max="60" value="${it.n}"></div>
          ${it.t === "div" ? "" : `<div class="f"><label>Forma de pagamento</label><select data-k="cartao">${carOpts(it.cartao)}</select></div>`}
          <div class="f"><label>${it.t === "div" ? "1ª parcela paga em" : "Mês da compra"}</label><select data-k="mes">${mesOpts(it.mes)}</select></div>
          <div class="f"><label>Outra pessoa me paga (%)</label><input data-k="pct" type="number" inputmode="numeric" step="1" min="0" max="100" value="${it.pct || ""}" placeholder="0"></div>
        </div>
        <p class="muted small" id="sInfo${n}"></p>
      </div>`).join("") : `<p class="muted">Nenhuma simulação ainda. Escolha abaixo o que você quer testar.</p>`;
    $("sModo").value = SIM.modo;
    $("sItens").querySelectorAll(".simit").forEach((box) => {
      const it = SIM.itens[+box.dataset.i];
      box.querySelectorAll("[data-k]").forEach((el) => el.addEventListener(el.tagName === "SELECT" ? "change" : "input", () => {
        const k = el.dataset.k; it[k] = k === "desc" || k === "cartao" || k === "mes" ? el.value : +el.value || 0; simSave(); renderSimResultado(); }));
      box.querySelector("[data-rm]").addEventListener("click", () => { SIM.itens.splice(+box.dataset.i, 1); simSave(); renderSimEditor(); renderSimResultado(); });
    });
  }
  const ab = (a, b, f = R0) => (Math.abs(a - b) < 0.005 ? f(b) : `<span class="muted">${f(a)}</span> → <b>${f(b)}</b>`);
  function renderSimResultado() {
    const cor = pal(), card0 = DATA.cartoes[0] || "Inter";
    // informações por item + regras
    const av = [];
    SIM.itens.forEach((it, n) => {
      const c = cobrancas(it), nome = it.desc ? "“" + esc(it.desc) + "”" : "Item " + (n + 1), el = $("sInfo" + n);
      if (!it.valor) { if (el) el.textContent = "Preencha o valor."; return; }
      const ini = c.lista[0].pag, fim = c.lista[c.lista.length - 1].pag;
      const r0 = c.lista[0].row, r1 = c.lista[c.lista.length - 1].row;
      if (el) el.innerHTML = (it.t === "div" ? `${c.n}x de ${R(c.parcela)} (total ${R(c.parcela * c.n)}) · pago com o salário de ${lab(ini)}${c.n > 1 ? " até " + lab(fim) : ""}`
        : (c.n > 1 ? `${c.n}x de ${R(c.parcela)}` : `${R(c.parcela)} à vista`) + ` no ${esc(it.cartao)} · ${c.n > 1 ? `entra nas dívidas fixas de ${lab(r0)} até ${lab(r1)}` : `usa o limite de ${lab(r0)}`}`) +
        (it.pct ? ` · meu custo ${R(c.meu)}/mês (${esc(it.pct)}% volta pra mim)` : "");
      const p = DATA.plano[it.mes] || {};
      if (it.t !== "div" && it.cartao !== card0 && it.cartao !== PIX) av.push(`<span class="icon-warn">${nome}: a combinação era parar de usar ${esc(it.cartao)} e concentrar no ${esc(card0)}.</span>`);
      if (fim > DATA.meses[DATA.meses.length - 1]) av.push(`<span class="icon-warn">${nome}: as últimas parcelas passam de ${lab(DATA.meses[DATA.meses.length - 1])}, fim da projeção da planilha.</span>`);
    });
    const temValor = SIM.itens.some((it) => +it.valor > 0);
    $("sRes").hidden = !temValor;
    if (!temValor) return;
    const { linhas } = simCalc();
    const afet = linhas.filter((l) => l.nova > 0), primeiro = afet.length ? afet[0].k : linhas[0].k;
    const vis = linhas.filter((l) => l.k >= primeiro);
    const ult = linhas[linhas.length - 1];
    const totMeu = SIM.itens.reduce((s, it) => { const c = cobrancas(it); return s + c.meu * c.n; }, 0);
    const totCheio = SIM.itens.reduce((s, it) => { const c = cobrancas(it); return s + c.parcela * c.n; }, 0);
    const maxN = afet.reduce((a, l) => (l.nova > a.nova ? l : a), { nova: 0 });
    const maxC = afet.reduce((a, l) => (l.compD != null && l.compD > (a.compD || 0) ? l : a), { compD: 0 });
    const cortOrc = vis.reduce((s, l) => s + (l.tetoA - l.tetoD), 0), difRes = ult.accD - ult.accA;
    $("sKpis").innerHTML = [
      ["Custo total para mim", R(totMeu), totCheio - totMeu > 0.005 ? "valor cheio " + R(totCheio) : afet.length + " mês(es) com cobrança"],
      ["Maior cobrança no mês", R(maxN.nova), maxN.k ? "em " + lab(maxN.k) : ""],
      ["Limite dos meses", "−" + R(cortOrc), SIM.modo === "res" ? "limite mantido" : "a menos para gastar no período"],
      ["Reserva em " + lab(ult.k), R(ult.accD), (difRes < 0 ? "−" : "+") + R(Math.abs(difRes)) + " vs. sem a simulação", ult.accD < 0 ? "neg" : difRes < -0.005 ? "" : "pos"],
      ["Entrada comprometida", maxC.k ? P(maxC.compD) : "—", maxC.k ? "no pior mês (" + lab(maxC.F) + "), antes " + P(maxC.compA) : ""],
    ].map(([l, v, s, c]) => `<div class="kpi"><div class="l">${l}</div><div class="v ${c || ""}">${v}</div><div class="s">${s}</div></div>`).join("");
    // avisos do planejamento
    const neg = vis.filter((l) => l.resD < -0.005), noMin = vis.filter((l) => l.nPool > 0 && SIM.modo === "orc" && l.tetoD < -0.005);
    const abaixoMeta = vis.filter((l) => l.nova > 0 && l.resD >= -0.005 && l.resD < l.meta - 0.01 && l.resA >= l.meta - 0.01);
    const resNeg = vis.find((l) => l.accD < -0.005);
    if (neg.length) av.unshift(`<span class="icon-bad">Em ${neg.length} mês(es) a conta não fecha (${neg.map((l) => lab(l.k) + " " + R0(l.resD)).join(", ")}): a diferença teria que sair da reserva.</span>`);
    if (resNeg) av.unshift(`<span class="icon-bad">A reserva ficaria negativa a partir de ${lab(resNeg.k)} (${R(resNeg.accD)}).</span>`);
    if (noMin.length) av.push(`<span class="icon-bad">Passa do limite em ${noMin.map((l) => lab(l.k) + " (falta " + R0(-l.tetoD) + ")").join(", ")}: essa diferença sairia da reserva.</span>`);
    if (abaixoMeta.length) av.push(`<span class="icon-warn">A reserva do mês fica abaixo da meta de ${P(DATA.pct)} em ${abaixoMeta.map((l) => lab(l.k)).join(", ")}.</span>`);
    { const mm = {}; SIM.itens.forEach((it) => cobrancas(it).lista.forEach((c) => { if (c.div) mm[c.row] = (mm[c.row] || 0) + c.meu; })); const ruim = Object.keys(mm).sort().filter((m) => DATA.div[m] && mm[m] > (DATA.div[m].livre || 0) + 0.005);
      if (ruim.length) av.push(`<span class="icon-bad">Não cabe em ${ruim.map(lab).join(", ")}: tiraria do mínimo de gastos livres ou da reserva.</span>`); }
    if (!av.length) av.push(`<span class="icon-ok">Cabe no planejamento: ${SIM.modo === "res" ? "o limite continua o mesmo e a reserva absorve a compra" : "a compra cabe no limite dos meses e a meta da reserva continua batida"}.</span>`);
    { const mais = {}; SIM.itens.forEach((it) => cobrancas(it).lista.forEach((c) => { if (c.div) mais[c.row] = (mais[c.row] || 0) + c.meu; })); const a = quandoChega(), b = quandoChega(null, 0, mais), pior = Math.max(0, ...Object.keys(mais).map((m) => mais[m] / rendaRef(m)));
      if (Object.keys(mais).length) av.push(!a ? `<span class="icon-warn">Enquanto durar, aumenta as dívidas fixas em até ${P(pior)} da renda e afasta o objetivo de ${P(DATA.objPct)}.</span>` : a === b ? `<span class="icon-ok">O objetivo de ${P(DATA.objPct)} continua em ${lab(a)}.</span>` : `<span class="icon-warn">O objetivo de ${P(DATA.objPct)} passa de ${lab(a)} para ${b ? lab(b) : "depois de " + lab(DATA.meses[DATA.meses.length - 1])}.</span>`); }
    av.push(`<span class="muted small">Se decidir fazer, lance na aba ENTRADA, tipo Compra, para entrar no planejamento de verdade.</span>`);
    $("sAviso").innerHTML = av.join("<br>");
    // gráficos
    const L = vis.map((l) => lab(l.k));
    const ultAf = afet.length ? afet[afet.length - 1].k : primeiro, vl = vis.filter((l) => l.k <= addM(ultAf, 2)), bad = css("--bad");
    const cl = draw("cSimLivre", "bar", vl.map((l) => lab(l.k)), [ds("Nova parcela", vl.map((l) => l.nova), cor[1]), ds("Ainda posso gastar", vl.map((l) => Math.max(0, l.tetoD)), cor[0]),
      ds("Vai para a reserva", vl.map((l) => Math.max(0, l.resD)), cor[2])].concat(vl.some((l) => l.resD < -0.005) ? [ds("Falta (sai da reserva)", vl.map((l) => Math.min(0, l.resD)), bad)] : []), baseOpts(true, (v) => R0(v)));
    if (vl.length > 8) { cl.options.plugins.datalabels.display = (c) => c.datasetIndex === 0 && !!c.raw && (c.dataIndex === 0 || vl[c.dataIndex].nova !== vl[c.dataIndex - 1].nova); cl.update(); }
    draw("cSimRes", "line", L, [
      ds("Sem a simulação", vis.map((l) => l.accA), css("--muted"), { fill: false, tension: 0.2, borderWidth: 2, borderDash: [6, 4], pointRadius: 0, datalabels: { display: false } }),
      ds("Com a simulação", vis.map((l) => l.accD), cor[0], { fill: false, tension: 0.2, borderWidth: 2, pointRadius: 3, pointBackgroundColor: cor[0] })],
      baseOpts(false, (v) => R0(v), {}));
    const cr = charts.cSimRes; cr.options.plugins.datalabels.display = (c) => c.datasetIndex === 1 && (c.dataIndex === vis.length - 1 || c.dataIndex % 3 === 0); cr.update();
    // tabela
    $("tSim").innerHTML = `<tr><th>Mês</th><th>Nova parcela</th><th>Entrada comprometida</th><th>Ainda posso gastar</th><th>Vai para a reserva</th><th>Conta + reserva</th><th>Sobra do mês</th></tr>` +
      vis.map((l) => `<tr class="${l.nova > 0 ? "" : "fora"}"><td>${lab(l.F)}</td><td>${l.nova ? R(l.nova) : "—"}</td><td>${l.compA == null ? "—" : ab(l.compA, l.compD, P)}</td>
        <td class="${l.tetoD < 0 ? "neg" : ""}">${ab(l.tetoA, l.tetoD)}</td><td class="${l.resD < 0 ? "neg" : ""}">${ab(l.resA, l.resD)}</td><td class="${l.accD < 0 ? "neg" : ""}">${ab(l.accA, l.accD)}</td><td class="${l.sobraD != null && l.sobraD < 0 ? "neg" : ""}">${l.sobraA == null ? "—" : ab(l.sobraA, l.sobraD)}</td></tr>`).join("");
  }
  function renderSim() { if (!SIM) SIM = simLoad(); renderSimEditor(); renderSimResultado(); }
  document.addEventListener("keydown", (e) => { if (e.key === "Escape") fecharSimRapida(); });
  document.querySelectorAll("[data-add]").forEach((b) => b.addEventListener("click", () => { SIM.itens.push(novoItem(b.dataset.add)); simSave(); renderSimEditor(); renderSimResultado(); }));
  $("sModo").addEventListener("change", (e) => { SIM.modo = e.target.value; simSave(); renderSimResultado(); });
  $("sLimpar").addEventListener("click", () => { SIM.itens = []; simSave(); renderSimEditor(); renderSimResultado(); });

  // ---------- senha de acesso (quem confere é o Codigo.gs, não esta página) ----------
  function portao() {
    try { ["dash-acesso", "dash-data", "saldo-inicio"].forEach((x) => localStorage.removeItem(x)); } catch (_) {} // restos da versão antiga
    if (CFG.DEMO) { document.body.classList.remove("travado"); $("sair").hidden = true; $("reload").hidden = true; useWorkbook(montaWb(CFG.DEMO)); setStatus("Modelo para validar · números de " + CFG.DEMO_DATA); return; }
    if (!CFG.API_URL) { document.body.classList.remove("travado"); setStatus("Falta o endereço do script em config.js (API_URL). Veja o passo a passo."); return; }
    if (pegaChave()) { document.body.classList.remove("travado"); load(); return; }
    const ov = document.createElement("div"); ov.className = "lock"; ov.setAttribute("role", "dialog"); ov.setAttribute("aria-modal", "true");
    ov.innerHTML = `<form class="lock-box" id="lkF"><img class="logo-lk" src="img/logo.png" alt=""><h2>Controle Financeiro</h2><p class="muted small">Digite a senha para ver o dashboard.</p>
        <input type="password" id="lkS" autocomplete="current-password" placeholder="Senha" aria-label="Senha" required><label class="lk-rem"><input type="checkbox" id="lkR"> Lembrar neste aparelho por 30 dias</label>
        <button class="btn" type="submit" id="lkB">Entrar</button><p class="lk-err" id="lkE" role="alert"></p></form>`;
    document.body.appendChild(ov); document.body.classList.add("travado"); setTimeout(() => $("lkS").focus(), 50);
    $("lkF").addEventListener("submit", async (e) => { e.preventDefault(); const v = $("lkS").value; if (!v) return;
      $("lkB").disabled = true; $("lkE").textContent = "Conferindo…";
      try { const j = await chama({ acao: "entrar", senha: v });
        if (j.ok) { guardaChave(j.chave, $("lkR").checked); ov.remove(); document.body.classList.remove("travado"); load(); return; }
        $("lkE").textContent = j.erro === "bloqueado" ? "Muitas tentativas. Espere 15 minutos." : j.erro === "configurar" ? "Falta criar a senha no script (propriedade SENHA)." : "Senha incorreta.";
      } catch (_) { $("lkE").textContent = "Não consegui falar com o script. Confira a internet e o API_URL."; }
      $("lkB").disabled = false; $("lkS").value = ""; $("lkS").focus(); });
  }
  $("sair").addEventListener("click", async () => { const c = pegaChave(); guardaChave(null); try { if (c) await chama({ acao: "sair", chave: c }); } catch (_) {} location.reload(); });
  portao();
})();

// ocultar / mostrar a barra de abas e filtros (celular)
document.addEventListener("click", (e) => {
  if (e.target.closest && e.target.closest("#stickHide")) document.body.classList.add("stick-off");
  else if (e.target.closest && e.target.closest("#stickShow")) document.body.classList.remove("stick-off");
});
