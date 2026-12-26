"use strict";

// Signed euro values in both files. Initial data for the accounting demo only.
const bankExample = `data;descricao;valor
02/03/2026;TRF Renda Brumazulix;-1.234,56
03/03/2026;DD Luz Faíscora;-86,42
04/03/2026;COMPRA Papel Nuvólio;-32,90
05/03/2026;TPA 083 Nimbrela;245,00
06/03/2026;PAG SERV Fibrotália;-53,20
07/03/2026;COMPRA Café Grãolumez;-18,70
09/03/2026;TRF Tipografia Tintaluxo;-369,00
10/03/2026;COMISSÃO MANUTENÇÃO CONTA;-7,50
10/03/2026;IMPOSTO DO SELO;-0,30
11/03/2026;TRF FORNECEDOR 024;-98,40
12/03/2026;DD Seguráviax;-112,34
13/03/2026;TRF RECEBIDA Maréfioz;820,00
14/03/2026;COMPRA Posto Rodálio;-64,18
16/03/2026;PAG SERV Aguarimex;-24,10
17/03/2026;TRF Oficina Eixólia;-179,99
18/03/2026;TPA 017 Coralíneo;145,50
19/03/2026;COMPRA Brisapixelix;-47,80
20/03/2026;TRF Transportes Velonimbo;-320,00
23/03/2026;PAG SERV Arquivélio;-74,90
25/03/2026;DD Aluguer Voltirama;-216,30
27/03/2026;PAGAMENTO IVA;-658,00
30/03/2026;TRF RECEBIDA Florestíria;1.460,00`;

const invoiceExample = `data;entidade;valor;fatura
02/03/2026;Renda Brumazulix;-1234,56;FT 42
02/03/2026;Luz Faíscora;-86,42;FT 318
04/03/2026;Papel Nuvólio;-32,90;FT 78
05/03/2026;Nimbrela;245,00;FT 101
01/03/2026;Fibrotália;-53,20;FT 52
06/03/2026;Tipografia Tintaluxo;-246,00;FT 62
09/03/2026;Tipografia Tintaluxo;-123,00;FT 63
10/03/2026;Cedrovítreo;-98,40;FT 91
11/03/2026;Telhanuvemix;-98,40;FT 12
11/03/2026;Seguráviax;-112,34;FT 207
12/03/2026;Maréfioz;820,00;FT 102
16/03/2026;Aguarimex;-24,10;FT 729
17/03/2026;Oficina Eixólia;-180,00;FT 84
18/03/2026;Coralíneo;145,50;FT 103
19/03/2026;Transportes Velonimbo;-320,00;FT 16
24/03/2026;Aluguer Voltirama;-216,30;FT 53
30/03/2026;Florestíria;1460,00;FT 104`;

function cents(value, allowZero = false) {
  let s = value.trim().replace(/\s*(€|EUR)$/i,"").replace(/^−/,"-");
  if (/^\(.*\)$/.test(s)) s = "-" + s.slice(1,-1);
  const suffix = /^(\d[\d.,\s]*?)\s*([DC+-])$/i.exec(s);
  if (suffix) s = (/[D-]/i.test(suffix[2]) ? "-" : "") + suffix[1];
  if (/^[+-]?\d{1,3}(\s\d{3})+([,.]\d\d?)?$/.test(s)) s = s.replace(/\s/g,"");
  if (/^[+-]?\d{1,3}(,\d{3})+\.\d\d?$/.test(s)) s = s.replaceAll(",","");
  if (/^[+-]?\d{1,3}(\.\d{3})+,\d\d?$/.test(s)) s = s.replaceAll(".","");
  if (!/^[+-]?\d+([.,]\d\d?)?$/.test(s)) throw Error("valor inválido");
  const [whole, fraction = ""] = s.split(/[.,]/);
  const amount = Number(whole + fraction.padEnd(2, "0"));
  if (!Number.isSafeInteger(amount) || (!amount && !allowZero)) throw Error("valor inválido ou nulo");
  return amount;
}

function day(value) {
  const local = /^(\d{2})([-/])(\d{2})\2(\d{4})$/.exec(value);
  const iso = local ? local[4] + "-" + local[3] + "-" + local[1] : value;
  const date = new Date(iso);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso) || !Number.isFinite(+date) || date.toISOString().slice(0,10) !== iso)
    throw Error("Data inválida.");
  return +date / 86400000;
}
function csvGrid(text) {
  const widths = new Map();
  for (const line of text.split(/\r?\n/)) {
    const plain = line.replace(/"(?:""|[^"])*"/g, "");
    for (const sep of [";", "\t", ","]) {
      const n = plain.split(sep).length;
      if (n >= 3) widths.set(sep+n, (widths.get(sep+n)||0)+1);
    }
  }
  const best = [...widths].sort((a,b) => b[1]-a[1])[0];
  if (!best) throw Error("Verifique o separador e a codificação do CSV (UTF-8 ou Windows-1252).");
  const split = typeof module === "undefined" ? splitCSV : require("./xlsx.js").splitCSV;
  return {rows:split(text,best[0][0])};
}

async function fileGrid(file) {
  if (/\.xls$/i.test(file.name)) throw Error("Guarde o ficheiro .xls como CSV ou .xlsx.");
  const data = await file.arrayBuffer();
  if (/\.xlsx$/i.test(file.name)) {
    try {
      const reader = typeof module === "undefined" ? readWorkbook : require("./xlsx.js");
      return await reader(data);
    } catch { throw Error("Não foi possível ler o livro .xlsx. Guarde a folha como CSV."); }
  }
  let text;
  try { text = new TextDecoder("utf-8",{fatal:true}).decode(data); }
  catch { text = new TextDecoder("windows-1252").decode(data).replaceAll("\x80","€"); }
  return csvGrid(text);
}

function columns(header, invoices) {
  const fields = header.map(normalize);
  let ambiguous = false;
  function unique(pattern) {
    const hits = fields.flatMap((s,i) => pattern.test(s) ? [i] : []);
    if (hits.length > 1) ambiguous = true;
    return hits.length === 1 ? hits[0] : undefined;
  }
  const movement = unique(/^data (mov|movimento|do movimento)$/);
  const bpi = fields.join("|") === "data|data|descricao do movimento|moeda|valor|saldo";
  return {
    date: invoices ? unique(/^data( (de )?emissao)?$/) : bpi ? 0 : movement ?? unique(/^data$/),
    name:unique(invoices ? /^(emitente|entidade|fornecedor)$/ : /^(descritivo|descricao( do movimento)?)$/),
    value:unique(invoices ? /^(total|valor)$/ : /^(valor|movimento)( eur)?$/),
    debit:unique(/^debito( eur)?$/), credit:unique(/^credito( eur)?$/),
    currency:unique(/^moeda$/), id:unique(/^((n|n o|no|numero) )?fatura( atcud)?$/),
    type:unique(/^tipo$/), status:unique(/^situacao$/), ambiguous
  };
}

function detect(grid, invoices) {
  for (const [index, row] of grid.rows.entries()) {
    if (row.length < 3) continue;
    const c = columns(row,invoices);
    if (c.ambiguous || c.date == null || c.name == null) continue;
    const signed = c.value != null && c.debit == null && c.credit == null;
    const split = c.value == null && c.debit != null && c.credit != null;
    if (!signed && !split) continue;
    const purchase = invoices && (normalize(row[c.name]) === "emitente" || c.type != null);
    if (invoices && (c.id == null || (purchase && (c.type == null || c.status == null)))) continue;
    const extra = {};
    if (purchase) {
      const fields = row.map(normalize);
      for (const [key,title] of Object.entries({nif:"nif",vat:"iva",base:"base tributavel",sector:"setor",
        seller:"comunicacao emitente",buyer:"comunicacao adquirente"}))
        extra[key] = fields.indexOf(title);
    }
    return {...c, ...extra, start:index+1, purchase};
  }
}

function readRows(grid, map, {keepCancelled=false, clean=false} = {}) {
  if (!map) throw Error("Selecione as colunas do ficheiro.");
  const rows = [], excluded = {};
  const exclude = reason => excluded[reason] = (excluded[reason] || 0)+1;
  const side = s => !s || s === "-" || /^[-+]?0+([.,]00?)?( ?€)?$/.test(s) ? 0 : Math.abs(cents(s));
  let first = Infinity, last = -Infinity;
  let documents = 0;
  for (const row of grid.rows.slice(map.start)) {
    const get = key => row[map[key]] || "";
    const rawDate = get("date");
    if (!rawDate && row.length === 13 && row[3] === "Nota" && row[4] === limitText) continue;
    const cancelled = /anulad|cancelad/.test(normalize(get("status")));
    if (!/\d/.test(rawDate) && row.some(s => /^(totais|total|saldo (final|inicial))\b/.test(normalize(s)))) {
      exclude("totais ou saldos"); continue;
    }
    if (map.purchase && (get("id") || rawDate || cancelled)) documents++;
    if (cancelled && !(map.purchase && keepCancelled)) { exclude("documentos anulados"); continue; }
    try {
      if (!grid.excel && map.start && row.length !== grid.rows[map.start-1].length)
        throw Error("número de colunas diferente do cabeçalho");
      if (get("currency") && !/^(€|eur)$/i.test(get("currency"))) throw Error("moeda diferente do euro");
      const serial = grid.excel && /^\d{1,5}(\.\d+)?$/.test(rawDate);
      const d = serial ? Math.floor(Number(rawDate)) - (grid.mac ? 24107 : 25569) : day(rawDate);
      const item = {day:d, name:get("name"), id:get("id") || undefined};
      if (!item.name || (map.id != null && !item.id)) throw Error("descrição ou número em falta");
      if (map.value != null) item.cents = cents(get("value"),clean || cancelled);
      else {
        const debit = side(get("debit")), credit = side(get("credit"));
        if (!!debit === !!credit) throw Error("débito e crédito inválidos");
        item.cents = credit - debit;
      }
      if (map.reverse) item.cents = -item.cents;
      if (map.purchase) {
        const type = normalize(get("type"));
        if (!/^(fatura( simplificada| recibo)?|nota de credito)$/.test(type)) throw Error("tipo de documento desconhecido");
        item.cents = Math.abs(item.cents) * (type === "nota de credito" ? 1 : -1);
        const issuer = /^(\d{9})\s*-\s*(.+)$/.exec(item.name);
        if (issuer) { item.nif = issuer[1]; item.name = issuer[2]; }
        else if (/^\d{9}$/.test(get("nif"))) item.nif = get("nif");
        if (cancelled) item.cancelled = true;
        if (clean) {
          const amount = key => get(key) ? Math.abs(cents(get(key),true)) * (type === "nota de credito" ? -1 : 1) : "";
          Object.assign(item,{type:get("type"),status:get("status"),vat:amount("vat"),base:amount("base"),
            sector:get("sector"),seller:get("seller"),buyer:get("buyer")});
        }
      }
      rows.push(item);
      first = Math.min(first,d);
      last = Math.max(last,d);
    } catch (e) { exclude(cancelled && !clean ? "documentos anulados" : e.message); }
  }
  return {rows, excluded, first, last, documents};
}

function documentKey(item) {
  return JSON.stringify([item.nif || normalize(item.name), item.id.trim().toLowerCase()]);
}

function mergeInvoices(parts, clean=false) {
  const seen = new Map(), unique = [], excluded = {};
  let duplicates = 0, conflicts = 0, newest = -Infinity;
  for (const part of parts) {
    for (const [reason,n] of Object.entries(part.excluded)) excluded[reason] = (excluded[reason] || 0)+n;
    if (part.documents) newest = Math.max(newest,part.last);
    for (const item of part.rows) {
      if (!item.id) { unique.push(item); continue; }
      const key = documentKey(item);
      if (!seen.has(key)) seen.set(key,new Map());
      const totals = seen.get(key);
      if (totals.has(item.cents)) {
        duplicates++;
        // Uma anulação prevalece sobre uma cópia anterior do documento.
        if (item.cancelled) unique[totals.get(item.cents)] = item;
        continue;
      }
      if (totals.size === 1) conflicts++;
      totals.set(item.cents,unique.length);
      unique.push(item);
    }
  }
  const rows = clean ? unique : unique.filter(d => !d.cancelled);
  const cancelled = unique.length - rows.length;
  if (cancelled) excluded["documentos anulados"] = (excluded["documentos anulados"] || 0)+cancelled;
  let first = Infinity, last = -Infinity;
  for (const row of rows) {
    first = Math.min(first,row.day);
    last = Math.max(last,row.day);
  }
  return {rows,first,last,excluded,duplicates,conflicts,newest,limited:parts.some(p => p.documents >= 300)};
}

function mergeNote(result) {
  return "Duplicados ignorados (" + result.duplicates + ")." + (result.conflicts ?
    " Há documentos do mesmo fornecedor com o mesmo número e totais diferentes. Mantivemos todos. Confira os valores." : "");
}

function communicationDeadline(bankEnd) {
  const end = new Date(bankEnd * 86400000);
  return Date.UTC(end.getUTCFullYear(),end.getUTCMonth()+1,5)/86400000;
}

function beforeDeadline(bankEnd, newest) {
  return Number.isFinite(newest) && newest <= communicationDeadline(bankEnd);
}

function parseCSV(text, invoices = false) {
  const grid = csvGrid(text);
  const result = readRows(grid, detect(grid,invoices));
  if (!result.rows.length) throw Error("Não há registos válidos.");
  return result.rows;
}

const matched = "conciliado", review = "a rever", missing = "falta documento", exempt = "sem documento necessário";
const money = new Intl.NumberFormat("pt-PT", {style:"currency", currency:"EUR"});
const euro = n => money.format(n / 100);
const normalize = name => name.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const tokens = name => new Set(normalize(name).split(" ").filter(t =>
  t.length > 1 && !/^(lda|sa|de|do|da|dos|das|unipessoal|trf|pag|serv|compra|dd|tpa|recebida|fornecedor|\d+)$/.test(t)));

function reconcile(bank, invoices) {
  const identities = new Set();
  const amounts = new Map(), parties = new Map(), lookup = new Map();
  function append(index, key, item) {
    if (!index.has(key)) index.set(key, []);
    index.get(key).push(item);
  }
  invoices.forEach((item, index) => {
    const key = item.nif || normalize(item.name);
    if (item.id) {
      const identity = documentKey(item) + "|" + item.cents;
      if (identities.has(identity)) throw Error("Há uma fatura repetida para a mesma entidade. Verifique a lista de faturas.");
      identities.add(identity);
    }
    if (!parties.has(key)) {
      const party = {words:[...tokens(item.name)], nif:item.nif, amounts:new Map()};
      parties.set(key, party);
      for (const word of party.words) append(lookup, word, party);
      if (item.nif) append(lookup, item.nif, party);
    }
    const party = parties.get(key);
    const doc = {day:item.day, cents:item.cents, index, party};
    append(party.amounts,item.cents,doc);
    append(amounts, item.cents, doc);
  });
  // Store equally ranked single candidates together. Repeated amounts can
  // otherwise create millions of objects and sets of competing row numbers.
  const proposals = [];
  const claims = new Int32Array(invoices.length);
  const results = bank.map((movement, row) => {
    const result = {movement, status:missing, invoices:[], reason:""};
    if (/^(comissa(o|es)|imposto do selo|(?:pagamento |pag )?(iva|irc|irs|impostos))\b/.test(normalize(movement.name)))
      return {...result, status:exempt};

    const words = tokens(movement.name);
    const numbers = new Set(movement.name.match(/(?<!\d)\d{9}(?!\d)/g) || []);
    const candidates = new Set();
    for (const key of [...words,...numbers])
      for (const party of lookup.get(key) || []) candidates.add(party);

    const choices = [], singles = new Map();
    let possibilities = 0;
    function claim(d) {
      if (!claims[d.index]) claims[d.index] = row+1;
      else if (claims[d.index] !== row+1) claims[d.index] = -1;
    }
    function single(doc, similarity) {
      const gap = Math.abs(movement.cents-doc.cents);
      if (gap > 50 || (gap && !similarity)) return;
      claim(doc);
      possibilities++;
      const days = Math.abs(doc.day-movement.day);
      const score = (gap ? 40-gap/5 : 60) + Math.max(0,20-days*2) + similarity*40;
      let choice = singles.get(score);
      if (!choice || choice.gap !== gap || choice.similarity !== similarity) {
        choice = {row, score, gap, similarity, docs:[]};
        singles.set(score,choice);
        choices.push(choice);
      }
      choice.docs.push(doc);
    }
    // A different legal name can still yield a tentative exact-amount match.
    for (const doc of amounts.get(movement.cents) || [])
      if (!candidates.has(doc.party)) single(doc,0);

    for (const party of candidates) {
      let similarity = party.words.filter(w => words.has(w)).length / (party.words.length || 1);
      if (party.nif && numbers.size) similarity = numbers.has(party.nif) && numbers.size === 1 ? 1 : 0;
      for (const [amount,docs] of party.amounts) {
        if (Math.sign(amount) !== Math.sign(movement.cents)) continue;
        if (Math.abs(amount-movement.cents) <= 50)
          for (const doc of docs) single(doc,similarity);
        const rest = movement.cents - amount;
        if (!similarity || Math.abs(amount) > Math.abs(rest) || Math.sign(rest) !== Math.sign(amount)) continue;
        const partners = party.amounts.get(rest);
        if (!partners || (docs === partners && docs.length < 2)) continue;

        // Each date band represents all pairs whose farther date is at
        // most this far away. Scores stop changing at ten days.
        possibilities += docs === partners ? docs.length*(docs.length-1)/2 : docs.length*partners.length;
        const bands = new Set();
        for (const list of docs === partners ? [docs] : [docs,partners]) {
          for (const d of list) {
            claim(d);
            bands.add(Math.min(10,Math.abs(d.day-movement.day)));
          }
        }
        for (const band of bands) {
          choices.push({row,score:80-band*2+similarity*40,similarity,gap:0,docs,partners,band});
        }
      }
    }
    for (const choice of choices) {
      choice.ambiguous = possibilities > 1;
      proposals.push(choice);
    }
    return result;
  });

  // Reserve even tentative matches. Equal claims across movements need review.
  proposals.sort((a,b) => b.score - a.score);
  const used = new Uint8Array(invoices.length);
  for (const p of proposals) {
    const r = results[p.row];
    if (r.invoices.length) continue;
    const available = d => !used[d.index] &&
      (!p.partners || p.band === 10 || Math.abs(d.day-r.movement.day) <= p.band);
    const first = p.docs.find(available);
    if (!first) continue;
    const group = [first];
    if (p.partners) {
      const second = p.partners.find(d => d !== first && available(d));
      if (!second) continue;
      group.push(second);
      group.sort((a,b) => a.index-b.index);
    }
    const days = Math.max(...group.map(d => Math.abs(d.day-r.movement.day)));
    const reasons = [];
    if (p.ambiguous) reasons.push("Há várias faturas possíveis.");
    if (group.some(d => claims[d.index] === -1)) reasons.push("A fatura pode corresponder a outro movimento.");
    if (p.similarity < 1) reasons.push("O nome não coincide por completo.");
    if (days > 3) reasons.push("As datas diferem em " + days + " dias.");
    if (p.gap) reasons.push("Os valores diferem em " + euro(p.gap) + ".");
    r.reason = reasons.join(" ");
    r.status = reasons.length ? review : matched;
    r.invoices = group.map(d => invoices[d.index]);
    group.forEach(d => used[d.index] = 1);
  }
  return results;
}

const date = item => new Date(item.day * 86400000).toISOString().slice(0,10).split("-").reverse().join("/");
const partyName = d => d.nif ? d.nif + " - " + d.name : d.name;
function unpaid(results, invoices) {
  const assigned = new Set(results.flatMap(r => r.invoices));
  return invoices.filter(d => !assigned.has(d));
}

const limitText = "Pelo menos um ficheiro do e-Fatura tem 300 ou mais documentos. A lista pode estar incompleta. Os documentos assinalados como em falta podem existir no e-Fatura.";

function exportCSV(results, invoices, limited=false) {
  function cell(value) {
    if (typeof value === "number") return (value/100).toFixed(2).replace(".",",");
    let s = String(value ?? "");
    if (/^[\s\p{C}]*[=+@\-＝＋＠－]/u.test(s)) s = "'" + s;
    return '"' + s.replaceAll('"','""') + '"';
  }
  const rows = [["Data","Movimento","Valor","Estado","Motivo","Fatura","Emitente","Data de emissão","Valor da fatura",
    "Segunda fatura","Segundo emitente","Segunda data","Segundo valor"]];
  function line(m,status,reason,docs) {
    const row = [m && date(m),m?.name,m?.cents,status,reason];
    for (const d of docs) row.push(d.id,partyName(d),date(d),d.cents);
    while (row.length < rows[0].length) row.push("");
    rows.push(row);
  }
  for (const r of results) line(r.movement,r.status,r.reason,r.invoices);
  for (const d of unpaid(results,invoices)) line(null,"sem pagamento encontrado","",[d]);
  if (limited) line(null,"Nota",limitText,[]);
  return "\uFEFF" + rows.map(row => row.map(cell).join(";")).join("\r\n") + "\r\n";
}

if (typeof module !== "undefined") module.exports = {mergeInvoices,beforeDeadline,fileGrid,csvGrid,columns,detect,readRows,unpaid,exportCSV,cents, day, parseCSV, reconcile, bankExample, invoiceExample};
if (typeof document !== "undefined" && document.getElementById("bank-file")) initDemo();

function initDemo() {
  const $ = id => document.getElementById(id);

  $("limit-text").textContent = limitText;
  const statuses = [matched, review, missing, exempt];
  let bank, invoices, results, filter;
  function add(parent, tag, text = "", className = "") {
    const el = document.createElement(tag);
    el.textContent = text;
    el.className = className;
    parent.append(el);
    return el;
  }
  function display(rows, target) {
    const table = $(target);
    table.replaceChildren();
    for (const item of rows) {
      const tr = add(table, "tr");
      const cell = add(tr, "td", partyName(item));
      add(cell, "small", [date(item), item.id].filter(Boolean).join(" · "));
      add(tr, "td", euro(item.cents), "amount");
    }
    table.parentElement.parentElement.scrollTop = 0;
  }
  function load(movements, documents, source) {
    bank = movements;
    invoices = documents;
    $("source").textContent = source;
    $("bank-count").textContent = bank.length;
    $("invoice-count").textContent = invoices.length;
    display(bank, "bank");
    display(invoices, "invoices");
    $("output").hidden = true;
    $("run").disabled = false;
    $("error").textContent = "";
  }
  const keys = ["bank","invoice"];
  const data = {}, errors = {}, requests = {bank:0, invoice:0};
  function refresh() {
    $("limit").hidden = !data.invoice?.limited;
    $("preview").before($("limit"));
    $("deadline").textContent = "";
    $("output").hidden = true;
    $("announcement").textContent = "";
    $("error").textContent = keys.map(k => errors[k]).filter(Boolean).join(" ");
    $("warning").textContent = $("source").textContent = "";
    const ready = keys.every(k => data[k]?.rows.length);
    $("preview").hidden = $("run").disabled = !ready;
    if (!ready) return;
    const {bank:b,invoice:i} = data;
    if (b.last < i.first || i.last < b.first)
      $("warning").textContent = "Os períodos do extrato e das faturas não se sobrepõem. Confira as datas antes de continuar.";
    if (beforeDeadline(b.last,i.newest))
      $("deadline").textContent = "Algumas faturas podem ainda não ter sido comunicadas. O prazo para o último mês do extrato vai até " + date({day:communicationDeadline(b.last)}) + ".";
    load(b.rows,i.rows,"Os meus ficheiros");
  }

  function show(key,parts) {
    const info = $(key+"-info");
    info.replaceChildren();
    delete data[key];
    delete errors[key];
    if (parts.some(p => !p.map)) return refresh();
    const result = data[key] = key === "bank" ? parts[0].result : mergeInvoices(parts.map(p => p.result));
    const {rows,first,last,excluded} = result;
    if (key === "invoice") add(info,"small",mergeNote(result));
    const {grid,map} = parts[0];
    add(info,"small","Registos importados (" + rows.length + ")" +
      (rows.length ? " · " + date({day:first}) + " a " + date({day:last}) : ""));
    const skipped = Object.values(excluded).reduce((a,b) => a+b,0);
    add(info,"small","Linhas excluídas (" + skipped + ") " +
      Object.entries(excluded).map(([reason,n]) => reason + " (" + n + ")").join(", "));
    if (parts.length === 1 && map.start > 0) {
      const header = grid.rows[map.start-1];
      const indexes = [map.date,map.name,map.value,map.debit,map.credit].filter(i => i != null);
      add(info,"small","Colunas usadas · " + indexes.map(i => (i+1) + " " + (header[i] || "")).join(" · "));
    }
    if (key === "bank" && rows.length && rows.every(r => r.cents > 0))
      add(info,"strong","Só há entradas. Confirme se os pagamentos têm sinal negativo.");
    errors[key] = rows.length ? "" : "Não há registos válidos. Verifique as colunas.";
    refresh();
  }

  function chooser(key,parts,part) {
    const {box,grid} = part, invoices = key === "invoice";
    box.replaceChildren();
    add(box,"strong","Escolha as colunas e a primeira linha de dados.");
    const wrap = add(box,"div","","scroll");
    wrap.tabIndex = 0;
    const table = add(wrap,"table");
    const width = grid.rows.reduce((n,r) => Math.max(n,r.length),0);
    const top = add(table,"tr");
    add(top,"th","Linha");
    for (let col=0;col<width;col++) add(top,"th",String(col+1));
    grid.rows.slice(0,10).forEach((row,i) => {
      const tr = add(table,"tr");
      add(tr,"td",String(i+1));
      row.forEach(s => add(tr,"td",s));
    });
    const start = add(add(box,"label","Primeira linha de dados"),"input");
    start.type = "number";
    start.min = 1;
    start.max = grid.rows.length;
    start.value = Math.min(2,grid.rows.length);
    const fields = {date:"Data",name:"Descrição ou entidade",value:"Valor com sinal ou total",debit:"Débito",credit:"Crédito"};
    if (invoices) Object.assign(fields,{id:"Número da fatura",type:"Tipo de documento (compras)",status:"Situação"});
    const selects = {};
    for (const [field,label] of Object.entries(fields))
      selects[field] = add(add(box,"label",label),"select");
    function options() {
      const header = grid.rows[start.value-2] || [];
      for (const select of Object.values(selects)) {
        select.replaceChildren(new Option("Escolher", ""));
        for (let j=0;j<width;j++) select.add(new Option((j+1)+" · "+(header[j] || ""), j));
      }
    }
    options();
    start.onchange = options;
    add(box,"p","Indique o valor ou as duas colunas de débito e crédito." +
      (invoices ? " Para compras do e-Fatura, indique também o tipo e a situação. Sem tipo, use valores com sinal." : ""),"note");
    let reverse;
    if (!invoices) {
      const label = add(box,"label");
      reverse = add(label,"input");
      reverse.type = "checkbox";
      label.append("Inverter o sinal da coluna de valor (pagamentos positivos no ficheiro)");
    }
    const apply = add(box,"button","Aplicar colunas");
    const error = add(box,"p");
    error.setAttribute("role","alert");
    apply.onclick = () => {
      const selected = Object.entries(selects).filter(([,s]) => s.value !== "");
      const map = Object.fromEntries(selected.map(([k,s]) => [k,Number(s.value)]));
      map.start = Number(start.value)-1;
      const header = columns(grid.rows[map.start-1] || [],invoices);
      map.purchase = invoices && (map.type != null || header.type != null || normalize(grid.rows[map.start-1]?.[map.name] || "") === "emitente");
      if (!start.value || !start.checkValidity() || map.date == null || map.name == null ||
          new Set(selected.map(([,s]) => s.value)).size !== selected.length ||
          (map.value == null ? map.debit == null || map.credit == null : map.debit != null || map.credit != null) ||
          (map.purchase && (map.type == null || map.status == null))) {
        error.textContent = "Verifique os campos e use colunas distintas.";
        return;
      }
      map.reverse = map.value != null && reverse?.checked;
      map.currency = header.currency;
      map.status ??= header.status;
      map.id ??= invoices ? header.id : undefined;
      applyMap(key,parts,part,map);
    };
  }
  function applyMap(key,parts,part,map) {
    const {box,grid} = part;
    box.replaceChildren();
    part.map = map;
    part.result = readRows(grid,map,{keepCancelled:true});
    add(box,"button","Alterar colunas").onclick = () => {
      part.map = null;
      show(key,parts);
      chooser(key,parts,part);
    };
    show(key,parts);
  }
  function reset() {
    for (const key of keys) {
      requests[key]++;
      delete data[key];
      delete errors[key];
      $(key+"-file").value = "";
      $(key+"-name").textContent = key === "bank" ? "Escolher ficheiro" : "Escolher um ou mais ficheiros";
      $(key+"-info").replaceChildren();
      $(key+"-map").replaceChildren();
    }
    $("limit").hidden = true;
    $("deadline").textContent = $("warning").textContent = "";
    $("preview").hidden = false;
    load(parseCSV(bankExample), parseCSV(invoiceExample,true), "Exemplo, Lda. · Março de 2026 · Dados inventados");
  }
  async function upload(event) {
    const input = event.target, key = input.id.split("-")[0], files = [...input.files];
    const request = ++requests[key];
    delete data[key];
    delete errors[key];
    $(key+"-name").textContent = files.map(f => f.name).join(" · ") || (key === "bank" ? "Escolher ficheiro" : "Escolher um ou mais ficheiros");
    $(key+"-map").replaceChildren();
    $(key+"-info").replaceChildren();
    refresh();
    if (!files.length) return;
    try {
      const parts = await Promise.all(files.map(async file => ({name:file.name,grid:await fileGrid(file)})));
      if (request !== requests[key]) return;
      const parent = $(key+"-map");
      for (const part of parts) {
        if (parts.length > 1) add(parent,"small",part.name);
        part.box = add(parent,"div");
        const map = detect(part.grid,key === "invoice");
        if (!map) chooser(key,parts,part);
        else applyMap(key,parts,part,map);
      }
    } catch (err) {
      if (request !== requests[key]) return;
      errors[key] = (key === "bank" ? "Extrato. " : "Faturas. ") + err.message;
      refresh();
    }
  }
  for (const [key, sample] of [["bank", bankExample], ["invoice", invoiceExample]]) {
    if ($(key + "-example")) $(key + "-example").href = URL.createObjectURL(new Blob(["\uFEFF", sample], {type:"text/csv;charset=utf-8"}));
    $(key + "-file").onchange = upload;
    $(key + "-tab").onclick = () => {
      for (const id of ["bank","invoice"]) {
        $(id + "-tab").setAttribute("aria-pressed", id === key);
        $(id + "-panel").classList.toggle("inactive", id !== key);
      }
    };
  }
  $("reset").onclick = reset;
  if ($("bank-example")) reset();
  else $("reset").onclick = () => { reset(); $("run").click(); };
  $("export").onclick = () => {
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([exportCSV(results,invoices,data.invoice?.limited)], {type:"text/csv;charset=utf-8"}));
    link.download = "conciliacao.csv";
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  };
  $("fallback").hidden = true;
  $("interactive").hidden = false;
  $("run").onclick = () => {
    try { results = reconcile(bank, invoices); }
    catch (err) {
      $("error").textContent = err.message;
      $("error").focus();
      return;
    }
    filter = "";
    $("output").hidden = false;
    $("summary").after($("limit"));
    $("ledger").scrollTop = 0;
    render();
    $("summary").focus();
  };

  function render() {
    const counts = statuses.map(s => results.filter(r => r.status === s).length);
    const visible = results.filter(r => !filter || r.status === filter);
    $("summary").textContent = "Resultados (" + visible.length + " de " + results.length + ")";
    $("announcement").textContent = counts[1] + " a rever. Documentos em falta (" + counts[2] + ").";
    $("filters").replaceChildren();
    ["", ...statuses].forEach((s, i) => {
      const button = add($("filters"), "button", (s || "Todos") + " (" + (i ? counts[i-1] : results.length) + ")");
      button.setAttribute("aria-pressed", s === filter);
      button.onclick = () => {
        filter = s;
        $("ledger").scrollTop = 0;
        render();
        $("filters").children[i].focus({preventScroll:true});
      };
    });
    const tbody = $("results");
    tbody.replaceChildren();
    for (const r of visible) {
      const m = r.movement;
      const tr = add(tbody, "tr");
      add(add(tr, "td", m.name), "small", date(m));
      add(tr, "td", euro(m.cents), "amount");
      const docs = add(tr, "td");
      for (const d of r.invoices) {
        add(docs, "div", [d.id, partyName(d)].filter(Boolean).join(" · "));
        add(docs, "small", date(d) + " · " + euro(d.cents));
      }
      const state = add(tr, "td");
      add(state, "strong", r.status, "status s" + statuses.indexOf(r.status));
      if (r.status !== review) continue;
      add(state, "small", r.reason);
      for (const accept of [true,false]) {
        const action = add(state, "button", accept ? "Confirmar" : "Rejeitar");
        action.onclick = () => {
          const index = tr.sectionRowIndex;
          r.status = accept ? matched : missing;
          r.reason = accept ? "Confirmado manualmente." : "Proposta rejeitada.";
          if (!accept) r.invoices = [];
          render();
          const next = tbody.rows[index];
          (next?.querySelector("button") || $("filters").querySelector('[aria-pressed=true]')).focus({preventScroll:true});
        };
      }
    }
    $("empty").hidden = visible.length > 0;
    const remaining = unpaid(results,invoices);
    $("unpaid-count").textContent = remaining.length;
    $("none").hidden = !!remaining.length;
    $("unpaid").closest(".scroll").hidden = !remaining.length;
    display(remaining,"unpaid");
    const lines = results.filter(r => r.status === missing).map(({movement:m}) =>
      "• " + date(m) + " · " + m.name + " · " + euro(m.cents));
    $("draft").textContent = lines.length ?
      "Bom dia,\n\nPara concluirmos a conciliação bancária, podem enviar-nos os documentos relativos aos seguintes movimentos?\n\n" +
      lines.join("\n") + "\n\nAgradecemos a vossa ajuda.\n\nCom os melhores cumprimentos,\nA equipa de contabilidade" :
      "Não há documentos em falta para pedir ao cliente.";
    $("copy").disabled = $("copy-subject").disabled = !lines.length;
    $("copied").textContent = "";
    $("pending").textContent = counts[1] ? "Os movimentos a rever só entram no email se rejeitar a proposta." : "";
  }
  function copy(button, target) {
    $(button).onclick = async () => {
      try {
        await navigator.clipboard.writeText($(target).textContent);
        $("copied").textContent = "Texto copiado.";
      } catch {
        window.getSelection().selectAllChildren($(target));
        $("copied").textContent = "Copie o texto selecionado com o teclado ou o menu do dispositivo.";
      }
    };
  }
  copy("copy", "draft");
  copy("copy-subject", "subject");
}
