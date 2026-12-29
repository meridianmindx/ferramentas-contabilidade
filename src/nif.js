"use strict";

function pastedNumbers(text) {
  const list = [];
  for (const group of text.split(/[,;\t\r\n]+/)) {
    let pending = "";
    for (const token of group.trim().split(/\s+/)) {
      if (!token) continue;
      if (pending && (/^pt/i.test(token) || !/^\d+$/.test(token) || pending.replace(/^pt/i,"").length+token.length>9)) {
        list.push(pending);
        pending = "";
      }
      pending += token;
      if (!/^(?:pt)?\d{0,8}$/i.test(pending)) {
        list.push(pending);
        pending = "";
      }
    }
    if (pending) list.push(pending);
  }
  return list;
}

function checkNumbers(values) {
  const seen = new Map();
  const numbers = values.map(v=>v.trim().replace(/\s/g,"").replace(/^pt(?=\d)/i,"")).filter(Boolean);
  for (const n of numbers) seen.set(n,(seen.get(n)||0)+1);
  return numbers.map(n=>{
    const digits = /^\d{9}$/.test(n);
    let valid = false;
    if (digits) {
      let sum = 0;
      for (let i=0; i<8; i++) sum += Number(n[i])*(9-i);
      const remainder = sum%11;
      valid = Number(n[8]) === (remainder<2 ? 0 : 11-remainder);
    }
    return [n,valid?"Válido":digits?"Inválido":"Formato inválido",seen.get(n)>1?"Sim":"Não"];
  });
}

if (typeof module !== "undefined") module.exports = {checkNumbers,pastedNumbers};
if (typeof document !== "undefined" && document.getElementById("numbers")) {
  const el = id=>document.getElementById(id);
  const headers = ["NIF","Dígito de controlo","Repetido"];
  let grid = [], results = [], page = 0, version = 0;
  function reset() {
    version++;
    el("output").hidden = true;
    el("error").textContent = "";
    el("source").textContent = "";
  }
  function fail(message) {
    el("error").textContent = message;
    el("error").focus();
  }
  function render() {
    const rows = results.slice(page*100,page*100+100);
    showTable(el("table"),headers,rows);
    for (const row of el("table").tBodies[0].rows) {
      const cell = row.cells[1];
      const badge = document.createElement("strong");
      badge.className = "status "+(cell.textContent==="Válido"?"s0":"s2");
      badge.textContent = cell.textContent;
      cell.replaceChildren(badge);
    }
    el("prev").disabled = !page;
    el("next").disabled = (page+1)*100>=results.length;
    el("count").textContent = (page*100+1)+"–"+(page*100+rows.length)+" de "+results.length;
  }
  function clearFile() {
    el("file").value = "";
    el("filename").textContent = "Escolher ficheiro";
    el("mapping").hidden = true;
    grid = [];
  }
  el("numbers").oninput = ()=>{reset();clearFile();};
  el("column").onchange = el("skip").onchange = reset;
  el("file").onchange = async e=>{
    const file = e.target.files[0];
    if (!file) return;
    reset();
    const id = version;
    clearFile();
    el("numbers").value = "";
    el("source").textContent = "A ler o ficheiro…";
    try {
      const data = await file.arrayBuffer();
      let rows;
      if (/\.xlsx$/i.test(file.name)) rows = (await readWorkbook(data)).rows;
      else {
        let text;
        try { text = new TextDecoder("utf-8",{fatal:true}).decode(data); }
        catch { text = new TextDecoder("windows-1252").decode(data); }
        const line = text.trimStart().split(/[\r\n]/,1)[0].replace(/"(?:""|[^"])*"/g,"");
        rows = splitCSV(text,[";","\t",","].sort((a,b)=>line.split(b).length-line.split(a).length)[0]);
      }
      if (id !== version) return;
      if (!rows.length) throw Error();
      grid = rows;
      const first = rows[0], width = rows.reduce((n,row)=>Math.max(n,row.length),0);
      const index = first.findIndex(s=>/\b(nif|nipc|contribuinte)\b/i.test(s));
      const column = el("column");
      column.replaceChildren();
      for (let i=0; i<width; i++) column.add(new Option((i+1)+" · "+(first[i]||"—").slice(0,70),i));
      column.selectedIndex = Math.max(0,index);
      el("skip").checked = index>=0;
      el("mapping").hidden = false;
      el("filename").textContent = file.name;
      el("source").textContent = "";
      column.focus();
    } catch {
      if (id !== version) return;
      clearFile();
      el("source").textContent = "";
      fail("Não foi possível ler o ficheiro. Escolha um CSV ou um livro .xlsx com dados.");
    }
  };
  el("run").onclick = ()=>{
    if (el("source").textContent) return;
    reset();
    const values = grid.length ? grid.slice(+el("skip").checked).map(row=>row[el("column").value]||"") : pastedNumbers(el("numbers").value);
    results = checkNumbers(values);
    if (!results.length) return fail("Cole pelo menos um NIF ou escolha uma coluna com dados.");
    page = 0;
    render();
    const valid = results.filter(row=>row[1]==="Válido").length;
    const repeated = new Set(results.filter(row=>row[2]==="Sim").map(row=>row[0])).size;
    el("summary").textContent = "Válidos ("+valid+") · Inválidos ("+(results.length-valid)+")";
    el("duplicates").textContent = "Números distintos que se repetem ("+repeated+").";
    el("output").hidden = false;
    el("summary").focus();
  };
  el("prev").onclick = ()=>{page--;render();};
  el("next").onclick = ()=>{page++;render();};
  el("csv").onclick = ()=>downloadTable(new Blob([tableCSV([headers,...results])],{type:"text/csv;charset=utf-8"}),"nif.csv");
  el("fallback").hidden = true;
  el("interactive").hidden = false;
}
