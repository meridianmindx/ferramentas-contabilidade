"use strict";

function purchaseTables(items) {
  const suppliers = new Map();
  const euros = value => value === "" ? "" : value/100;
  const rows = items.map(d => {
    const key = d.nif || d.name.trim().toLowerCase();
    if (!suppliers.has(key)) suppliers.set(key,[d.nif,d.name,0]);
    if (!d.cancelled) suppliers.get(key)[2] -= d.cents;
    return [d.nif,d.name,d.id,d.type,new Date(d.day*86400000).toISOString().slice(0,10),
      -d.cents/100,euros(d.vat),euros(d.base),d.status,d.sector,d.seller,d.buyer];
  });
  return [
    {name:"Compras",headers:["NIF","Fornecedor","Nº Fatura / ATCUD","Tipo","Data de emissão","Total","IVA",
      "Base tributável","Situação","Setor","Comunicação emitente","Comunicação adquirente"],dates:[4],rows},
    {name:"Fornecedores",headers:["NIF","Fornecedor","Total sem anulados"],
      rows:[...suppliers.values()].map(([nif,name,total]) => [nif,name,euros(total)])}
  ];
}

function initCleaner() {
  const $ = id => document.getElementById(id);
  let request = 0;
  async function clean(files) {
    const current = ++request;
    $("output").hidden = $("limit").hidden = true;
    $("error").textContent = $("source").textContent = "";
    $("book").onclick = $("csv").onclick = null;
    if (!files.length) return;
    try {
      const parts = [];
      for (const file of files) {
        if (!/\.csv$/i.test(file.name)) throw Error("Escolha apenas ficheiros CSV do e-Fatura.");
        const grid = await fileGrid(file);
        if (current !== request) return;
        const map = detect(grid,true);
        if (!map?.purchase) throw Error("Verifique o cabeçalho do CSV do e-Fatura em " + file.name + ".");
        parts.push(readRows(grid,map,{keepCancelled:true,clean:true}));
      }
      const result = mergeInvoices(parts,true);
      $("limit").hidden = !result.limited;
      const skipped = Object.entries(result.excluded).map(([reason,n]) => reason+" ("+n+")");
      if (!result.rows.length) throw Error("Não há documentos válidos. Verifique os ficheiros.");
      const tables = purchaseTables(result.rows);
      $("source").textContent = "Ficheiros ("+files.length+"). " + mergeNote(result) +
        (skipped.length ? " Linhas excluídas · " + skipped.join(", ") + "." : "");
      $("summary").textContent = "Documentos ("+result.rows.length+") · Anulados ("+
        result.rows.filter(d => d.cancelled).length+")";
      $("book").onclick = () => {
        try { downloadTable(workbook(tables),"compras.xlsx"); }
        catch { $("error").textContent = "Não foi possível criar o Excel. Experimente com menos ficheiros."; }
      };
      $("csv").onclick = () => {
        const csv = tableCSV([tables[0].headers,...tables[0].rows]);
        downloadTable(new Blob([csv],{type:"text/csv;charset=utf-8"}),"compras.csv");
      };
      $("output").hidden = false;
      $("summary").focus();
    } catch (err) {
      if (current !== request) return;
      $("error").textContent = err.message;
      $("error").focus();
    }
  }
  $("file").onchange = event => clean([...event.target.files]);
  const drop = $("drop");
  drop.ondragover = event => { event.preventDefault(); drop.classList.add("over"); };
  drop.ondragleave = () => drop.classList.remove("over");
  drop.ondrop = event => {
    event.preventDefault();
    drop.classList.remove("over");
    $("file").value = "";
    clean([...event.dataTransfer.files]);
  };
  $("fallback").hidden = true;
  $("interactive").hidden = false;
}
if (typeof module !== "undefined") module.exports = {purchaseTables};
if (typeof document !== "undefined") initCleaner();
