"use strict";

const stockFields = ["ProductCategory","ProductCode","ProductDescription","ProductNumberCode",
  "ClosingStockQuantity","UnitOfMeasure","ClosingStockValue"];
const labels = ["Categoria","Código","Descrição","EAN","Quantidade","Unidade","Valor total"];
const aliases = [
  ["categoria","tipo","tipodeartigo"],
  ["codigo","referencia","artigo","codigodoartigo","codigoartigo","codartigo","codigodoproduto","codigoproduto","codproduto","cod","ref","sku"],
  ["descricao","designacao","descricaodoartigo","descricaoartigo","nome","desc"],
  ["ean","codigodebarras","codigobarras","coddebarras","codbarras","codbarra","codigoean","ean13","gtin"],
  ["quantidade","qtd","stock","qtde","quant","existencias","existencia","quantidadefinal","stockfinal","stockatual"],
  ["unidade","un","unidadedemedida","unidademedida","unid","um"],["valortotal","valor","valorstock","valordostock","valorfinal"]
];
const issueHeaders = ["Linha","Tipo","Campo","O que fazer","Original"];
const node = typeof module !== "undefined";
const fieldsFor = version => stockFields.slice(0,version==="2_01" ? 7 : 6);

function mapColumns(headers) {
  const keys = headers.map(s=>s.normalize("NFD").toLowerCase().replace(/[^a-z0-9]/g,""));
  return stockFields.map((name,i)=>{
    for (const key of [name.toLowerCase(),...aliases[i]]) {
      const col = keys.indexOf(key);
      if (col>=0) return col;
    }
    return -1;
  });
}

async function readInventory(file) {
  const lines = [], numeric = [];
  let rows = [], headers, version, meta;
  if (/\.xml$/i.test(file.name)) {
    const read = node ? require("./xml").scan : scan;
    await read(file,(tag,f,parent,stack,line)=>{
      if (stack.length!==1) return;
      if (tag==="StockHeader") {
        version = f.FileVersion?.trim();
        if (!["1_02","2_01"].includes(version)) throw Error();
        headers = fieldsFor(version);
        meta = {nif:f.TaxRegistrationNumber?.trim(),year:f.FiscalYear?.trim(),date:f.EndDate?.trim()};
      } else if (tag==="Stock") {
        rows.push(headers.map(key=>f[key] || ""));
        lines.push(line);
      }
    },"StockFile",true);
  } else {
    const data = await file.arrayBuffer();
    if (/\.xlsx$/i.test(file.name)) {
      const read = node ? require("./xlsx") : readWorkbook;
      rows = (await read(data,lines,numeric)).rows;
      numeric.shift();
    } else {
      if (!/\.(csv|txt)$/i.test(file.name)) throw Error();
      let text;
      try { text = new TextDecoder("utf-8",{fatal:true}).decode(data); }
      catch {
        text = new TextDecoder("windows-1252").decode(data)
          .replace(/[\x80-\x9f]/g,c=>cpSpecial[c.charCodeAt(0)-128]);
      }
      const first = text.trimStart().split(/[\r\n]/,1)[0].replace(/"(?:""|[^"])*"/g,"");
      const sep = [";","\t",","].sort((a,b)=>first.split(b).length-first.split(a).length)[0];
      const split = node ? require("./xlsx").splitCSV : splitCSV;
      rows = split(text,sep,lines);
    }
    headers = rows.shift();
    lines.shift();
    if (headers?.includes("ClosingStockValue")) version = "2_01";
    else if (headers?.includes("ClosingStockQuantity")) version = "1_02";
  }
  if (!headers || !rows.length) throw Error();
  const width = rows.reduce((n,r)=>Math.max(n,r.length),headers.length);
  while (headers.length<width) headers.push("");
  return {headers,rows,lines,meta,version,numeric,map:mapColumns(headers)};
}

// Keep decimal digits, including trailing zeros, for both AT formats.
function stockNumber(s, native=false) {
  let value = s.replace(/^\+/,""), ambiguous = false;
  // Excel stores very small or large numbers as 1E-3.
  if (native && /^\d+(?:\.\d+)?E[+-]?\d+$/i.test(value))
    value = Number(value).toLocaleString("en",{useGrouping:false,maximumFractionDigits:20});
  if (!native && /^[1-9]\d{0,2}\.\d{3}$/.test(value)) {
    ambiguous = true;
    value = value.replace(".","");
  } else if (/^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(value) && (value.includes(",") || value.split(".").length>2))
    value = value.replaceAll(".","");
  else if (/^\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:[.,]\d+)?$/.test(value))
    value = value.replace(/\s/g,"");
  else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(value)) value = value.replaceAll(",","");
  if (!/^\d+(?:[.,]\d+)?$/.test(value)) return null;
  return {value:value.replace(".",","),ambiguous};
}

// Some Node builds decode bytes 80–9F as Latin-1 controls.
const cpSpecial = "€�‚ƒ„…†‡ˆ‰Š‹Œ�Ž��‘’“”•–—˜™š›œ�žŸ";
const cp = new Map();
for (let i=0;i<256;i++) {
  const c = i>=128 && i<160 ? cpSpecial[i-128] : String.fromCharCode(i);
  if (c!=="�") cp.set(c,i);
}

function checkInventory(grid, {version=grid.version || "1_02",map=grid.map,category="",drop=true}={}) {
  const rows = [], issues = [], seen = new Map(), fields = fieldsFor(version);
  const categories = version==="2_01" ? "MPASTB" : "MPAST";
  let errors = 0, dropped = 0, total = 0n, scale = 2;
  if (map[3]<0) issues.push(["Todas","Aviso",labels[3],
    "Não escolheu uma coluna de EAN. Usámos o código do artigo em todas as linhas.",""]);
  for (let i=0;i<grid.rows.length;i++) {
    const line = grid.lines[i], source = grid.rows[i], before = issues.length;
    let bad = false;
    function note(j,type,message) {
      if (type==="Erro") bad = true;
      issues.push([line,type,labels[j],message,source[map[j]] ?? ""]);
    }
    const row = fields.map((_,j)=>{
      const original = j===0 && map[j]<0 ? category : source[map[j]] ?? "";
      const value = original.trim();
      if (value!==original) note(j,"Correção","Retirámos os espaços no início ou no fim.");
      return value;
    });
    const upper = row[0].toUpperCase();
    if (upper!==row[0] && upper.length===1 && categories.includes(upper)) {
      row[0] = upper;
      note(0,"Correção","Passámos a letra a maiúscula.");
    }
    if (row[0].length!==1 || !categories.includes(row[0]))
      note(0,"Erro","Escolha uma das categorias "+[...categories].join(", ")+".");
    if (!row[3] && row[1]) {
      row[3] = row[1];
      if (map[3]>=0) note(3,"Correção","Usámos o código do artigo como EAN.");
    }
    for (const j of [1,2,3,5]) {
      const limit = j===2 ? 200 : j===5 ? 20 : 60;
      if (!row[j] && j!==3) note(j,"Erro","Preencha este campo.");
      if ([...row[j]].length>limit) note(j,"Erro","Use até "+limit+" caracteres.");
      if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(row[j]))
        note(j,"Erro","Retire os caracteres inválidos para XML.");
      const missing = [...new Set([...row[j]].filter(c=>!cp.has(c)))];
      if (missing.length) note(j,"Aviso","No CSV, «"+missing.join(" ")+"» passa a «?». Use XML para manter o texto.");
    }
    for (let j=4;j<fields.length;j+=2) {
      const native = !!grid.meta || !!grid.numeric[i]?.includes(map[j]);
      const n = stockNumber(row[j],native);
      if (!n) {
        note(j,"Erro",j===6 ? "Indique o total da linha, igual ou superior a zero." : "Indique um número igual ou superior a zero.");
        continue;
      }
      if (n.ambiguous) note(j,"Aviso","Lemos "+row[j]+" como "+n.value+". Confirme os milhares.");
      if (n.value!==row[j] && !native) note(j,"Correção","Normalizámos o número para "+n.value+".");
      row[j] = n.value;
    }
    if (row[1]) {
      if (seen.has(row[1])) note(1,"Aviso","Código repetido. Confira a linha "+seen.get(row[1])+".");
      else seen.set(row[1],line);
    }
    if (/^0+(,0+)?$/.test(row[4])) {
      if (drop) {
        // Nothing else on a row that leaves the file needs fixing.
        issues.length = before;
        if (seen.get(row[1])===line) seen.delete(row[1]);
        note(4,"Aviso","Artigo sem stock. Excluímos a linha.");
        dropped++;
        continue;
      }
      note(4,"Aviso","Retire o artigo sem stock.");
    }
    if (bad) { errors++; continue; }
    rows.push(row);
    if (version==="2_01") {
      const [whole,part=""] = row[6].split(",");
      if (part.length>scale) {
        total *= 10n ** BigInt(part.length-scale);
        scale = part.length;
      }
      total += BigInt(whole+part.padEnd(scale,"0"));
    }
  }
  // The page shows the first 200, so what blocks the download comes first.
  const order = ["Erro","Aviso","Correção"];
  issues.sort((a,b)=>order.indexOf(a[1])-order.indexOf(b[1]));
  const digits = String(total).padStart(scale+1,"0");
  const value = version==="2_01" && !errors ? digits.slice(0,-scale)+","+digits.slice(-scale) : "";
  return {rows,issues,version,errors,dropped,value,count:grid.rows.length};
}

function stockCSV({rows,version,errors}) {
  if (errors || !rows.length) throw Error();
  const quote = s => /[;"\r\n]/.test(s) ? '"'+s.replaceAll('"','""')+'"' : s;
  const text = fieldsFor(version).join(";")+"\r\n"+rows.map(r=>r.map(quote).join(";")+"\r\n").join("");
  const bytes = new Uint8Array(text.length);
  let i = 0;
  for (const c of text) bytes[i++] = cp.get(c) ?? 63;
  return bytes.subarray(0,i);
}

function headerError({nif="",year="",date=""}) {
  const check = node ? require("./nif").checkNumbers : checkNumbers;
  if (!/^[1-9]\d{8}$/.test(nif) || check([nif])[0][1]!=="Válido") return "Indique um NIF válido com nove algarismos.";
  if (!/^[2-9]\d{3}$/.test(year)) return "Indique o ano entre 2000 e 9999.";
  if (!/^[2-9]\d{3}-\d\d-\d\d$/.test(date) || !Number.isFinite(Date.parse(date)) ||
      new Date(date).toISOString().slice(0,10)!==date) return "Indique uma data de fim válida.";
  return "";
}

function stockXML({rows,version,errors},meta) {
  if (errors || !rows.length || headerError(meta)) throw Error();
  const fields = fieldsFor(version);
  const tag = (key,s)=>"        <ns:"+key+">"+s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;")+"</ns:"+key+">";
  const lines = ['<?xml version="1.0" encoding="UTF-8"?>',
    '<ns:StockFile xmlns:doc="urn:schemas-basda-org:schema-extensions:documentation"',
    '    xmlns:ns="urn:StockFile:PT_'+version+'"',
    '    xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    "    <ns:StockHeader>",tag("FileVersion",version),tag("TaxRegistrationNumber",meta.nif),
    tag("FiscalYear",meta.year),tag("EndDate",meta.date),tag("NoStock","false"),"    </ns:StockHeader>"];
  for (const row of rows) {
    lines.push("    <ns:Stock>");
    fields.forEach((key,j)=>lines.push(tag(key,j===4 || j===6 ? row[j].replace(",",".") : row[j])));
    lines.push("    </ns:Stock>");
  }
  return lines.join("\r\n")+"\r\n</ns:StockFile>\r\n";
}

function problemCSV(issues) {
  const write = node ? require("./tables").tableCSV : tableCSV;
  return write([issueHeaders,...issues]);
}

if (node) module.exports = {readInventory,mapColumns,stockNumber,checkInventory,stockCSV,stockXML,headerError,problemCSV};

function inventoryWorker() {
  importScripts(...["xlsx","xml","tables","nif"].map(name=>name+".js"+self.location.search));
  let grid, result, generation;
  self.onmessage = async ({data:{action,id,file,options,meta}})=>{
    try {
      if (action==="open") {
        generation = id;
        grid = result = null;
        const data = await readInventory(file);
        if (id!==generation) return;
        grid = data;
        const {headers,map,version,meta} = grid;
        self.postMessage({id,headers,map,version,meta});
      } else if (action==="check") {
        result = checkInventory(grid,options);
        const {count,errors,dropped,value,issues} = result;
        self.postMessage({id,count,errors,dropped,value,issues:issues.slice(0,200),more:Math.max(0,issues.length-200)});
      } else {
        const content = action==="xml" ? stockXML(result,meta) :
          action==="csv" ? stockCSV(result) : problemCSV(result.issues);
        const name = action==="report" ? "problemas.csv" : "inventario-"+result.version+"."+action;
        self.postMessage({id,name,blob:new Blob([content],{type:action==="xml" ? "application/xml" : "text/csv"})});
      }
    } catch {
      self.postMessage({id,error:action==="open" ? "Não foi possível ler o ficheiro. Verifique o formato, o cabeçalho e as linhas de dados." :
        "Não foi possível concluir a operação. Verifique os dados."});
    }
  };
}

function initInventory() {
  const el = id=>document.getElementById(id);
  const worker = new Worker(document.currentScript.src);
  let id = 0;
  const version = ()=>el("version").value;
  const meta = ()=>({nif:el("nif").value.trim(),year:el("year").value,date:el("date").value});
  const columns = labels.map((label,j)=>{
    const select = document.createElement("select"), field = document.createElement("label");
    field.append(label,select);
    el("columns").append(field);
    return select;
  });
  function check() {
    if (el("mapping").hidden) return;
    columns[6].parentElement.hidden = version()!=="2_01";
    el("single").hidden = columns[0].value!=="-1";
    el("category").lastElementChild.disabled = version()!=="2_01";
    el("output").hidden = true;
    el("source").textContent = "A verificar…";
    const options = {version:version(),map:columns.map(s=>+s.value),category:el("category").value,drop:el("drop").checked};
    worker.postMessage({id:++id,action:"check",options});
  }
  function validateHeader() {
    const error = headerError(meta());
    el("xml-error").textContent = error;
    el("xml").disabled = !!error || el("csv").disabled;
  }
  el("metadata").oninput = validateHeader;
  el("mapping").onchange = el("version").onchange = check;
  el("file").onchange = e=>{
    const file = e.target.files[0];
    if (!file) return;
    e.target.value = "";
    el("filename").textContent = file.name;
    el("mapping").hidden = el("output").hidden = true;
    el("error").textContent = "";
    el("source").textContent = "A ler o ficheiro…";
    worker.postMessage({id:++id,action:"open",file});
  };
  worker.onmessage = ({data})=>{
    if (data.id!==id) return;
    el("source").textContent = "";
    if (data.error) {
      el("error").textContent = data.error;
      el("error").focus();
    } else if (data.headers) {
      if (data.version) el("version").value = data.version;
      const header = data.meta || {nif:"",year:"2026",date:"2026-12-31"};
      for (const key of ["nif","year","date"]) el(key).value = header[key] || "";
      columns.forEach((s,j)=>{
        s.replaceChildren(new Option("Sem coluna",-1));
        data.headers.forEach((h,i)=>s.add(new Option((i+1)+" · "+h.slice(0,70),i)));
        s.value = data.map[j];
      });
      el("category").value = "";
      el("mapping").hidden = false;
      check();
    } else if (data.blob) downloadTable(data.blob,data.name);
    else {
      const {count,errors,dropped,value,issues,more} = data;
      el("summary").textContent = "Linhas ("+count+") · Com erros ("+errors+") · Excluídas por falta de stock ("+dropped+")";
      el("total").textContent = value ? "Valor total · "+value+" €" : "";
      el("reason").textContent = errors ? "Corrija as colunas ou altere o ficheiro e volte a abri-lo." :
        count===dropped ? "Não há linhas para enviar." : "";
      el("csv").disabled = !!errors || count===dropped;
      validateHeader();
      el("problems").hidden = !issues.length;
      el("more").textContent = more ? "Mais "+more+" ocorrências no relatório." : "";
      showTable(el("table"),issueHeaders,issues);
      el("output").hidden = false;
    }
  };
  for (const action of ["csv","xml","report"])
    el(action).onclick = ()=>worker.postMessage({id,action,meta:meta()});
  el("template").onclick = ()=>{
    const headers = fieldsFor(version());
    const example = ["M","EX01","EXEMPLO (apague esta linha)","EX01",2,"Un",10];
    downloadTable(workbook([{name:"Inventário",headers,rows:[example.slice(0,headers.length)]}]),"modelo-"+version()+".xlsx");
  };
  el("fallback").hidden = true;
  el("interactive").hidden = false;
}

if (!node) {
  if (typeof document==="undefined") inventoryWorker();
  else initInventory();
}
