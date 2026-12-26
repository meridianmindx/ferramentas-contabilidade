"use strict";

if (typeof importScripts === "function") importScripts(...["xlsx.js","tables.js","book.js"].map(f => f + self.location.search));

const entities = {amp:"&",lt:"<",gt:">",apos:"'",quot:'"'};
const unescapeXML = s => s.replace(/&(amp|lt|gt|apos|quot|#x[\da-fA-F]+|#\d+);/g,
  (_,key) => entities[key] ?? String.fromCodePoint(Number(key.slice(1).replace(/^x/,"0x"))));

// Só se conservam os campos do registo em curso. Nunca se resolvem entidades externas.
async function scan(file, close) {
  const prefix = await file.slice(0,1024).text();
  const encoding = /^\s*<\?xml\s[^?]*encoding\s*=\s*["'](?:windows-|cp)1252/i.test(prefix) ? "windows-1252" : "utf-8";
  const decoder = new TextDecoder(encoding,{fatal:true});
  const stack = [];
  let pending = "", root = false;
  const reader = file.stream().getReader();
  for (;;) {
    const {value,done} = await reader.read();
    const text = pending + decoder.decode(value,{stream:!done});
    let i = 0;
    while (i < text.length) {
      const start = text.indexOf("<",i);
      const current = stack.at(-1);
      const raw = text.slice(i,start < 0 ? text.length : start);
      if (current) { if (raw.trim() || current.text) current.text += raw; }
      else if (raw.trim()) throw Error();
      i = start < 0 ? text.length : start;
      if (start < 0) break;
      const cdata = text.startsWith("<![CDATA[",i);
      const stop = cdata ? "]]>" : text.startsWith("<!--",i) ? "-->" : text.startsWith("<?",i) ? "?>" : ">";
      const end = text.indexOf(stop,i+1);
      if (end < 0) break;
      const tag = text.slice(i+1,end);
      i = end + stop.length;
      if (cdata) current.text += tag.slice(8).replaceAll("&","&amp;");
      if (stop !== ">") continue;
      const match = /^(\/?)([\w.:-]+)(?:\s|\/|$)/.exec(tag);
      if (!match || stack.length > 128) throw Error();
      const [,closing,key] = match;
      if (!closing) {
        const name = key.split(":").pop();
        if (!stack.length) {
          if (root || name !== "AuditFile") throw Error();
          root = true;
        }
        stack.push({name,key,text:"",fields:Object.create(null)});
      }
      if (closing || tag.endsWith("/")) {
        const node = stack.pop();
        if (node.key !== key) throw Error();
        const parent = stack.at(-1);
        if (parent) {
          const data = unescapeXML(node.text.trim());
          if (data) parent.fields[node.name] = data;
          close(node.name,node.fields,parent,stack);
        }
      }
    }
    pending = text.slice(i);
    if (done) break;
  }
  if (stack.length || pending || !root) throw Error();
}

const sections = {
  SalesInvoices:["Vendas","Invoice","InvoiceNo","InvoiceDate","InvoiceType","InvoiceStatus"],
  MovementOfGoods:["Movimentos de bens","StockMovement","DocumentNumber","MovementDate","MovementType","MovementStatus"],
  WorkingDocuments:["Documentos de conferência","WorkDocument","DocumentNumber","WorkDate","WorkType","WorkStatus"],
  Payments:["Pagamentos","Payment","PaymentRefNo","TransactionDate","PaymentType","PaymentStatus"],
  GeneralLedgerEntries:["Contabilidade","Transaction"]
};
const number = x => x != null && Number.isFinite(+x) ? +x : null;
const cent = x => Math.round((number(x) || 0)*100);
const decimal = x => (x/100).toFixed(2).replace(".",",");

async function parseSaft(file) {
  if (/\.zip$/i.test(file.name)) {
    const unzip = typeof module === "undefined" ? openArchive : require("./xlsx.js").openArchive;
    const zip = unzip(await file.arrayBuffer(),256*1024*1024);
    const names = [...zip.files.keys()].filter(name => /\.xml$/i.test(name));
    if (names.length !== 1) throw Error();
    file = await zip.read(names[0],true);
  }
  const tables = new Map(), clients = new Map(), suppliers = new Map(), observations = [];
  const rates = new Map(), counts = new Map(), series = new Map();
  let net = 0, gross = 0, missing = 0, company = [], sales = [], totalIssues = 0;
  function note(text) {
    if (++totalIssues <= 100) observations.push(text);
  }
  function add(name, headers, row, dates=[]) {
    if (!tables.has(name)) tables.set(name,{name,headers:headers.split("|"),rows:[],dates});
    tables.get(name).rows.push(row);
  }
  function recordNumber(section,id) {
    if (!id) return;
    const match = /^(.*?)(\d+)$/.exec(id);
    const prefix = match ? match[1] : id;
    const key = section+" · "+prefix;
    if (!series.has(key)) series.set(key,new Set());
    const nums = series.get(key), n = match ? Number(match[2]) : null;
    if (nums.has(n)) note(section+" · Número repetido em "+id+".");
    nums.add(n);
  }
  function check(section,f) {
    const label = sections[section][0];
    for (const [key,actual] of [["NumberOfEntries",f.entries||0],["TotalDebit",f.debit||0],["TotalCredit",f.credit||0]]) {
      if (f[key] == null) continue;
      const count = key === "NumberOfEntries";
      const declared = count ? number(f[key]) : cent(f[key]);
      const show = count ? String : decimal;
      if (declared !== actual) note(label+" · "+key+" declarado "+show(declared)+", apurado "+show(actual)+".");
      add("Conferência","Secção|Campo|Declarado|Apurado",[label,key,count?declared:declared/100,count?actual:actual/100]);
    }
  }
  function documentRow(section,f,parent) {
    const [label,,idKey,dateKey,typeKey,statusKey] = sections[section];
    const id = f[idKey], type = f[typeKey] || id?.split(" ")[0] || "Sem tipo";
    const status = f[statusKey] || f.DocumentStatus;
    const cancelled = status === "A", customer = f.CustomerID || f.SupplierID;
    const [name,nif] = (f.CustomerID ? clients : suppliers).get(customer) || [];
    const sign = type === "NC" ? -1 : 1;
    recordNumber(label,id);
    const totals = [number(f.NetTotal), number(f.TaxPayable), number(f.GrossTotal)];
    add(label,"Documento|Data|Tipo|Estado|Código|Entidade|NIF|Sem imposto|Imposto|Total|ATCUD",
      [id,f[dateKey],type,cancelled?"Anulado":status,customer,name,nif,...totals,f.ATCUD],[1]);
    if (section === "SalesInvoices") {
      if (!counts.has(type)) counts.set(type,[0,0]);
      counts.get(type)[+cancelled]++;
    }
    if (cancelled) return;
    const fallback = Math.abs(cent(f.NetTotal));
    parent.debit = (parent.debit||0) + (f.hasAmounts ? f.debit||0 : sign < 0 ? fallback : 0);
    parent.credit = (parent.credit||0) + (f.hasAmounts ? f.credit||0 : sign > 0 ? fallback : 0);
    if (section !== "SalesInvoices") return;
    net += sign * fallback;
    const amount = sign * Math.abs(cent(f.GrossTotal));
    gross += amount;
    sales.push([f[dateKey], name || customer || "Consumidor final",amount/100,id]);
    for (const [rate,base,tax] of f.vat || []) {
      if (!rates.has(rate)) rates.set(rate,[0,0]);
      const sums = rates.get(rate);
      sums[0] += base;
      sums[1] += tax;
    }
  }
  await scan(file,(tag,f,parent,stack) => {
    const p = parent.fields;
    if (["DocumentStatus","DocumentTotals","Tax"].includes(tag)) Object.assign(p,f);
    if (tag === "Header") {
      company = [f.CompanyName,f.TaxRegistrationNumber,number(f.FiscalYear),f.StartDate,f.EndDate,f.ProductID,f.ProductVersion,f.AuditFileVersion,f.CurrencyCode];
      add("Cabeçalho","Empresa|NIF|Exercício|Início|Fim|Programa|Versão|SAF-T|Moeda",company,[3,4]);
    } else if (tag === "Customer" || tag === "Supplier") {
      const client = tag === "Customer", code = f[tag+"ID"], nif = f[tag+"TaxID"];
      if (code) (client ? clients : suppliers).set(code,[f.CompanyName,nif]);
      if (client && (!nif || /^0+$/.test(nif))) missing++;
      add(client?"Clientes":"Fornecedores","Código|Nome|NIF|Conta|Contacto|Telefone|Correio eletrónico",
        [code,f.CompanyName,nif,f.AccountID,f.Contact,f.Telephone,f.Email]);
    } else if (tag === "Product") {
      add("Produtos","Código|Descrição|Tipo|Grupo|Código de barras",[f.ProductCode,f.ProductDescription,f.ProductType,f.ProductGroup,f.ProductNumberCode]);
    } else if (tag === "TaxTableEntry") {
      add("Impostos","Imposto|Região|Código|Descrição|Taxa (%)|Montante|Fim",
        [f.TaxType,f.TaxCountryRegion,f.TaxCode,f.Description,number(f.TaxPercentage),number(f.TaxAmount),f.TaxExpirationDate],[6]);
    } else if (tag === "Account" || (tag === "GeneralLedger" && f.AccountID)) {
      add("Contas","Conta|Descrição|Débito inicial|Crédito inicial|Débito final|Crédito final|Taxonomia",
        [f.AccountID,f.AccountDescription,...[f.OpeningDebitBalance,f.OpeningCreditBalance,f.ClosingDebitBalance,f.ClosingCreditBalance].map(number),f.TaxonomyCode]);
    } else if (["DebitLine","CreditLine","Line"].includes(tag)) {
      const transaction = stack.find(n=>n.name==="Transaction");
      const debit = cent(f.DebitAmount), credit = cent(f.CreditAmount);
      if (transaction) {
        const t = transaction.fields, journal = stack.find(n=>n.name==="Journal")?.fields;
        add("Lançamentos","Diário|Descrição do diário|Transação|Data|Linha|Conta|Descrição|Débito|Crédito",
          [journal?.JournalID,journal?.Description,t.TransactionID,t.TransactionDate,f.RecordID,f.AccountID,f.Description||t.Description,debit/100,credit/100],[3]);
        const ledger = stack.find(n=>n.name==="GeneralLedgerEntries").fields;
        ledger.debit = (ledger.debit||0)+debit;
        ledger.credit = (ledger.credit||0)+credit;
      } else if (tag === "Line") {
        if (f.DebitAmount != null || f.CreditAmount != null) p.hasAmounts = true;
        p.debit = (p.debit||0)+debit;
        p.credit = (p.credit||0)+credit;
        const rate = number(f.TaxPercentage);
        if (parent.name === "Invoice" && rate != null && (!f.TaxType || f.TaxType === "IVA")) {
          const base = credit-debit;
          (p.vat ||= []).push([rate,base,Math.sign(base)*Math.round(Math.abs(base)*rate/100)]);
        }
        const section = stack.at(-2)?.name;
        if (Object.hasOwn(sections,section)) add("Linhas de documentos","Secção|Documento|Linha|Produto|Descrição|Quantidade|Preço unitário|Débito|Crédito|IVA (%)",
          [sections[section][0],p[sections[section][2]],number(f.LineNumber),f.ProductCode,f.Description||f.ProductDescription,number(f.Quantity),number(f.UnitPrice),number(f.DebitAmount),number(f.CreditAmount),f.TaxType && f.TaxType!=="IVA"?null:rate]);
      }
    } else if (tag === "Transaction" && parent.name === "Journal") {
      const ledger = stack.at(-2).fields;
      ledger.entries = (ledger.entries||0)+1;
    } else if (Object.hasOwn(sections,parent.name) && sections[parent.name][1] === tag) {
      p.entries = (p.entries||0)+1;
      documentRow(parent.name,f,p);
    } else if (Object.hasOwn(sections,tag)) check(tag,f);
  });
  if (!tables.size) throw Error();
  for (const [key,nums] of series) {
    const sorted = [...nums].sort((a,b)=>a-b);
    for (let i=1; i<sorted.length; i++) {
      const a = sorted[i-1]+1, b = sorted[i]-1;
      if (a<=b) note("Lacuna na numeração de "+key+a+(a===b?"":" a "+b)+".");
    }
  }
  if (missing) observations.unshift("Clientes sem NIF indicado no ficheiro ("+missing+").");
  if (totalIssues>100) observations.push("Mostram-se as primeiras 100 de "+totalIssues+" ocorrências.");
  const summary = {company,net:net/100,gross:gross/100,counts:[...counts],rates:[...rates].map(([r,[b,t]])=>[r,b/100,t/100]),observations};
  return {tables,summary,sales};
}

if (typeof module !== "undefined") module.exports = {parseSaft,example};

function example() {
  const invoices = [["FT",1,"N",100],["FT",2,"A",50],["FT",4,"N",200],["NC",1,"N",20]];
  return new Blob([`<AuditFile xmlns="urn:OECD:StandardAuditFile-Tax:PT_1.04_01">
    <Header><AuditFileVersion>1.04_01</AuditFileVersion><CompanyName>Oficina Maré de Papel (exemplo)</CompanyName>
    <TaxRegistrationNumber>500000000</TaxRegistrationNumber><FiscalYear>2026</FiscalYear>
    <StartDate>2026-03-01</StartDate><EndDate>2026-03-31</EndDate><CurrencyCode>EUR</CurrencyCode>
    <ProductID>Contas de Papel</ProductID><ProductVersion>1</ProductVersion></Header>
    <MasterFiles><Customer><CustomerID>C1</CustomerID><CompanyName>Livraria Fio de Tinta</CompanyName></Customer>
    <Product><ProductCode>P1</ProductCode><ProductDescription>Caderno</ProductDescription></Product></MasterFiles>
    <SourceDocuments><SalesInvoices><NumberOfEntries>4</NumberOfEntries><TotalDebit>20</TotalDebit><TotalCredit>300</TotalCredit>
    ${invoices.map(([type,n,status,value],i)=>{
      const side = type==="NC"?"DebitAmount":"CreditAmount";
      return `<Invoice><InvoiceNo>${type} A/${n}</InvoiceNo><DocumentStatus><InvoiceStatus>${status}</InvoiceStatus></DocumentStatus>
      <InvoiceDate>2026-03-0${i+1}</InvoiceDate><InvoiceType>${type}</InvoiceType><CustomerID>C1</CustomerID>
      <Line><LineNumber>1</LineNumber><ProductCode>P1</ProductCode><Quantity>${value/10}</Quantity><UnitPrice>10</UnitPrice>
      <${side}>${value}</${side}><Tax><TaxType>IVA</TaxType><TaxPercentage>23</TaxPercentage></Tax></Line>
      <DocumentTotals><NetTotal>${value}</NetTotal><TaxPayable>${value*23/100}</TaxPayable><GrossTotal>${value*123/100}</GrossTotal></DocumentTotals></Invoice>`;
    }).join("")}</SalesInvoices></SourceDocuments></AuditFile>`]);
}

if (typeof self !== "undefined") {
  let data, generation = 0;
  self.onmessage = async ({data:{action,file,key,query,page,id}}) => {
    try {
      if (action === "open") {
        generation = id;
        data = null;
        const result = await parseSaft(file || example());
        if (id !== generation) return;
        data = result;
        const list = [...data.tables.values()].map(t=>[t.name,t.rows.length]);
        self.postMessage({id,summary:data.summary,list,sales:data.sales.length});
      } else if (action === "view") {
        const {headers,rows} = data.tables.get(key);
        const normalize = s => s.normalize("NFD").replace(/\p{M}/gu,"").toLowerCase();
        const term = normalize(query.trim()).replace(/(\d)\.(?=\d)/g,"$1,");
        const found = term ? rows.filter(row=>normalize(row.join(" ")).replace(/(\d)\.(?=\d)/g,"$1,").includes(term)) : rows;
        self.postMessage({id,headers,rows:found.slice(page*50,page*50+50),count:found.length,page,key,query});
      } else if (action === "book") {
        self.postMessage({id,blob:workbook([...data.tables.values()]),name:"saft.xlsx"});
      } else {
        const bank = action === "bank";
        const {headers,rows} = bank ? {headers:["Data","Entidade","Valor","Fatura"],rows:data.sales} : data.tables.get(key);
        const blob = new Blob([tableCSV([headers,...rows])],{type:"text/csv;charset=utf-8"});
        self.postMessage({id,blob,name:bank?"vendas.csv":key+".csv"});
      }
    } catch {
      self.postMessage({id,error:action==="open"?"Não foi possível abrir o SAF-T. Verifique o XML, a codificação e se o ZIP contém um único XML.":"Não foi possível concluir a operação. Experimente descarregar uma tabela em CSV."});
    }
  };
}
