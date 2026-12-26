"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const {execFileSync} = require("node:child_process");
const {parseSaft,example} = require("../src/saft-worker");
const {workbook} = require("../src/book");
const {parseCSV} = require("../src/reconcile");
const {tableCSV} = require("../src/tables");
const {checkNumbers,pastedNumbers} = require("../src/nif");

test("SAF-T 1.04_01, Windows-1252, conferência e conciliação",async()=>{
  const xml = '<?xml version="1.0" encoding="Windows-1252"?>'+await example().text();
  const file = new Blob([Buffer.from(xml,"latin1")]);
  const {tables,summary,sales} = await parseSaft(file);
  assert.match(summary.company[0],/Maré/);
  assert.deepEqual(summary.counts,[["FT",[2,1]],["NC",[1,0]]]);
  assert.deepEqual(summary.rates,[[23,280,64.4]]);
  assert.equal(summary.net,280);
  assert.equal(summary.gross,344.4);
  assert.equal(summary.observations.length,2);
  assert.match(summary.observations.join(" "),/sem NIF.*Lacuna.*A\/3/);
  const csv = tableCSV([["Data","Entidade","Valor","Fatura"],...sales]);
  assert.deepEqual(parseCSV(csv,true).map(d=>d.cents),[12300,24600,-2460]);
  const book = workbook([...tables.values()]);
  execFileSync("python3",["-c",`
import sys, io, openpyxl, datetime
w = openpyxl.load_workbook(io.BytesIO(sys.stdin.buffer.read()))
assert len(w.sheetnames) == 6
assert w['Vendas']['B2'].value == datetime.datetime(2026,3,1)
assert w['Vendas']['J5'].value == 24.6
assert w['Cabeçalho']['A2'].value.startswith('Oficina Maré')
`],{input:Buffer.from(await book.arrayBuffer())});
});
test("Versões, prefixos, secções e divergências",async()=>{
  const extra = `<MasterFiles><Supplier><SupplierID>S</SupplierID></Supplier>
    <TaxTable><TaxTableEntry><TaxPercentage>23</TaxPercentage></TaxTableEntry></TaxTable>
    <GeneralLedgerAccounts><Account><AccountID>123</AccountID></Account></GeneralLedgerAccounts></MasterFiles>
    <GeneralLedgerEntries><NumberOfEntries>1</NumberOfEntries><TotalDebit>25</TotalDebit><Journal><JournalID>1</JournalID>
    <Transaction><TransactionID>T</TransactionID><Lines><DebitLine><DebitAmount>25</DebitAmount></DebitLine>
    <CreditLine><CreditAmount>25</CreditAmount></CreditLine></Lines></Transaction></Journal></GeneralLedgerEntries>
    <SourceDocuments><MovementOfGoods><StockMovement><DocumentNumber>GT A/1</DocumentNumber></StockMovement></MovementOfGoods>
    <WorkingDocuments><WorkDocument><DocumentNumber>OR A/1</DocumentNumber></WorkDocument></WorkingDocuments>
    <Payments><Payment><PaymentRefNo>RC A/1</PaymentRefNo></Payment></Payments></SourceDocuments>`;
  for (const version of ["1.01_01","1.02_01","1.03_01","1.05_01"]) {
    const xml = (await example().text()).replaceAll("1.04_01",version).replace("FT A/4","FT A/1")
      .replace(">300<",">310<").replace(">20</TotalDebit",">25</TotalDebit").replace(">4</NumberOfEntries",">2</NumberOfEntries")
      .replace("</AuditFile>",extra+"</AuditFile>").replace(/<(\/?)(\w+)/g,"<$1pt:$2").replace("xmlns=","xmlns:pt=");
    const {summary,tables} = await parseSaft(new Blob([xml]));
    for (const name of ["Contas","Impostos","Fornecedores","Movimentos de bens","Documentos de conferência","Pagamentos"])
      assert.equal(tables.get(name).rows.length,1);
    assert.equal(tables.get("Lançamentos").rows.length,2);
    for (const term of ["TotalCredit","TotalDebit","NumberOfEntries","repetido"])
      assert.ok(summary.observations.some(s=>s.includes(term)));
    assert.equal(summary.company[7],version);
  }
  await assert.rejects(parseSaft(new Blob(["<AuditFile><Header></AuditFile>"])));
});
test("NIF, formatos, repetidos e proteção do CSV",()=>{
  const list = pastedNumbers("PT 500 000 000 500000000,500000001;\tPT500000019\n123 abc");
  assert.deepEqual(list,["PT500000000","500000000","500000001","PT500000019","123","abc"]);
  const rows = checkNumbers(list);
  assert.deepEqual(rows.map(r=>r[1]),["Válido","Válido","Inválido","Inválido","Formato inválido","Formato inválido"]);
  assert.equal(rows[1][2],"Sim");
  assert.equal(checkNumbers(["500000018"])[0][1],"Válido");
  assert.equal(tableCSV([[" =2","@x",1.25]]),'\uFEFF"\' =2";"\'@x";1,25\r\n');
});
test("Leitura de 50 MiB",async t=>{
  const sample = await example().text();
  const document = sample.match(/<Invoice>.*?<\/Invoice>/s)[0];
  const parts = ["<AuditFile><SourceDocuments><SalesInvoices>"];
  const size = 50*1024*1024;
  let length = parts[0].length;
  while (length+document.length+100<size) {
    const row = document.replace("FT A/1","FT A/"+parts.length);
    length += row.length;
    parts.push(row);
  }
  const end = "</SalesInvoices></SourceDocuments></AuditFile>";
  const file = new Blob([parts.join("")," ".repeat(size-length-end.length),end]);
  const count = parts.length-1;
  parts.length = 0;
  assert.equal(file.size,size);
  const start = performance.now();
  const result = await parseSaft(file);
  t.diagnostic(count+" faturas, "+Math.round(performance.now()-start)+" ms, pico de RSS do processo com geração "+Math.round(process.resourceUsage().maxRSS/1024)+" MiB");
  assert.equal(result.sales.length,count);
  assert.equal(result.summary.observations.length,0);
});

test("FT, FS, FR, NC e ND com taxas distintas e texto XML", async()=>{
  const xml = (await example().text()).replace("Livraria Fio de Tinta","Livraria &amp; Papel")
    .replace("FT A/4","FS B/1").replaceAll("<InvoiceType>FT</InvoiceType>","")
    .replace("</SalesInvoices>",["FR","ND"].map(type=>`<Invoice><InvoiceNo>${type} B/1</InvoiceNo>
      <Line><CreditAmount>100</CreditAmount><Tax><TaxPercentage>6</TaxPercentage></Tax></Line>
      <DocumentTotals><NetTotal>100</NetTotal><GrossTotal>106</GrossTotal></DocumentTotals></Invoice>`).join("")+"</SalesInvoices>");
  const {summary,tables} = await parseSaft(new Blob([xml]));
  assert.deepEqual(summary.counts.map(([type])=>type),["FT","FS","NC","FR","ND"]);
  assert.deepEqual(summary.rates,[[23,280,64.4],[6,200,12]]);
  assert.equal(tables.get("Vendas").rows[0][5],"Livraria & Papel");
});
