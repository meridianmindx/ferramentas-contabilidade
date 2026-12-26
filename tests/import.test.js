const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const {execFileSync} = require("node:child_process");
const {fileGrid, csvGrid, detect, readRows, parseCSV, day, cents, reconcile, unpaid, exportCSV} = require("../src/reconcile.js");
const dir = fs.mkdtempSync(require("node:os").tmpdir()+"/hk-");
test.after(() => fs.rmSync(dir,{recursive:true}));
execFileSync("python3",[__dirname+"/fixtures.py",dir]);

for (const ext of ["-utf-8-sig.csv","-cp1252.csv",".xlsx"]) {
  test("statement and e-Fatura " + ext, async () => {
    async function load(name, invoice) {
      const grid = await fileGrid(new File([fs.readFileSync(dir+"/"+name+ext)],name+ext));
      return readRows(grid,detect(grid,invoice));
    }
    const bank = await load("bank",false), docs = await load("invoice",true);
    assert.deepEqual(bank.rows.map(d => d.cents),[-123456,-2000,4000,-9700]);
    assert.deepEqual(docs.rows.map(d => d.cents),[-123456,-2000,-3000,4000]);
    assert.equal(docs.excluded["documentos anulados"],1);
    assert.equal(bank.excluded["totais ou saldos"],1);
    assert.equal(bank.first,day("02/03/2026"));
    assert.equal(docs.last,bank.first);
    assert.equal(docs.rows[0].name,"Café & Luz");
    const results = reconcile(bank.rows,docs.rows);
    assert.deepEqual(results.map(r=>r.status),["conciliado","a rever","conciliado","falta documento"]);
    assert.equal(unpaid(results,docs.rows)[0].id,"FT 2");
    const csv = exportCSV(results,docs.rows);
    assert.ok(csv.startsWith('\uFEFF"Data";'));
    assert.match(csv, /;-1234,56;/);
    assert.match(csv, /"'=2\+3"/);
    assert.match(csv, /sem pagamento encontrado/);
  });
}
test("column order, punctuation, signed values and common layouts", () => {
  for (const [header,row] of [
    ["Data Mov.; Data Valor; Descrição; Valor; Saldo Contabilístico","02/03/2026;03/03/2026;Loja;10,00-;34"],
    ["Data mov.;Data valor;Origem;Descrição;Movimento;Estorno;Saldo contabilístico","02/03/2026;;PT;Loja;(10,00);;34"],
    ["Data; Data; Descrição do movimento; Moeda; Valor; Saldo","02/03/2026;03/03/2026;Loja;EUR;-10;34"],
    ["Credito;Debito;Descricao;DATA",";-10;Loja;02/03/2026"]
  ]) for (const sep of [";","\t",","]) {
    const text = "Preambulo\n"+(header+"\n"+row.replace("10,00","10.00")).replaceAll(";",sep);
    assert.deepEqual(parseCSV(text)[0],{day:day("02/03/2026"),name:"Loja",cents:-1000,id:undefined});
  }
  const doc = parseCSV("Situacao;Tipo;Data   Emissao;Total;Nº Fatura / ATCUD;Emitente\nRegistado;Fatura;2026-01-01;1,234.56 €;FT1;123456789 - Loja",true)[0];
  assert.equal(doc.cents,-123456);
  assert.equal(doc.nif,"123456789");
  assert.throws(()=>cents("1,234"));
});
test("ambiguous columns, manual mapping, legacy files and formula injection", async () => {
  const grid = csvGrid("Data;Descrição;Valor;Valor\n2026-02-02;@X;-1;2");
  assert.equal(detect(grid,false),undefined);
  const {rows} = readRows(grid,{start:1,date:0,name:1,value:2});
  assert.match(exportCSV(reconcile(rows,[]),[]),/"'@X"/);
  await assert.rejects(fileGrid({name:"a.XLS"}),/CSV ou .xlsx/);
});
test("2000 movements and 2000 invoices in under two seconds", () => {
  const docs = Array.from({length:2000},(_,i)=>({day:20000+i%30,id:"FT "+i,name:"Loja "+(i%100),cents:-300000-i*100}));
  const bank = docs.map(d=>({...d,name:"TRF "+d.name}));
  const start = performance.now();
  const results = reconcile(bank,docs);
  const ms = performance.now()-start;
  assert.ok(ms<2000,ms+" ms");
  assert.ok(results.every(r=>r.status==="conciliado"));
});

test("repeated amounts and competing pairs stay bounded and require review", () => {
  const docs = Array.from({length:2000},(_,i)=>({day:20000+i%30,id:"FT "+i,name:"Loja",cents:-1000}));
  const start = performance.now();
  for (const amount of [-1000,-2000]) {
    const results = reconcile(docs.map(d=>({...d,cents:amount})),docs);
    assert.equal(new Set(results.flatMap(r=>r.invoices)).size,2000);
    assert.equal(results.filter(r=>r.status==="a rever").length,amount===-1000?2000:1000);
  }
  assert.ok(performance.now()-start < 2000);
});

test("direction, cancellations, conflicting NIF and excluded rows", () => {
  assert.equal(cents("23,40 D"),-2340);
  assert.equal(cents("23,40 C"),2340);
  const grid = csvGrid("Data;Descrição;Débito;Crédito;Moeda\n2026-03-02;A;23,40;-;EUR\n2026-03-02;B;12;13;EUR\n2026-03-03;C;12;;USD");
  const statement = readRows(grid,detect(grid,false));
  assert.equal(statement.rows.length,1);
  assert.equal(statement.excluded["débito e crédito inválidos"],1);
  assert.equal(statement.excluded["moeda diferente do euro"],1);
  const doc = {...statement.rows[0],name:"Loja",nif:"123456789",id:"FT 1"};
  for (const name of ["Outro nome","Loja 987654321","TRF 01234567890"]) {
    assert.equal(reconcile([{...doc,name}],[doc])[0].status,"a rever");
  }
  assert.equal(reconcile([{...doc,name:"TRF PT123456789"}],[doc])[0].status,"conciliado");
  assert.throws(()=>reconcile([], [doc,{...doc,name:"Outra designação"}]),/repetida/);
});

test("CSV quotes text including separators and guards formula prefixes", () => {
  for (const prefix of ["=", "+", "-", "@", " \t="]) {
    const name = prefix+'SUM(1;2)"';
    const item = {name,day:20000,cents:-125};
    const csv = exportCSV(reconcile([item],[]),[{...item,id:name}]);
    assert.equal(csvGrid(csv).rows[1][1],"'"+name);
    assert.equal(csvGrid(csv).rows[2][5],"'"+name);
  }
});
