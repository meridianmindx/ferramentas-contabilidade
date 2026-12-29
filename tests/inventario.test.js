"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const {execFileSync} = require("node:child_process");
const {readFileSync} = require("node:fs");
const {readInventory,mapColumns,stockNumber,checkInventory,stockCSV,stockXML,headerError,problemCSV} = require("../src/inventario");
const {workbook} = require("../src/book");
const sample = name=>readFileSync(__dirname+"/at-inventario/"+name);
const read = (data,name="teste.csv")=>readInventory(new File([data],name));
const headers = ["Tipo","Referência","Descrição","EAN","Quantidade","Un","Valor total"];
const good = ["M","01","Maçã","001","2","Un","10,00"];
const meta = {nif:"123456789",year:"2026",date:"2026-12-31"};
function check(rows, options={version:"2_01"}) {
  return checkInventory({rows,lines:rows.map((_,i)=>i+2),map:mapColumns(headers),numeric:[]},options);
}
function validate(xml,schema) {
  execFileSync("python3",["-c",`
import sys
from lxml import etree
schema = etree.XMLSchema(etree.parse(sys.argv[1]))
schema.assertValid(etree.fromstring(sys.stdin.buffer.read()))
`,__dirname+"/at-inventario/"+schema],{input:xml});
}

for (const [version,csv,xml,xsd,size] of [
  ["1_02","Inventario.csv","FicheiroXMLExemplo.xml","Stock_1_2.xsd",4],
  ["2_01","Inventario_2_01.csv","Inventario_2_01.xml","Inventario_2_01.xsd",5]
]) test("AT "+version+" · CSV e XML idênticos e validação XSD",async()=>{
  for (const name of [csv,xml]) {
    const bytes = sample(name), grid = await read(bytes,name), result = checkInventory(grid);
    assert.equal(result.version,version);
    assert.equal(result.errors,0);
    assert.equal(result.rows.length,name===xml && size===4 ? 2 : size);
    assert.equal(result.value,size===4 ? "" : "108386,065");
    const output = stockXML(result,grid.meta || meta);
    assert.deepEqual(Buffer.from(name===xml ? output : stockCSV(result)),bytes);
    validate(output,xsd);
    if (name===xml) assert.equal(grid.lines[0],12);
  }
});

test("Colunas, categoria única e custo unitário",async()=>{
  for (const names of [headers,["Categoria","Código","Designação","Código de barras","Stock","Unidade","Valor"]])
    assert.deepEqual(mapColumns(names),[0,1,2,3,4,5,6]);
  const grid = await read("Qtd\tArtigo\tDesignação\tUn\tCusto unitário\n2\t001\tLápis\tUn\t0,40","a.txt");
  assert.deepEqual(grid.map,[-1,1,2,-1,0,3,-1]);
  assert.equal(checkInventory(grid).errors,1);
  assert.equal(checkInventory(grid,{category:"M",version:"2_01"}).errors,1);
  assert.deepEqual(checkInventory(grid,{category:"M"}).rows,[["M","001","Lápis","001","2","Un"]]);
  assert.equal(checkInventory(grid,{category:"M",map:[-1,2,1,-1,0,3,-1]}).rows[0][1],"Lápis");
});

test("Categorias, campos obrigatórios e limites em caracteres",()=>{
  for (const version of ["1_02","2_01"])
    for (const letter of ["M","P","A","S","T","B","X","MP","","m"])
      assert.equal(check([good.with(0,letter)],{version}).errors,
        ["M","P","A","S","T","m"].includes(letter) || letter==="B" && version==="2_01" ? 0 : 1);
  for (const [j,n] of [[1,60],[2,200],[3,60],[5,20]]) {
    if (j!==3) assert.equal(check([good.with(j," ")]).errors,1);
    assert.equal(check([good.with(j,"🍏".repeat(n))]).errors,0);
    assert.equal(check([good.with(j,"a".repeat(n+1))]).errors,1);
  }
  for (const j of [4,6]) for (const x of [""," ","-1","a","0x10","1.2.3","1 23","Infinity"]) {
    const bad = check([good.with(j,x)]);
    assert.equal(bad.errors,1);
    assert.throws(()=>stockCSV(bad));
    assert.throws(()=>stockXML(bad,meta));
  }
  assert.equal(check([good.with(6,"0")]).issues.length,0);
  assert.equal(check([good.with(6,"1")]).issues.length,0);
});

test("Números, correções, repetidos e linhas de origem",async()=>{
  for (const x of ["1.234,56","1 234,56","1234.56","1,234.56","1\u00a0234,56"])
    assert.equal(stockNumber(x).value,"1234,56");
  assert.equal(stockNumber("0.123").value,"0,123");
  const grid = await read(headers.join(";")+'\n\nM; 001 ;"a\nb";;1.234;Un;1 000,20\nM;001;b;;2;Un;0,004');
  const result = checkInventory(grid,{version:"2_01"});
  assert.equal(result.value,"1000,204");
  assert.deepEqual(result.rows[0],["M","001","a\nb","001","1234","Un","1000,20"]);
  assert.equal(result.issues.filter(r=>r[1]==="Correção").length,5);
  assert.match(result.issues.find(r=>r[1]==="Aviso")[3],/1.234 como 1234/);
  assert.ok(result.issues.some(r=>r[0]===5 && /repetido.*3/.test(r[3])));
  const book = workbook([{name:"Folha",headers,rows:[[],good.with(4,1.234).with(2," a ")]}]);
  const excel = checkInventory(await read(book,"a.xlsx"));
  assert.equal(excel.issues[0][0],3);
  assert.equal(excel.rows[0][4],"1,234");
  assert.equal(excel.rows[0][2],"a");
  await assert.rejects(read("PK","a.xlsx"));
  await assert.rejects(read("<StockFile><Stock></StockFile>","a.xml"));
});

test("Stock zero, aviso e exclusão opcional",()=>{
  const rows = [good,good.with(4,"0,00").with(1,"2")];
  const r = check(rows);
  assert.equal(r.dropped,1);
  assert.equal(r.value,"10,00");
  assert.equal(r.issues[0][1],"Aviso");
  const keep = check(rows,{version:"2_01",drop:false});
  assert.equal(keep.rows.length,2);
  assert.equal(keep.value,"20,00");
  assert.equal(keep.issues[0][1],"Aviso");
  assert.throws(()=>stockCSV(check(rows.slice(1))));
});

test("Windows-1252, aspas, XML e proteção de fórmulas só no relatório",async()=>{
  const grid = await read(Buffer.from("Tipo;Artigo;EAN;Stock;Un;Nome\nM;A;B;1;Un;\x80\x93\x94","latin1"));
  assert.equal(grid.rows[0][5],"€“”");
  for (const prefix of ["=","+","-","@"]) {
    const result = check([good.with(2,prefix+'€;“ação” "雪" & <🍏>')]);
    assert.equal(result.issues[0][1],"Aviso");
    assert.ok(Buffer.from(stockCSV(result)).includes(Buffer.from('"'+prefix+'\x80;\x93a\xe7\xe3o\x94 ""?"" & <?>"',"latin1")));
    assert.ok(problemCSV(result.issues).includes('"\''+prefix));
    const xml = stockXML(result,meta);
    assert.ok(xml.includes(prefix+'€;“ação” "雪" &amp; &lt;🍏&gt;'));
    validate(xml,"Inventario_2_01.xsd");
  }
});

test("NIF, ano e data válidos para XML",()=>{
  assert.equal(headerError(meta),"");
  for (const change of [{nif:"123456780"},{nif:"000000000"},{nif:""},{year:"1999"},{year:""},{date:"2026-02-29"},{date:""}])
    assert.throws(()=>stockXML(check([good]),{...meta,...change}));
});

test("50 000 linhas em menos de três segundos",async t=>{
  const bytes = [headers.join(";"),...Array.from({length:50000},(_,i)=>good.with(1,String(i)).join(";"))].join("\r\n");
  const start = performance.now();
  const result = checkInventory(await read(bytes),{version:"2_01"});
  assert.equal(result.rows.length,50000);
  assert.equal(result.value,"500000,00");
  assert.ok(stockCSV(result).length>1000000);
  assert.ok(stockXML(result,meta).length>10000000);
  const ms = performance.now()-start;
  t.diagnostic(Math.round(ms)+" ms");
  assert.ok(ms<3000);
});

test("a sold-out row leaves the file even when the rest of it is wrong",()=>{
  const grid = {headers:[],map:[0,1,2,3,4,5,6],lines:[2,3],numeric:[],
    rows:[["","A1","","","0","",""],["m","A1","Pregos","","0.001","Un",""]]};
  const kept = checkInventory(grid);
  assert.deepEqual([kept.errors,kept.dropped,kept.rows.length],[0,1,1]);
  assert.deepEqual(kept.rows[0].slice(0,5),["M","A1","Pregos","A1","0,001"]);
  assert.ok(!kept.issues.some(i=>i[3].startsWith("Código repetido")));
  assert.equal(checkInventory(grid,{drop:false}).errors,1);
});

test("Excel's scientific notation keeps its value",()=>{
  assert.equal(stockNumber("1E-3",true).value,"0,001");
  assert.equal(stockNumber("1.25E+6",true).value,"1250000");
  assert.equal(stockNumber("1E-3"),null);
});

test("a missing barcode column gets one warning, and Excel decimals get none",()=>{
  assert.equal(mapColumns(["Cód. barras","Cód.","Ref."])[3],0);
  const grid = {headers:[],map:[0,1,2,-1,3,4,-1],lines:[2,3],numeric:[[3],[3]],
    rows:[["M","A","Tubo","12.75","M"],["M","B","Cola","3.5","Un"]]};
  const {issues,rows} = checkInventory(grid);
  assert.equal(issues.length,1);
  assert.equal(issues[0][0],"Todas");
  assert.deepEqual(rows.map(r=>[r[3],r[4]]),[["A","12,75"],["B","3,5"]]);
});

test("errors are listed before warnings and corrections",()=>{
  const {issues} = check([good.with(4,"1.234,50"),good.with(1,"02").with(4,"1.234"),good.with(1,"03").with(5,"")]);
  assert.deepEqual(issues.map(i=>i[1]),["Erro","Aviso","Correção","Correção"]);
});
