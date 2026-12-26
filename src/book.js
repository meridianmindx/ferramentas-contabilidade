"use strict";

// ZIP sem compressão. Cada parte é uma sequência de blocos UTF-8.
function archive() {
  const crcTable = Uint32Array.from({length:256}, (_, n) => {
    for (let i=0; i<8; i++) n = (n >>> 1) ^ ((n & 1) ? 0xedb88320 : 0);
    return n;
  });
  const encoder = new TextEncoder(), parts = [], index = [];
  let offset = 0;
  function add(path, content) {
    const name = encoder.encode(path);
    let crc = -1, size = 0;
    const chunks = [];
    for (const text of content) {
      const chunk = encoder.encode(text);
      chunks.push(chunk);
      size += chunk.length;
      for (const byte of chunk) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
    }
    for (const central of [false,true]) {
      const data = new Uint8Array((central ? 46 : 30) + name.length);
      const view = new DataView(data.buffer);
      view.setUint32(0,central ? 0x02014b50 : 0x04034b50,true);
      view.setUint16(4,20,true);
      const p = central ? 2 : 0;
      if (central) {
        view.setUint16(6,20,true);
        view.setUint32(42,offset,true);
      }
      view.setUint16(p+12,33,true);
      view.setUint32(p+14,~crc,true);
      view.setUint32(p+18,size,true);
      view.setUint32(p+22,size,true);
      view.setUint16(p+26,name.length,true);
      data.set(name,data.length-name.length);
      if (central) index.push(data);
      else parts.push(data,new Blob(chunks));
    }
    offset += 30 + name.length + size;
    if (offset >= 2**32) throw Error();
  }
  function finish() {
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0,0x06054b50,true);
    end.setUint16(8,index.length,true);
    end.setUint16(10,index.length,true);
    end.setUint32(12,index.reduce((n,v)=>n+v.length,0),true);
    end.setUint32(16,offset,true);
    return new Blob([...parts,...index,end],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  }
  return {add,finish};
}

function workbook(tables) {
  const zip = archive();
  const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const pack = "http://schemas.openxmlformats.org/package/2006";
  const esc = x => String(x).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,"").replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
  function* sheet({headers,rows,dates=[]}) {
    if (rows.length >= 1048576) throw Error();
    let xml = '<worksheet xmlns="'+ns+'"><sheetData>';
    for (let i=0; i<=rows.length; i++) {
      xml += '<row r="'+(i+1)+'">';
      const row = i ? rows[i-1] : headers;
      for (let j=0; j<row.length; j++) {
        const value = row[j] ?? "";
        const ref = String.fromCharCode(65+j)+(i+1);
        const start = '<c r="'+ref+'"';
        if (typeof value === "number") xml += start+'><v>'+value+'</v></c>';
        else if (i && dates.includes(j) && /^\d{4}-\d\d-\d\d$/.test(value) && Number.isFinite(Date.parse(value)))
          xml += start+' s="1"><v>'+(Date.parse(value)/86400000+25569)+'</v></c>';
        else xml += start+' t="inlineStr"><is><t>'+esc(value)+'</t></is></c>';
      }
      xml += "</row>";
      if (xml.length > 262144) { yield xml; xml = ""; }
    }
    yield xml+"</sheetData></worksheet>";
  }
  const type = (name,kind) => '<Override PartName="/xl/'+name+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+kind+'+xml"/>';
  const link = (id,kind,path) => '<Relationship Id="r'+id+'" Type="'+rel+'/'+kind+'" Target="'+path+'.xml"/>';
  const links = content => '<Relationships xmlns="'+pack+'/relationships">'+content+'</Relationships>';
  let types = type("workbook","sheet.main")+type("styles","styles");
  let relationships = link(0,"styles","styles"), sheets = "";
  tables.forEach((table,i) => {
    const id = i+1, path = "worksheets/sheet"+id;
    sheets += '<sheet name="'+esc(table.name)+'" sheetId="'+id+'" r:id="r'+id+'"/>';
    types += type(path,"worksheet");
    relationships += link(id,"worksheet",path);
    zip.add("xl/"+path+".xml",sheet(table));
  });
  zip.add("[Content_Types].xml",['<Types xmlns="'+pack+'/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+types+'</Types>']);
  zip.add("_rels/.rels",[links(link(1,"officeDocument","xl/workbook"))]);
  zip.add("xl/_rels/workbook.xml.rels",[links(relationships)]);
  zip.add("xl/workbook.xml",['<workbook xmlns="'+ns+'" xmlns:r="'+rel+'"><sheets>'+sheets+'</sheets></workbook>']);
  zip.add("xl/styles.xml",[`<styleSheet xmlns="${ns}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf xfId="0" numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf xfId="0" numFmtId="14" applyNumberFormat="1" fontId="0" fillId="0" borderId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`]);
  return zip.finish();
}
if (typeof module !== "undefined") module.exports = {workbook};
