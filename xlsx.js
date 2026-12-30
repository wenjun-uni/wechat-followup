/* Browser-only OOXML. Never evaluates formulas, follows external links or loads code. */
(() => {
  'use strict';
  const utf8 = new TextEncoder(), decode = new TextDecoder('utf-8', {fatal:true});
  const MiB = 1048576, bad = msg => {throw new Error(msg || '无法读取此文件，请重新另存为普通 .xlsx 格式。')};
  const crcTable = Uint32Array.from({length:256}, (_,i)=>{
    for (let k=0;k<8;k++) i=(i>>>1)^((i&1)?0xedb88320:0);
    return i;
  });
  function crc32(bytes) {
    let n=0xffffffff;
    for (let i=0;i<bytes.length;i++) n=(n>>>8)^crcTable[(n^bytes[i])&255];
    return (~n)>>>0;
  }
  function column(n) {
    let s='';
    for(n++;n;n=Math.floor((n-1)/26)) s=String.fromCharCode(65+(n-1)%26)+s;
    return s;
  }
  function archive(entries) {
    const parts=[], directory=[];
    let offset=0, size=0;
    for (const [filename, bytes] of entries) {
      const name=utf8.encode(filename), crc=crc32(bytes);
      const head=new DataView(new ArrayBuffer(30)), dir=new DataView(new ArrayBuffer(46));
      head.setUint32(0,0x04034b50,true);
      dir.setUint32(0,0x02014b50,true);
      dir.setUint16(4,20,true);
      for(const [h,i] of [[head,4],[dir,6]]) {
        h.setUint16(i,20,true);
        h.setUint16(i+2,0x0800,true);
        h.setUint16(i+8,0x5c21,true);
        h.setUint32(i+10,crc,true);
        h.setUint32(i+14,bytes.length,true);
        h.setUint32(i+18,bytes.length,true);
        h.setUint16(i+22,name.length,true);
      }
      dir.setUint32(42,offset,true);
      parts.push(head,name,bytes);
      directory.push(dir,name);
      offset+=30+name.length+bytes.length;
      size+=46+name.length;
    }
    const end=new DataView(new ArrayBuffer(22));
    end.setUint32(0,0x06054b50,true);
    end.setUint16(8,entries.length,true);
    end.setUint16(10,entries.length,true);
    end.setUint32(12,size,true);
    end.setUint32(16,offset,true);
    return new Blob([...parts,...directory,end],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  }
  function escapeText(x) {
    const s=String(x??'');
    if(s.length>32767) bad('有单个单元格超过 Excel 的 32767 字符限制，请缩短后再导出。');
    return s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g,'')
      .replace(/_x([0-9A-Fa-f]{4})_/g,'_x005F_x$1_')
      .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/\r/g,'&#13;');
  }
  const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
  const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  function write(rows) {
    if(!rows.length || rows.length>50000) bad('每份文件需含 1 至 50000 行，请分批导出。');
    const n=rows.reduce((m,r)=>Math.max(m,r.length),1);
    if(n>256) bad('请精简到 256 列以内。');
    const widths=[25,16,33,49,30,20,16,24,24,45,30];
    const cols=Array.from({length:n},(_,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+(widths[i]||24)+'" customWidth="1"/>').join('');
    const range='A1:'+column(n-1)+rows.length;
    let contents='<worksheet xmlns="'+ns+'"><dimension ref="'+range+'"/><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="21"/><cols>'+cols+'</cols><sheetData>';
    for(let i=0;i<rows.length;i++) {
      const row=rows[i];
      contents+='<row r="'+(i+1)+'" ht="'+(!i?29:39)+'" customHeight="1">';
      for(let c=0;c<n;c++) {
        const v=escapeText(row[c]);
        if(!v && i>0 && !(i%2)) continue;
        contents+='<c r="'+column(c)+(i+1)+'" s="'+(!i?1:(i%2?2:3))+'" t="inlineStr"><is><t xml:space="preserve">'+v+'</t></is></c>';
      }
      contents+='</row>';
      if(contents.length>32*MiB) bad('导出内容较多，请分批导出。');
    }
    contents+='</sheetData><autoFilter ref="'+range+'"/></worksheet>';
    const styles='<styleSheet xmlns="'+ns+'">'+
      '<fonts count="2"><font><sz val="11"/><color rgb="FF243A39"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'+
      '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF146652"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF1F8F5"/><bgColor indexed="64"/></patternFill></fill></fills>'+
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'+
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'+
      '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'+
      [[1,2],[0,3],[0,0]].map(([font,fill])=>'<xf numFmtId="49" fontId="'+font+'" fillId="'+fill+'" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1" wrapText="1"/></xf>').join('')+
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    const entries=[
      ['[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+mime+'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="'+mime+'styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+mime+'worksheet+xml"/></Types>'],
      ['_rels/.rels','<Relationships xmlns="'+pkg+'"><Relationship Id="rId1" Type="'+rel+'/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml','<workbook xmlns="'+ns+'" xmlns:r="'+rel+'"><bookViews><workbookView/></bookViews><sheets><sheet name="客户名单" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels','<Relationships xmlns="'+pkg+'"><Relationship Id="rId1" Type="'+rel+'/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+rel+'/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml',styles],
      ['xl/worksheets/sheet1.xml',contents]
    ].map(([name,s])=>[name,utf8.encode(xml+s)]);
    if(entries[5][1].length>32*MiB) bad('文件超出 32 MB，请分批导出。');
    return archive(entries);
  }
  const large='表格过大，请分批导入，或仅复制需要的列。';
  async function unzip(file) {
    if(file.size>36*MiB) bad(large);
    const bytes=new Uint8Array(await file.arrayBuffer()), view=new DataView(bytes.buffer);
    const u16=i=>view.getUint16(i,true), u32=i=>view.getUint32(i,true);
    let end=bytes.length-22;
    for(;end>=Math.max(0,bytes.length-65557);end--) if(u32(end)===0x06054b50 && end+22+u16(end+20)===bytes.length) break;
    if(end<0 || end<bytes.length-65557 || u16(end+4) || u16(end+6)) bad();
    const count=u16(end+10), files=new Map();
    let pos=u32(end+16), inflated=0;
    if(count>4096 || pos+u32(end+12)>end) bad(large);
    for(let k=0;k<count;k++) {
      if(pos+46>end || u32(pos)!==0x02014b50) bad();
      const l=u16(pos+28), next=pos+46+l+u16(pos+30)+u16(pos+32);
      if(next>end) bad();
      const path=decode.decode(bytes.subarray(pos+46,pos+46+l));
      if(files.has(path)) bad();
      files.set(path,pos);
      pos=next;
    }
    async function get(path) {
      const z=files.get(path);
      if(z===undefined) bad();
      const method=u16(z+10), len=u32(z+20), full=u32(z+24), h=u32(z+42);
      if((u16(z+8)&1)!==0) bad('不支持加密文件，请另存为无密码的 .xlsx 再导入。');
      if(h+30>bytes.length || u32(h)!==0x04034b50) bad();
      const start=h+30+u16(h+26)+u16(h+28);
      if(start+len>end || full>32*MiB || (inflated+=full)>64*MiB) bad(large);
      let raw=bytes.subarray(start,start+len);
      if(method===8) {
        let unzipper;
        try {unzipper=new DecompressionStream('deflate-raw')} catch {bad('请使用新版 Chrome 或 Safari 打开，或直接从表格复制粘贴。')}
        const reader=new Blob([raw]).stream().pipeThrough(unzipper).getReader();
        const result=new Uint8Array(full);
        let index=0;
        for(;;) {
          const {done,value}=await reader.read();
          if(done) break;
          if(index+value.length>full) {await reader.cancel(); bad(large)}
          result.set(value,index);
          index+=value.length;
        }
        if(index!==full) bad();
        raw=result;
      } else if(method!==0) bad();
      if(raw.length!==full || crc32(raw)!==u32(z+16)) bad('文件校验失败，请使用原始工作簿或另存为 .xlsx。');
      const source=decode.decode(raw);
      if(/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(source) || /<\?xml-stylesheet\b/i.test(source)) bad('为保护数据，不支持带有 XML 外部定义的表格。');
      const doc=new DOMParser().parseFromString(source,'application/xml');
      if(doc.getElementsByTagNameNS('*','parsererror').length) bad();
      return doc;
    }
    return {files,get};
  }
  const tags=(node,tag)=>node.getElementsByTagNameNS('*',tag);
  function cellString(node) {
    let out='';
    if(node) for(const el of node.children) {
      if(el.localName==='t') out+=el.textContent;
      else if(el.localName==='r') out+=tags(el,'t')[0]?.textContent||'';
    }
    return out.replace(/_x([0-9a-fA-F]{4})_/g,(_,hex)=>String.fromCharCode(parseInt(hex,16)));
  }
  async function read(file) {
    const {files,get}=await unzip(file);
    if(!files.has('xl/workbook.xml')) bad('请选择 Excel .xlsx 工作簿。');
    const wb=await get('xl/workbook.xml'), links=await get('xl/_rels/workbook.xml.rels');
    const paths=new Map();
    let shared='xl/sharedStrings.xml';
    for(const item of tags(links,'Relationship')) {
      const target=item.getAttribute('Target')||'', type=item.getAttribute('Type')||'';
      if(item.getAttribute('TargetMode')==='External' || /[:?#\\]|^\/\//.test(target)) continue;
      const path=(target.startsWith('/')?target.slice(1):'xl/'+target).replace(/(?:^|\/)\.\//g,m=>m==='./'?'':'/');
      if(path.split('/').includes('..')) continue;
      if(type.endsWith('/worksheet')) paths.set(item.getAttribute('Id'),path);
      if(type.endsWith('/sharedStrings')) shared=path;
    }
    const strings=[];
    if(files.has(shared)) {
      const doc=await get(shared);
      for(const item of tags(doc,'si')) {
        if(strings.length>=500000) bad(large);
        strings.push(cellString(item));
      }
    }
    const sheets=[], visited=new Set();
    let total=0, cells=0, chars=0;
    for(const sh of tags(wb,'sheet')) {
      const path=paths.get(sh.getAttributeNS(rel,'id')||sh.getAttribute('r:id')||Array.from(sh.attributes).find(a=>a.localName==='id')?.value);
      if(!path || !files.has(path) || visited.has(path)) continue;
      if(sheets.length>=100) bad(large);
      visited.add(path);
      const doc=await get(path), data=tags(doc,'sheetData')[0], rows=[];
      if(data) for(const row of data.children) {
        if(row.localName!=='row') continue;
        let c=0;
        const line=[];
        for(const cell of row.children) {
          if(cell.localName!=='c') continue;
          const coord=/^([a-z]{1,3})\d+$/i.exec(cell.getAttribute('r')||'');
          if(coord) {
            c=0;
            for(const a of coord[1].toUpperCase()) c=c*26+a.charCodeAt(0)-64;
            c--;
          }
          const t=cell.getAttribute('t');
          let value=tags(cell,'v')[0]?.textContent||'';
          if(t==='s') value=strings[Number.parseInt(value,10)]??'';
          else if(t==='inlineStr') value=cellString(tags(cell,'is')[0]);
          else if(t==='e') value='';
          if(value!=='') {
            if(c<0 || c>=256 || (cells+=Math.max(0,c+1-line.length))>1200000 || (chars+=value.length)>32*MiB) bad(large);
            while(line.length<c) line.push('');
            line[c]=value;
          }
          c++;
        }
        if(line.length) {
          if(++total>50000) bad(large);
          rows.push(line);
        }
      }
      sheets.push({name:sh.getAttribute('name')||'工作表 '+(sheets.length+1),rows});
    }
    if(!sheets.length) bad('没有可读取的工作表，请检查文件格式。');
    return sheets;
  }
  window.bookIO=Object.freeze({read,write});
})();
