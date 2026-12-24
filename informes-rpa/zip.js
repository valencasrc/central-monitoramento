"use strict";

/* ZIP local para XLSX e para o lote diário. ZIP32, UTF-8, sem arquivos criptografados.
   Deflate e inflação ficam a cargo da API de compressão do navegador. */
(function (root) {
  const decoder=new TextDecoder(), encoder=new TextEncoder();
  const table=Uint32Array.from({length:256},(_,n)=>{
    for(let i=0;i<8;i++) n=n&1 ? (n>>>1)^0xedb88320 : n>>>1;
    return n>>>0;
  });
  function crc(bytes) {
    let sum=0xffffffff;
    for(let i=0;i<bytes.length;i++) sum=(sum>>>8)^table[(sum^bytes[i])&255];
    return (sum^0xffffffff)>>>0;
  }
  const bad=()=>new Error("Não foi possível ler o arquivo. Selecione a Planilha Geral em .xlsx sem senha.");
  function open(buffer) {
    const view=new DataView(buffer);
    let end=buffer.byteLength-22;
    while(end>=Math.max(0,buffer.byteLength-65557) && view.getUint32(end,true)!==0x06054b50) end--;
    if(end<Math.max(0,buffer.byteLength-65557)) throw bad();
    let p=view.getUint32(end+16,true);
    const files=new Map(), count=view.getUint16(end+10,true);
    for(let i=0;i<count;i++) {
      if(p+46>end || view.getUint32(p,true)!==0x02014b50) throw bad();
      const len=view.getUint16(p+28,true);
      const name=decoder.decode(new Uint8Array(buffer,p+46,len)).replace(/^\/+/,"");
      files.set(name,{encrypted:view.getUint16(p+8,true)&1,method:view.getUint16(p+10,true),
        crc:view.getUint32(p+16,true),size:view.getUint32(p+24,true),length:view.getUint32(p+20,true),
        offset:view.getUint32(p+42,true)});
      p+=46+len+view.getUint16(p+30,true)+view.getUint16(p+32,true);
    }
    async function read(name) {
      const entry=files.get(name);
      if(!entry || entry.encrypted || ![0,8].includes(entry.method)) throw bad();
      if(entry.size>256*1024*1024) throw new Error("A aba é muito grande. Exporte apenas o mês desejado em XLSX.");
      const off=entry.offset;
      if(off+30>end || view.getUint32(off,true)!==0x04034b50) throw bad();
      const start=off+30+view.getUint16(off+26,true)+view.getUint16(off+28,true);
      if(start+entry.length>end) throw bad();
      let bytes=new Uint8Array(buffer,start,entry.length);
      if(entry.method===8){
        let stream;
        try {stream=new DecompressionStream("deflate-raw");}
        catch {throw new Error("Abra a Central em uma versão atual do Chrome, Edge ou Firefox para ler o Excel.");}
        const reader=new Blob([bytes]).stream().pipeThrough(stream).getReader();
        bytes=new Uint8Array(entry.size);
        let pos=0;
        while(true) {
          const {value,done}=await reader.read();
          if(done) break;
          if(pos+value.length>entry.size) {await reader.cancel();throw bad();}
          bytes.set(value,pos);
          pos+=value.length;
        }
        if(pos!==entry.size) throw bad();
      }
      if(bytes.length!==entry.size || crc(bytes)!==entry.crc) throw bad();
      return bytes;
    }
    return {has:path=>files.has(path),read,text:async path=>decoder.decode(await read(path))};
  }

  function record(len) {
    const v=new DataView(new ArrayBuffer(len));
    return {bytes:new Uint8Array(v.buffer),u16:(off,n)=>v.setUint16(off,n,true),u32:(off,n)=>v.setUint32(off,n,true)};
  }

  async function pack(files,compress=true) {
    const body=[], directory=[];
    let offset=0,dirSize=0;
    for(const [path,content] of Object.entries(files)){
      const name=encoder.encode(path);
      const data=typeof content==="string"?encoder.encode(content):content;
      let payload=data,method=0;
      if(compress && data.length>240 && !path.endsWith(".png") && typeof CompressionStream!=="undefined") {
        try {
          const raw=new Blob([data]).stream().pipeThrough(new CompressionStream("deflate-raw"));
          payload=new Uint8Array(await new Response(raw).arrayBuffer());
          method=8;
        } catch { /* ZIP sem compressão também é aceito. */ }
      }
      const local=record(30), central=record(46);
      local.u32(0,0x04034b50);local.u16(4,20);local.u16(6,0x0800);local.u16(8,method);
      local.u16(12,33); local.u32(14,crc(data));local.u32(18,payload.length);
      local.u32(22,data.length);local.u16(26,name.length);
      central.u32(0,0x02014b50);central.u16(4,20);central.bytes.set(local.bytes.subarray(4),6);
      central.u32(42,offset);
      body.push(local.bytes,name,payload);
      directory.push(central.bytes,name);
      offset+=30+name.length+payload.length;
      dirSize+=46+name.length;
    }
    const footer=record(22),count=Object.keys(files).length;
    footer.u32(0,0x06054b50);footer.u16(8,count);footer.u16(10,count);
    footer.u32(12,dirSize);footer.u32(16,offset);
    return new Uint8Array(await new Blob([...body,...directory,footer.bytes]).arrayBuffer());
  }
  root.InformeZip={open,pack};
  if(typeof module!=="undefined" && module.exports) module.exports=root.InformeZip;
})(typeof window!=="undefined"?window:globalThis);
