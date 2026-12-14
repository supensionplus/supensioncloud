(function(global){
  'use strict';
  const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  let capture=null,button=null,statusNode=null;
  const encoder=new TextEncoder();
  function escXml(value){return String(value??'').replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[char]));}
  function columnName(index){let out='';for(index++;index;index=Math.floor((index-1)/26))out=String.fromCharCode(65+(index-1)%26)+out;return out;}
  function localeNumber(value){
    if(typeof value==='number')return Number.isFinite(value)?value:null;
    const text=String(value??'').trim().replace(/\s/g,'');if(!text)return null;
    const normalized=text.includes(',')?text.replace(/\./g,'').replace(',','.'):text.replace(/\.(?=\d{3}(?:\D|$))/g,'');
    const number=Number(normalized);return Number.isFinite(number)?number:null;
  }
  function dateSerial(value){
    const text=String(value??'').trim();let match=text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/),year,month,day;
    if(match){year=+match[1];month=+match[2];day=+match[3];}
    else if((match=text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))){day=+match[1];month=+match[2];year=+match[3];}
    else return null;
    const date=new Date(Date.UTC(year,month-1,day));
    return date.getUTCFullYear()===year&&date.getUTCMonth()===month-1&&date.getUTCDate()===day?(date.getTime()-Date.UTC(1899,11,30))/86400000:null;
  }
  function parseClient(text){
    const rows=[];
    for(const line of String(text||'').replace(/^\uFEFF/,'').split(/\r?\n/)){
      const split=line.indexOf(':');if(split<1)continue;
      const label=line.slice(0,split).trim(),value=line.slice(split+1).trim();
      if(label&&label.toUpperCase()!=='DESCRIPCIÓN'&&label.toUpperCase()!=='DESCRIPCION')rows.push([label,value]);
    }
    return rows;
  }
  function parsePeriods(text){
    const rows=[];
    for(const line of String(text||'').replace(/^\uFEFF/,'').split(/\r?\n/)){
      const parts=line.trim().split(/\s+/);if(parts.length!==7||dateSerial(parts[0])===null||dateSerial(parts[1])===null)continue;
      rows.push(parts);
    }
    return rows.sort((a,b)=>dateSerial(a[0])-dateSerial(b[0])||dateSerial(a[1])-dateSerial(b[1]));
  }
  function cellXml(value,ref,style,kind){
    if(kind==='date') {const date=dateSerial(value);if(date!==null)return `<c r="${ref}" s="1"><v>${date}</v></c>`;}
    if(kind==='number') {const number=localeNumber(value);if(number!==null)return `<c r="${ref}"><v>${number}</v></c>`;}
    return `<c r="${ref}" t="inlineStr"${style?` s="${style}"`:''}><is><t xml:space="preserve">${escXml(value)}</t></is></c>`;
  }
  function worksheet(rows,periods){
    const body=rows.map((row,r)=>`<row r="${r+1}">${row.map((value,c)=>{
      const ref=`${columnName(c)}${r+1}`,header=r===0||['Control','Conciliación de semanas del PDF','Datos informativos de la resolución'].includes(String(row[0]??''));
      return cellXml(value,ref,header?2:0,periods&&r>0?(c<2?'date':c>1?'number':'text'):'text');
    }).join('')}</row>`).join('');
    const lastCol=columnName(Math.max(0,...rows.map(row=>row.length-1)));
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><sheetData>${body}</sheetData><autoFilter ref="A1:${lastCol}${Math.max(1,rows.length)}"/></worksheet>`;
  }
  function join(parts){const length=parts.reduce((sum,part)=>sum+part.length,0),output=new Uint8Array(length);let offset=0;for(const part of parts){output.set(part,offset);offset+=part.length;}return output;}
  function zip(files){
    const localParts=[],centralParts=[];let localOffset=0;
    const crc32=bytes=>{let crc=0xffffffff;for(const byte of bytes){crc^=byte;for(let bit=0;bit<8;bit++)crc=(crc>>>1)^((crc&1)?0xedb88320:0);}return (crc^0xffffffff)>>>0;};
    for(const [path,content] of files){
      const name=encoder.encode(path),data=encoder.encode(content),crc=crc32(data),local=new Uint8Array(30+name.length),lv=new DataView(local.buffer);
      lv.setUint32(0,0x04034b50,true);lv.setUint16(4,20,true);lv.setUint16(6,0,true);lv.setUint16(8,0,true);lv.setUint16(10,0,true);lv.setUint16(12,0,true);lv.setUint32(14,crc,true);lv.setUint32(18,data.length,true);lv.setUint32(22,data.length,true);lv.setUint16(26,name.length,true);lv.setUint16(28,0,true);local.set(name,30);localParts.push(local,data);
      const central=new Uint8Array(46+name.length),cv=new DataView(central.buffer);cv.setUint32(0,0x02014b50,true);cv.setUint16(4,20,true);cv.setUint16(6,20,true);cv.setUint16(8,0,true);cv.setUint16(10,0,true);cv.setUint16(12,0,true);cv.setUint16(14,0,true);cv.setUint32(16,crc,true);cv.setUint32(20,data.length,true);cv.setUint32(24,data.length,true);cv.setUint16(28,name.length,true);cv.setUint16(30,0,true);cv.setUint16(32,0,true);cv.setUint16(34,0,true);cv.setUint16(36,0,true);cv.setUint32(38,0,true);cv.setUint32(42,localOffset,true);central.set(name,46);centralParts.push(central);localOffset+=local.length+data.length;
    }
    const central=join(centralParts),local=join(localParts),end=new Uint8Array(22),view=new DataView(end.buffer);
    view.setUint32(0,0x06054b50,true);view.setUint16(4,0,true);view.setUint16(6,0,true);view.setUint16(8,files.length,true);view.setUint16(10,files.length,true);view.setUint32(12,central.length,true);view.setUint32(16,local.length,true);view.setUint16(20,0,true);
    return join([local,central,end]);
  }
  function workbookBlob(data){
    const client=parseClient(data.clientText),periods=parsePeriods(data.periodText),summary=data.summary||{};
    const info=[['Descripción','Valor'],...client,['',''],['Resumen de la creación',''],['Archivo PDF',data.fileName||''],['Fecha de creación',new Date().toLocaleString('es-CO')],['Registros en 1.txt',periods.length],['Semanas reportadas en historia',summary.reportedWeeks??'No identificadas'],['Semanas capturadas en 1.txt',summary.capturedWeeks??''],['Diferencia (reportadas − capturadas)',summary.difference??'']];
    if(data.weekComparison?.rows){
      info.push(['',''],['Conciliación de semanas del PDF','','','',''],[...data.weekComparison.headers,'Resolución Colpensiones (semanas)']);
      const resolution=data.resolution||null;
      for(const row of data.weekComparison.rows){
        const isTotal=/\[26\]|total/i.test(String(row[0]||''));
        info.push([...row,resolution?(isTotal?(resolution.weeks??''):0):'']);
      }
      const resolutionFields=data.resolution?.fields||[
        ['Archivo de resolución',''],['Nombre de la persona',''],['Documento de identidad',''],['Número de resolución',''],['Radicado',''],['Fecha de resolución',''],['Tipo de prestación',''],['Semanas reconocidas',''],['Fecha de primera mesada / disfrute',''],['IBL',''],['Tasa de reemplazo',''],['Valor de primera mesada',''],['Método o periodo del IBL',''],['Normas aplicables',''],['Retroactivo - mesadas',''],['Retroactivo - descuentos de salud',''],['Retroactivo - valor a pagar','']
      ];
      info.push(['',''],['Datos informativos de la resolución','']);
      for(const [label,value] of resolutionFields)info.push([label,value??'']);
    }
    for(const [label,value] of Object.entries(summary.controls||{}))info.push([label,value??'No identificado']);
    const headings=['Fecha inicial','Fecha final','Salario','Semanas','Licencias','Simultáneas','Total semanas'];
    const detail=[headings,...periods];
    const files=[
      ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets><sheet name="Información 0.txt" sheetId="1" r:id="rId1"/><sheet name="Periodos 1.txt" sheetId="2" r:id="rId2"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF087F82"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
      ['xl/worksheets/sheet1.xml',worksheet(info,false)],['xl/worksheets/sheet2.xml',worksheet(detail,true)]
    ];
    return {blob:new Blob([zip(files)],{type:mime}),rows:periods.length};
  }
  function setStatus(message,error){if(statusNode){statusNode.textContent=message;statusNode.classList.toggle('error',!!error);}}
  async function save(blob,name){
    if(global.parent&&global.parent!==global){global.parent.postMessage({type:'xtractor-hl-excel-download',name,blob},'*');setStatus('Abriendo la opción para guardar el Excel…');return;}
    try{
      if(global.showSaveFilePicker){const handle=await global.showSaveFilePicker({suggestedName:name,types:[{description:'Libro de Excel',accept:{[mime]:['.xlsx']}}]});const writable=await handle.createWritable();await writable.write(blob);await writable.close();setStatus(`Se guardó ${name}.`);return;}
    }catch(error){if(error.name==='AbortError'){setStatus('Guardado cancelado.');return;}if(!['SecurityError','NotAllowedError'].includes(error.name)){setStatus(`No se pudo guardar el Excel: ${error.message}`,true);return;}}
    const url=URL.createObjectURL(blob),link=document.createElement('a');link.href=url;link.download=name;document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),2500);setStatus(`Se descargó ${name}; la ubicación depende de las descargas configuradas en el navegador.`);
  }
  async function download(){
    if(!capture){setStatus('Primero carga una historia laboral.',true);return;}
    button.disabled=true;setStatus('Preparando el libro de Excel…');
    try{const built=workbookBlob(capture);await save(built.blob,capture.suggestedName||'Historia_Laboral.xlsx');}
    catch(error){setStatus(`No se pudo preparar el Excel: ${error.message||'error inesperado'}`,true);}
    finally{button.disabled=false;}
  }
  function mount(container){
    const host=typeof container==='string'?document.querySelector(container):container;if(!host||button)return;
    host.classList.add('excel-export-actions');
    button=document.createElement('button');button.type='button';button.className='excel-export-button';button.textContent='Descargar historia laboral en Excel';button.disabled=true;
    button.style.cssText='display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:11px 20px;border:0;border-radius:9px;background:var(--teal,#087e80);color:#fff;font:inherit;font-weight:700;cursor:not-allowed;white-space:normal;text-align:center;opacity:.58';
    button.addEventListener('mouseenter',()=>{if(!button.disabled)button.style.background='#06696b';});
    button.addEventListener('mouseleave',()=>{button.style.background='var(--teal,#087e80)';});
    statusNode=document.createElement('span');statusNode.className='excel-export-status';statusNode.setAttribute('role','status');statusNode.setAttribute('aria-live','polite');
    statusNode.style.cssText='display:block;flex-basis:100%;margin:4px 0 0;color:var(--muted,#607381);font-size:13px;text-align:right';
    button.addEventListener('click',download);host.append(button,statusNode);
  }
  function setCapture(data){
    capture=data&&typeof data.clientText==='string'&&typeof data.periodText==='string'?data:null;
    if(button){button.disabled=!capture;button.style.opacity=capture?'1':'.58';button.style.cursor=capture?'pointer':'not-allowed';}
    if(!capture)setStatus('');
  }
  global.addEventListener('message',event=>{
    if(event.source!==global.parent||event.data?.type!=='xtractor-hl-excel-download-result')return;
    setStatus(event.data.message||'',!event.data.ok);
  });
  global.SupensionExcelExport={mount,setCapture,clearCapture:()=>setCapture(null),createWorkbook:workbookBlob};
})(window);
