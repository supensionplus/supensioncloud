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
  function formulaCell(formula,cached=0,style=3){return {$formula:formula,$cached:Number.isFinite(cached)?cached:0,$style:style};}
  function cellXml(value,ref,style,kind){
    if(value&&typeof value==='object'&&typeof value.$formula==='string')return `<c r="${ref}" s="${value.$style||style||3}"><f>${escXml(value.$formula)}</f><v>${value.$cached??0}</v></c>`;
    if(kind==='date') {const date=dateSerial(value);if(date!==null)return `<c r="${ref}" s="1"><v>${date}</v></c>`;}
    if(kind==='number') {const number=localeNumber(value);if(number!==null)return `<c r="${ref}"${style?` s="${style}"`:''}><v>${number}</v></c>`;}
    return `<c r="${ref}" t="inlineStr"${style?` s="${style}"`:''}><is><t xml:space="preserve">${escXml(value)}</t></is></c>`;
  }
  function worksheet(rows,options={}){
    const body=rows.map((row,r)=>`<row r="${r+1}">${row.map((value,c)=>{
      const ref=`${columnName(c)}${r+1}`,first=String(row[0]??''),header=r===0||['Control','Conciliación de semanas del PDF','Datos informativos de la resolución','Datos del afiliado','Datos de la resolución','Resumen de la creación','Resumen del 1.txt','Resumen de periodos 1.txt','Comparación de semanas'].includes(first);
      let kind='text',style=header?2:0;
      if(options.periods&&r>0){kind=c<2?'date':c===2?'number':c>2?'number':'text';if(c===2)style=4;else if(c>=3)style=3;}
      else if(options.numericColumns?.includes(c)&&r>0){kind='number';style=options.numericStyles?.[c]||3;}
      return cellXml(value,ref,style,kind);
    }).join('')}</row>`).join('');
    const lastCol=columnName(Math.max(0,...rows.map(row=>row.length-1)));
    const cols=options.widths?.length?`<cols>${options.widths.map((width,index)=>`<col min="${index+1}" max="${index+1}" width="${width}" customWidth="1"/>`).join('')}</cols>`:'';
    const pane=options.freezeHeader===false?'':`<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>`;
    const filter=options.autoFilter?`<autoFilter ref="A1:${lastCol}${Math.max(1,rows.length)}"/>`:'';
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/>${cols}<sheetData>${body}</sheetData>${filter}</worksheet>`;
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
    const client=parseClient(data.clientText),periods=parsePeriods(data.periodText),summary=data.summary||{},isColpensiones=Array.isArray(data.weekComparison?.rows);
    const defaultResolutionFields=[['Archivo de resolución',''],['Nombre de la persona',''],['Documento de identidad',''],['Número de resolución',''],['Radicado',''],['Fecha de resolución',''],['Tipo de prestación',''],['Semanas reconocidas',''],['Fecha de primera mesada / disfrute',''],['IBL',''],['Tasa de reemplazo',''],['Valor de primera mesada',''],['Método o periodo del IBL',''],['Normas aplicables',''],['Retroactivo - mesadas',''],['Retroactivo - descuentos de salud',''],['Retroactivo - valor a pagar','']];
    const resolutionFields=data.resolution?.fields||defaultResolutionFields;
    const info=[['Descripción','Valor'],...client];
    if(isColpensiones){
      info.push(['',''],['Datos informativos de la resolución','']);
      for(const [label,value] of resolutionFields)info.push([label,value??'']);
    }else{
      info.push(['',''],['Resumen de la creación',''],['Archivo PDF',data.fileName||''],['Fecha de creación',new Date().toLocaleString('es-CO')],['Registros en 1.txt',periods.length],['Semanas reportadas en historia',summary.reportedWeeks??'No identificadas'],['Semanas capturadas en 1.txt',summary.capturedWeeks??''],['Diferencia (reportadas − capturadas)',summary.difference??'']);
      if(data.weekComparison?.rows){
        info.push(['',''],['Conciliación de semanas del PDF','','','',''],[...data.weekComparison.headers,'Resolución Colpensiones (semanas)']);
        for(const row of data.weekComparison.rows){const isTotal=/\[26\]|total/i.test(String(row[0]||''));info.push([...row,data.resolution?(isTotal?(data.resolution.weeks??''):0):'']);}
        info.push(['',''],['Datos informativos de la resolución','']);
        for(const [label,value] of resolutionFields)info.push([label,value??'']);
      }
      for(const [label,value] of Object.entries(summary.controls||{}))info.push([label,value??'No identificado']);
    }
    const headings=['Fecha inicial','Fecha final','Salario','Semanas','Licencias','Simultáneas','Total semanas'];
    const formulaEndRow=5000;
    const periodSums=[3,4,5,6].map(index=>periods.reduce((total,row)=>total+(localeNumber(row[index])||0),0));
    const detail=[headings,...periods.map((row,index)=>{
      const rowNumber=index+2,weeks=localeNumber(row[3])||0,licences=localeNumber(row[4])||0,simultaneous=localeNumber(row[5])||0;
      const total=isColpensiones?formulaCell(`D${rowNumber}-E${rowNumber}-F${rowNumber}`,weeks-licences-simultaneous):(localeNumber(row[6])??row[6]);
      return [row[0],row[1],localeNumber(row[2])??row[2],weeks,licences,simultaneous,total];
    })];
    let summarySheet=null;
    if(isColpensiones){
      summarySheet=[['Resumen de historia laboral',''],['Datos del afiliado',''],...client,['',''],['Datos de la resolución',''],...resolutionFields.map(([label,value])=>[label,value??'']),['',''],['Resumen de periodos 1.txt','']];
      const addFormula=(label,formula,cached,style=3)=>{summarySheet.push([label,formulaCell(formula,cached,style)]);return summarySheet.length;};
      addFormula('Periodos capturados',`COUNTA('1.txt'!A2:A${formulaEndRow})`,periods.length,4);
      const firstDate=periods.length?Math.min(...periods.map(row=>dateSerial(row[0]))):0,lastDate=periods.length?Math.max(...periods.map(row=>dateSerial(row[1]))):0;
      addFormula('Fecha inicial',`IF(COUNT('1.txt'!A2:A${formulaEndRow})=0,"",MIN('1.txt'!A2:A${formulaEndRow}))`,firstDate,1);
      addFormula('Fecha final',`IF(COUNT('1.txt'!B2:B${formulaEndRow})=0,"",MAX('1.txt'!B2:B${formulaEndRow}))`,lastDate,1);
      addFormula('Semanas brutas',`SUM('1.txt'!D2:D${formulaEndRow})`,periodSums[0]);
      addFormula('Licencias',`SUM('1.txt'!E2:E${formulaEndRow})`,periodSums[1]);
      addFormula('Semanas simultáneas',`SUM('1.txt'!F2:F${formulaEndRow})`,periodSums[2]);
      const capturedRow=addFormula('Semanas capturadas en 1.txt',`SUM('1.txt'!G2:G${formulaEndRow})`,periodSums[3]);
      const reportValue=localeNumber(summary.reportedWeeks);
      summarySheet.push(['Semanas reportadas en la historia',reportValue??'']);
      const reportedRow=summarySheet.length;
      if(reportValue!==null)addFormula('Diferencia frente a la historia (capturadas menos reportadas)',`B${capturedRow}-B${reportedRow}`,periodSums[3]-reportValue);
      const recognized=localeNumber(data.resolution?.weeks);
      summarySheet.push(['Semanas reconocidas en la resolución',recognized??'']);
      const recognizedRow=summarySheet.length;
      if(recognized!==null)addFormula('Diferencia frente a la resolución (capturadas menos reconocidas)',`B${capturedRow}-B${recognizedRow}`,periodSums[3]-recognized);
      if(data.weekComparison?.rows?.length){
        summarySheet.push(['',''],['Conciliación de semanas del PDF','','','',''],['Control','PDF / fórmula','Capturado','Diferencia','Resolución (semanas)']);
        for(const row of data.weekComparison.rows){
          const label=String(row[0]??''),isGrandTotal=/\[26\]|1\.txt final/i.test(label),expected=localeNumber(row[1]),captured=localeNumber(row[2]),diff=localeNumber(row[3]);
          if(isGrandTotal){
            const outputRow=summarySheet.length+1,formula=`SUM('1.txt'!G2:G${formulaEndRow})`;
            summarySheet.push([label,expected??'',formulaCell(formula,periodSums[3]),formulaCell(`C${outputRow}-B${outputRow}`,expected===null?0:periodSums[3]-expected),recognized??'']);
          }else summarySheet.push([label,expected??row[1]??'',captured??row[2]??'',diff??row[3]??'',/total/i.test(label)?(recognized??''):0]);
        }
      }
    }
    const sheets=isColpensiones?[['Resumen',summarySheet,{widths:[58,26,20,18,22],freezeHeader:false,numericColumns:[1,2,3,4]}],['0.txt',info,{widths:[42,68]}],['1.txt',detail,{periods:true,widths:[15,15,20,14,14,16,16],autoFilter:true}]]:[['Información 0.txt',info,{widths:[42,68]}],['Periodos 1.txt',detail,{periods:true,widths:[15,15,20,14,14,16,16],autoFilter:true}]];
    const contentOverrides=sheets.map((_,index)=>`<Override PartName="/xl/worksheets/sheet${index+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
    const sheetNodes=sheets.map(([name],index)=>`<sheet name="${escXml(name)}" sheetId="${index+1}" r:id="rId${index+1}"/>`).join('');
    const sheetRelationships=sheets.map((_,index)=>`<Relationship Id="rId${index+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index+1}.xml"/>`).join('');
    const sheetXml=sheets.map(([name,rows,options],index)=>[`xl/worksheets/sheet${index+1}.xml`,worksheet(rows,options)]);
    const files=[
      ['[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${contentOverrides}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
      ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>${sheetNodes}</sheets><calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>`],
      ['xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRelationships}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="3"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="#,##0.00"/><numFmt numFmtId="166" formatCode="#,##0.00"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF087F82"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
      ...sheetXml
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
