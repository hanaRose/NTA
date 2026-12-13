import { IRow } from './report';
import { ONBOARDING_CLUSTER_NAMES } from '../../services/onboarding/IOnboardingTaskMetrics';

// ZIP STORE keeps this small OOXML package independent of Node and external scripts.
function zip(files:Record<string,string>):ArrayBuffer {
  const encoder = new TextEncoder();
  const parts:Uint8Array[] = [];
  const directory:Uint8Array[] = [];
  let offset = 0;
  for (const name of Object.keys(files)) {
    const path = encoder.encode(name);
    const data = encoder.encode(files[name]);
    let crc = -1;
    for (let i=0;i<data.length;i++) {
      crc ^= data[i];
      for (let bit=0;bit<8;bit++) crc = (crc>>>1)^((crc&1)?0xedb88320:0);
    }
    const local = new Uint8Array(30+path.length);
    const h = new DataView(local.buffer);
    h.setUint32(0,0x04034b50,true);
    h.setUint16(4,20,true);
    h.setUint16(12,33,true);
    h.setUint32(14,~crc,true);
    h.setUint32(18,data.length,true);
    h.setUint32(22,data.length,true);
    h.setUint16(26,path.length,true);
    local.set(path,30);
    const entry = new Uint8Array(46+path.length);
    const d = new DataView(entry.buffer);
    d.setUint32(0,0x02014b50,true);
    d.setUint16(4,20,true);
    entry.set(local.subarray(4,30),6);
    d.setUint32(42,offset,true);
    entry.set(path,46);
    directory.push(entry);
    parts.push(local,data);
    offset += local.length+data.length;
  }
  const size = directory.reduce((sum,item)=>sum+item.length,0);
  const result = new ArrayBuffer(offset+size+22);
  const bytes = new Uint8Array(result);
  let pos = 0;
  for (const part of parts.concat(directory)) {
    bytes.set(part,pos);
    pos += part.length;
  }
  const end = new DataView(result,pos);
  end.setUint32(0,0x06054b50,true);
  end.setUint16(8,directory.length,true);
  end.setUint16(10,directory.length,true);
  end.setUint32(12,size,true);
  end.setUint32(16,offset,true);
  return result;
}

function column(n:number):string {
  let label = '';
  while (n>0) {
    n--;
    label = String.fromCharCode(65+n%26)+label;
    n = Math.floor(n/26);
  }
  return label;
}

function escapeText(value:string):string {
  // Match valid UTF-16 pairs first, then remove invalid XML code units.
  return value.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|[^\u0020-\uD7FF\uE000-\uFFFD\t\n\r]/g,
    part => part.length === 2 ? part : '')
    .replace(/_x([0-9a-f]{4})_/gi,'_x005F_x$1_')
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

export function workbook(rows:IRow[]):ArrayBuffer {
  const names = new Set<string>(ONBOARDING_CLUSTER_NAMES);
  rows.forEach(r=>r.clusterProgress.forEach(c=>names.add(c.name)));
  const clusters = Array.from(names);
  const titles = ['עובד','תפקיד','יחידה','תאריך קליטה','יום במסע','התקדמות','באיחור','מצב','הושלמו','סה״כ משימות',...clusters];
  const formats = new Set<number>();
  rows.forEach(r=>r.clusterProgress.forEach(c=>formats.add(c.totalTasks)));
  const totals = Array.from(formats);
  const xml = '<?xml version="1.0" encoding="UTF-8"?>';
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006/';
  const types = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const links = (items:string[][]):string=>xml+'<Relationships xmlns="'+pkg+'relationships">'+
    items.map(([type,target],i)=>`<Relationship Id="rId${i+1}" Type="${rel}/${type}" Target="${target}"/>`).join('')+'</Relationships>';
  const range = 'A1:'+column(titles.length)+(rows.length+1);
  const widths = [27,25,28,18,14,15,12,15,13,17];
  function line(index:number,values:(string|number)[],styles:number[]):string {
    return `<row r="${index}" ht="${index===1?28:21}" customHeight="1">`+values.map((v,i)=>{
      const ref = column(i+1)+index;
      const start = `<c r="${ref}" s="${styles[i] || 0}"`;
      return typeof v==='string' ? start+' t="inlineStr"><is><t xml:space="preserve">'+escapeText(v)+'</t></is></c>'
        : start+'><v>'+v+'</v></c>';
    }).join('')+'</row>';
  }
  const data = rows.map((r,i)=>{
    const [day,month,year] = r.date.split('.').map(Number);
    const serial = Date.UTC(year,month-1,day)/86400000+25569;
    const stats = clusters.map(name=>r.clusterProgress.find(c=>c.name===name));
    return line(i+2,[r.name,r.role,r.unit,serial,r.day,r.percent/100,r.overdueTaskCount,r.status,
      r.completedTasks,r.totalTasks,...stats.map(c=>c?c.completedTasks:'')],
      [0,0,0,2,0,3,0,0,0,0,...stats.map(c=>c?4+totals.indexOf(c.totalTasks):0)]);
  }).join('');
  const sheet = xml+`<worksheet xmlns="${ns}"><dimension ref="${range}"/>
    <sheetViews><sheetView rightToLeft="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
    <cols>${titles.map((_,i)=>`<col min="${i+1}" max="${i+1}" width="${widths[i]||21}" customWidth="1"/>`).join('')}</cols>
    <sheetData>${line(1,titles,titles.map(()=>1))}${data}</sheetData><autoFilter ref="${range}"/></worksheet>`;
  const styles = xml+`<styleSheet xmlns="${ns}">
    <numFmts count="${1+totals.length}"><numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>
    ${totals.map((n,i)=>`<numFmt numFmtId="${165+i}" formatCode="0&quot;/${n}&quot;"/>`).join('')}</numFmts>
    <fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Arial"/></font></fonts>
    <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF202858"/></patternFill></fill></fills>
    <borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="${4+totals.length}">${[0,0,164,9,...totals.map((_,i)=>165+i)].map((id,i)=>
      `<xf xfId="0" fontId="${i===1?1:0}" fillId="${i===1?2:0}" borderId="0" numFmtId="${id}" applyNumberFormat="1" applyFill="1" applyFont="1" applyAlignment="1"><alignment horizontal="${i===0?'right':'center'}" vertical="center"/></xf>`).join('')}</cellXfs>
    <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  return zip({
    '[Content_Types].xml':xml+`<Types xmlns="${pkg}content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="${types}sheet.main+xml"/>
      <Override PartName="/xl/styles.xml" ContentType="${types}styles+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${types}worksheet+xml"/></Types>`,
    '_rels/.rels':links([['officeDocument','xl/workbook.xml']]),
    'xl/workbook.xml':xml+`<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="התקדמות קליטה" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels':links([['worksheet','worksheets/sheet1.xml'],['styles','styles.xml']]),
    'xl/styles.xml':styles,
    'xl/worksheets/sheet1.xml':sheet
  });
}
