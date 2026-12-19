/* Descargas con el formato de siempre:
   - Cotización del ciclo: mismo diseño que la hoja «COT. CICLO (n)» de Cotizaciones a Proveedores.
   - Pedido de la semana: misma hoja «semana» del PLAN SIGATOKA (Pedido de productos para Control Sigatoka).
   - Menú «Descargar plan Sigatoka»: plan completo o pedido de una semana. */

/* ================= escritor mínimo de .xlsx con estilos ================= */
function nuevoLibro(){
 const fonts=['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'],fills=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>'],
  borders=['<border><left/><right/><top/><bottom/><diagonal/></border>'],fmts=[],xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'],idx={},hojas=[];
 const put=(arr,x)=>{let i=arr.indexOf(x);if(i<0){arr.push(x);i=arr.length-1}return i};
 const xe=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
 function estilo(e){if(!e)return 0;const k=JSON.stringify(e);if(idx[k]!=null)return idx[k];
  const f=put(fonts,`<font>${e.b?'<b/>':''}${e.i?'<i/>':''}${e.u?'<u/>':''}<sz val="${e.sz||11}"/><color rgb="${e.color||'FF000000'}"/><name val="Calibri"/><family val="2"/></font>`);
  const fi=e.fill?put(fills,`<fill><patternFill patternType="solid"><fgColor rgb="${e.fill}"/><bgColor indexed="64"/></patternFill></fill>`):0;
  const bd=e.bd||'';const lado=(n,c)=>bd.includes(c)?`<${n} style="${e.bs||'thin'}"><color auto="1"/></${n}>`:`<${n}/>`;
  const b=bd?put(borders,`<border>${lado('left','l')}${lado('right','r')}${lado('top','t')}${lado('bottom','b')}<diagonal/></border>`):0;
  let nf=0;if(e.fmt){const fx=fmts.indexOf(e.fmt);nf=164+(fx<0?(fmts.push(e.fmt)-1):fx)}
  const al=(e.h||e.v||e.wrap||e.shrink)?`<alignment${e.h?` horizontal="${e.h}"`:''} vertical="${e.v||'center'}"${e.wrap?' wrapText="1"':''}${e.shrink?' shrinkToFit="1"':''}/>`:'';
  xfs.push(`<xf numFmtId="${nf}" fontId="${f}" fillId="${fi}" borderId="${b}" xfId="0"${nf?' applyNumberFormat="1"':''} applyFont="1"${fi?' applyFill="1"':''}${b?' applyBorder="1"':''}${al?' applyAlignment="1">'+al+'</xf>':'/>'}`);
  return idx[k]=xfs.length-1}
 const colN=s=>{let n=0;for(const ch of s)n=n*26+ch.charCodeAt(0)-64;return n};
 const colL=n=>{let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=(n-m-1)/26}return s};
 const ser=iso=>{const[y,m,d]=String(iso).slice(0,10).split('-').map(Number);return Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/864e5)};
 function hoja(nombre){const H={nombre,celdas:{},merges:[],cols:{},altos:{},
  c(ref,v,e){const m=ref.match(/^([A-Z]+)(\d+)$/);const r=+m[2],cn=colN(m[1]);(H.celdas[r]=H.celdas[r]||{})[cn]={v,s:estilo(e)};return H},
  rc(r,cn,v,e){return H.c(colL(cn)+r,v,e)},
  m(rango,v,e){const[a,b]=rango.split(':');H.merges.push(rango);if(v!==undefined)H.c(a,v,e);
   if(e){const ma=a.match(/^([A-Z]+)(\d+)$/),mb=b.match(/^([A-Z]+)(\d+)$/);for(let r=+ma[2];r<=+mb[2];r++)for(let cc=colN(ma[1]);cc<=colN(mb[1]);cc++){const row=H.celdas[r]=H.celdas[r]||{};if(!row[cc])row[cc]={v:null,s:estilo(e)}}}return H},
  ancho(col,w){H.cols[typeof col==='number'?col:colN(col)]=w;return H},alto(r,h){H.altos[r]=h;return H}};hojas.push(H);return H}
 function xmlHoja(H){const rows=Object.keys(H.celdas).map(Number).sort((a,b)=>a-b);
  const cols=Object.keys(H.cols).map(Number).sort((a,b)=>a-b);
  let x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>';
  if(cols.length)x+='<cols>'+cols.map(c=>`<col min="${c}" max="${c}" width="${H.cols[c]}" customWidth="1"/>`).join('')+'</cols>';
  x+='<sheetData>';for(const r of rows){const row=H.celdas[r];x+=`<row r="${r}"${H.altos[r]?` ht="${H.altos[r]}" customHeight="1"`:''}>`;
   for(const cn of Object.keys(row).map(Number).sort((a,b)=>a-b)){const{v,s}=row[cn];const ref=colL(cn)+r;
    if(v==null||v==='')x+=`<c r="${ref}" s="${s}"/>`;
    else if(typeof v==='number'&&isFinite(v))x+=`<c r="${ref}" s="${s}"><v>${v}</v></c>`;
    else if(typeof v==='object'&&v.fecha)x+=`<c r="${ref}" s="${s}"><v>${ser(v.fecha)}</v></c>`;
    else if(typeof v==='object'&&v.f)x+=`<c r="${ref}" s="${s}"><f>${xe(v.f)}</f></c>`;
    else x+=`<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xe(v)}</t></is></c>`}
   x+='</row>'}
  x+='</sheetData>';if(H.merges.length)x+=`<mergeCells count="${H.merges.length}">`+H.merges.map(m=>`<mergeCell ref="${m}"/>`).join('')+'</mergeCells>';
  return x+'<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup orientation="landscape" fitToHeight="0"/></worksheet>'}
 async function blob(){await loadJs(LIB.zip);const z=new JSZip();
  z.file('[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${hojas.map((h,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`);
  z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${hojas.map((h,i)=>`<sheet name="${xe(h.nombre.slice(0,31))}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`);
  z.file('xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${hojas.map((h,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${hojas.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  hojas.forEach((h,i)=>z.file(`xl/worksheets/sheet${i+1}.xml`,xmlHoja(h)));
  z.file('xl/styles.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${fmts.length?`<numFmts count="${fmts.length}">${fmts.map((f,i)=>`<numFmt numFmtId="${164+i}" formatCode="${xe(f)}"/>`).join('')}</numFmts>`:''}<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
 return{hoja,blob,colL,colN}}
function guardarBlob(b,nombre){const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=nombre;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000)}

/* colores del tema de Office que usan los Excel originales */
const COL={azul:'FF9DC3E6',azulc:'FFD9E1F2',azulu:'FFB4C6E7',verde:'FFC5E0B4',verdeo:'FFA9D08E',salmon:'FFFBE5D6',amarillo:'FFFFFF00',rojo:'FFED0000',gris:'FFBFBFBF',verdet:'FF92D050'};
const F_USD='_-"$"* #,##0.00_-;\\-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-',F_2='0.00',F_2b='#,##0.00_);\\(#,##0.00\\);\\-_)',F_0b='#,##0_);\\(#,##0\\);\\-_)',F_1b='#,##0.0_);\\(#,##0.0\\);\\-_)',F_FECHA='dd/mm/yyyy;;\\-_)';

/* ================= cotización del ciclo (diseño de «COT. CICLO (n)») ================= */
const ORDEN_HAC=['PORVENIR','PREVISORA 1-2','PREVISORA 3','FRUTA DE PAN','PAULITA','M. AUXILIADORA','SAN JUAN 3','SAN JUAN 2'];
const NOM_HAC={'M. AUXILIADORA':'MA. AUXILIADORA'};
function precioDe(c,k,p){const w=k.winP(p.id);if(w)return w;return esAceite(p)?num((c.operacion||{}).aceite):0}
async function cotizacionXlsx(c){const k=calc(c);const L=nuevoLibro();const H=L.hoja(`COT. CICLO (${c.ciclo})`);const cl=L.colL;
 const H_=[...(c.haciendas||[])].filter(h=>num(h.hasTotal)).sort((a,b)=>{const ia=ORDEN_HAC.indexOf(a.nombre),ib=ORDEN_HAC.indexOf(b.nombre);return(ia<0?99:ia)-(ib<0?99:ib)});
 const ult=(a,b)=>esAceite(a)-esAceite(b);const PA=c.productos.filter(p=>p.avion).sort(ult),PD=c.productos.filter(p=>p.dron).sort(ult);
 const cA=5,cOpA=cA+PA.length,cD=cOpA+1,cOpD=cD+PD.length,cTot=cOpD+1,cSg=cTot+1;
 const bd='lrtb',hb={b:true,sz:9,h:'center',bd},nomP=p=>p.nombre,uni=p=>/GL/i.test(p.u)?'GL':'LT';
 H.ancho('A',20).ancho('B',10).ancho('C',9).ancho('D',9);for(let i=cA;i<=cOpD;i++)H.ancho(i,13);H.ancho(cTot,15).ancho(cSg,15);
 H.m(`A1:${cl(cOpD)}2`,`VIESFRUT S.A - FRUTESCA SIGATOKA CICLO ${c.ciclo} - ${c.anio}`,{b:true,sz:16,h:'center',bd});
 H.m(`A3:D3`,null,{bd:'lrt'});
 H.m(`${cl(cA)}3:${cl(cOpA)}3`,'APLICACIÓN CON AVION',hb);H.m(`${cl(cD)}3:${cl(cOpD)}3`,'APLICACIÓN CON DRONE',hb);
 H.m('A4:D6','PRODUCTOS',{b:true,sz:9,h:'center',fill:COL.azul,bd});
 const bloque=(P,c0,cOp,modo)=>{P.forEach((p,i)=>{const cc=c0+i;
   if(!esAceite(p))H.rc(4,cc,p.ing||'',{b:true,sz:9,h:'center',fill:COL.azul,bd,wrap:true});H.rc(5,cc,nomP(p),{b:true,sz:10,h:'center',bd,wrap:true});
   H.rc(6,cc,precioDe(c,k,p),{b:true,color:COL.rojo,fmt:F_USD,bd});H.rc(7,cc,uni(p),{b:true,sz:9,h:'center',bd:'lrt'});
   H.rc(8,cc,num(p.dosis),{b:true,u:true,sz:10,h:'center',fill:COL.amarillo,fmt:uni(p)==='GL'?'0.0':'0.000',bd:'lrb'})});
  const iA=P.findIndex(esAceite);if(iA>=0)H.m(`${cl(c0+iA)}4:${cl(cOp)}4`,'OPERACIÓN',{b:true,sz:9,h:'center',fill:COL.azul,bd});else H.rc(4,cOp,'OPERACIÓN',{b:true,sz:9,h:'center',fill:COL.azul,bd});H.rc(5,cOp,modo==='avion'?'AVION':'DRONE',{b:true,sz:10,h:'center',bd});
  H.rc(6,cOp,num((c.operacion||{})[modo]),{b:true,color:COL.rojo,fmt:F_USD,bd});H.rc(7,cOp,'',{bd:'lrt'});H.rc(8,cOp,'',{bd:'lrb'})};
 bloque(PA,cA,cOpA,'avion');bloque(PD,cD,cOpD,'dron');
 H.m('A7:A8','HCDA',{b:true,u:true,i:true,sz:9,h:'center',bd});H.m('B7:D7','HA',{b:true,u:true,i:true,sz:9,h:'center',bd});
 H.c('B8','AREA FUMIGACIO',{sz:8,h:'center',bd,wrap:true});H.c('C8','DRONE',{b:true,sz:9,h:'center',fill:COL.amarillo,bd});H.c('D8','AVION',{b:true,sz:9,h:'center',fill:COL.amarillo,bd});
 H.rc(8,cTot,'COSTO TOTAL',{sz:9});H.rc(8,cSg,'COSTO SIGATOKA',{sz:9});H.alto(4,30).alto(5,30).alto(1,18).alto(2,18);
 let r=9;const tot={};const emp={};const nE={sz:12,h:'center',fmt:F_2,bd};
 for(const h of H_){const av=num(h.hasAvion),dr=num(h.hasDron),area=num(h.hasTotal);let costo=0;
  H.rc(r,1,NOM_HAC[h.nombre]||h.nombre,{b:true,sz:11,h:'center',bd});H.rc(r,2,area,nE);H.rc(r,3,dr||null,nE);H.rc(r,4,av||null,nE);
  const fila=(P,c0,cOp,ha,modo)=>{P.forEach((p,i)=>{const q=ha&&aplica(p,h,modo)?ha*num(p.dosis):null;H.rc(r,c0+i,q,nE);if(q){tot[c0+i]=(tot[c0+i]||0)+q;costo+=q*precioDe(c,k,p)}});
   H.rc(r,cOp,ha||null,nE);if(ha){tot[cOp]=(tot[cOp]||0)+ha;costo+=ha*num((c.operacion||{})[modo])}};
  fila(PA,cA,cOpA,av,'avion');fila(PD,cD,cOpD,dr,'dron');
  tot[2]=(tot[2]||0)+area;tot[3]=(tot[3]||0)+dr;tot[4]=(tot[4]||0)+av;
  H.rc(r,cTot,costo,{fmt:F_USD});H.rc(r,cSg,area?costo/area:0,{fmt:F_USD});
  const e=(hacDef(h.nombre)||{}).emp||'VIESFRUT';emp[e]=emp[e]||{t:0,ha:0};emp[e].t+=costo;emp[e].ha+=area;H.alto(r,20);r++}
 H.rc(r,1,'TOTAL',{b:true,sz:11,h:'center',bd});for(let cc=2;cc<=cOpD;cc++){const v=tot[cc]||0;const primero=cc===cA||cc===cD;
  H.rc(r,cc,v||null,{b:true,sz:12,h:'center',fmt:cc===cOpA||cc===cOpD?F_USD:F_2,bd,fill:primero?COL.salmon:undefined})}H.alto(r,20);
 const rT=r;r+=2;let gran=0;
 const precioCol={};PA.forEach((p,i)=>precioCol[cA+i]=precioDe(c,k,p));PD.forEach((p,i)=>precioCol[cD+i]=precioDe(c,k,p));precioCol[cOpA]=num((c.operacion||{}).avion);precioCol[cOpD]=num((c.operacion||{}).dron);
 for(let cc=cA;cc<=cOpD;cc++){const v=(tot[cc]||0)*(precioCol[cc]||0);gran+=v;H.rc(r,cc,v,{sz:9,fmt:F_USD})}
 H.rc(r,cTot,gran,{b:true,fmt:F_USD,fill:COL.verdet});
 let rb=r+2;for(const e of Object.keys(emp)){const x=emp[e];
  H.rc(rb,cTot-1,e,{b:true,sz:10,h:'right'});H.rc(rb,cTot,'Total',{h:'center',fill:COL.verdeo,bd});H.rc(rb,cTot+1,'Has',{h:'center',fill:COL.verdeo,bd});H.rc(rb,cTot+2,'Costo ha',{h:'center',fill:COL.verdeo,bd});
  H.rc(rb+1,cTot,x.t,{h:'center',fill:COL.verdeo,bd,fmt:'#,##0.00'});H.rc(rb+1,cTot+1,x.ha,{h:'center',fill:COL.verdeo,bd,fmt:'#,##0.00'});H.rc(rb+1,cTot+2,x.ha?x.t/x.ha:0,{h:'center',fill:COL.verdeo,bd,fmt:'#,##0.000'});rb+=3}
 H.ancho(cTot+2,13);
 /* cantidades a comprar por razón social, con el saldo de bodega */
 let rq=r+2;const P=c.productos.filter(p=>!esAceite(p));
 for(const p of P)for(const e of EMPS()){const nec=k.tot[p.id].emp[e]||0;if(!nec)continue;const sal=saldoDe(c,p.id,e),ped=aPedir(c,k,p,e);const U=uni(p)==='GL'?'GALONES':'LITROS';
  H.rc(rq,cA,p.nombre,{b:true,sz:10,h:'center'});H.rc(rq,cA+1,nec,{sz:11,h:'center',fmt:'#,##0.00'});H.rc(rq,cA+2,U,{sz:8,h:'center'});H.rc(rq,cA+3,e,{b:true,sz:11,h:'center'});
  H.m(`${cl(cA+4)}${rq}:${cl(cA+8)}${rq}`,sal?`Saldo en BC ${f1(sal)} ${uni(p)==='GL'?'GLS':'LTRS'} / ${f1(ped)} ${U} COMPRAR`:`Comprar ${f1(ped)} ${U}`,{sz:11,h:'center'});rq++}
 guardarBlob(await L.blob(),`COT CICLO ${c.ciclo} ${c.anio}.xlsx`)}

/* ================= pedido de la semana (hoja «semana» del plan) ================= */
const SECTORES=[['Porvenir','PORVENIR'],['Previ 1&2_avion','PREVI 1&2_avion'],['Previ 1&2_drone','PREVI 1&2_drone'],['Previsora3','PREVISORA3'],['F. De Pan_avion','F. DE PAN_avion'],['F. De Pan_drone','F. DE PAN_drone'],['Paulita','PAULITA'],['Ma. Auxiliadora','MA. AUXI'],['San Juan_avion 3','SAN JUAN_avion (3)'],['San Juan_drone 3','SAN JUAN_drone (3)'],['San Juan 2 FRUTESCA','SAN JUAN_avion (2)']];
const SLOTCOL={8:9,10:11,12:13,14:15,16:17,18:19,20:21,23:23,25:25,27:27,29:29,31:31};
const anioDe=f=>+String(f||'').slice(0,4);
function filasDelPlan(){const L=[];for(const c of Object.values(ciclos)){if(!c||c.borrado||!['aprobado','excel','fumigado'].includes(c.estado))continue;const fu=c.fumigado||{};
  const semC=+isoWeek(c.fecha),anioC=anioDe(c.fecha);
  for(const f of filasPlan(c).out){const fecha=(fu[f.hoja]||{}).fecha||f.fecha;L.push(Object.assign({},f,{fecha,c,semC,anioC}))}}return L}
/* la semana del pedido es la semana en que arranca el ciclo: así entra el ciclo completo (todas las hectáreas) */
function semanasDisponibles(){const s={};for(const f of filasDelPlan()){const k=f.anioC+'-'+String(f.semC).padStart(2,'0');s[k]=1}return Object.keys(s).sort().reverse()}
/* precios reales: el ganador aprobado; si el ciclo vino importado sin precio, el valor real que tenía el PLAN SIGATOKA */
let BASE=null;const nrm=x=>String(x||'').toLowerCase().normalize('NFD').replace(/[^a-z0-9 ]/g,' ').trim();
async function cargarBase(){if(BASE)return BASE;try{BASE=await (await dbxDown('/sigatoka/plan/dashboard-base.json')).json()}catch(e){BASE={series:[],rows:[]}}return BASE}
function precioReal(c,k,pd,nombrePlan){const pr=precioDe(c,k,pd);if(pr||!BASE)return pr;const dos=num(pd.dosis);if(!dos)return 0;
 const w=nrm(nombrePlan||pd.plan||pd.nombre).split(' ')[0];const sr=BASE.series||[];let u=0,q=0;
 for(const x of BASE.rows||[]){if(x[2]!==String(c.ciclo)||sr[x[0]]!=='Real '+c.anio||x[6])continue;if(!nrm(x[5]).startsWith(w))continue;u+=num(x[8]);q+=num(x[7])*dos}
 return q?Math.round(u/q*100)/100:0}
/* Semana elegida: igual que la hoja «semana» del PLAN SIGATOKA, por cada pestaña la fila cuya fecha cae en esa semana
   (pueden ser de ciclos distintos; si hay dos en la misma semana, la primera, como el Excel). Sin fumigación esa semana: «-». */
async function armarSemana(semana,anio){await cargarBase();const todas=filasDelPlan();
 const en=todas.filter(f=>+isoWeek(f.fecha)===+semana&&anioDe(f.fecha)===+anio);
 if(!en.length)throw new Error(`No hay fumigaciones en el plan para la semana ${semana} de ${anio}`);
 const porHoja={};for(const f of en){const o=porHoja[f.hoja];if(!o||f.fecha<o.fecha||(f.fecha===o.fecha&&f.ciclo<o.ciclo))porHoja[f.hoja]=f}
 const de=Object.values(porHoja);const cics=[...new Set(de.map(f=>f.ciclo))].sort((a,b)=>a-b);const c0={ciclo:cics.join(' y ')};
 /* filas por sector */
 const det=SECTORES.map(([nom,hoja],i)=>{const f=porHoja[hoja];if(!f)return{nom,hoja,n:i+1};
  const prev=todas.filter(x=>x.hoja===hoja&&x.fecha<f.fecha).sort((a,b)=>a.fecha<b.fecha?1:-1)[0];
  const dias=prev?Math.round((new Date(f.fecha)-new Date(prev.fecha))/864e5):null;
  const usado={},slots=[];const k=calc(f.c);
  for(const p of f.productos){const col=[...(SLOTS[p.cat]||[]),...SLOTS.foliar].find(x=>!usado[x]);if(!col)continue;usado[col]=1;
   const pd=f.c.productos.find(x=>x.id===p.pid)||{};slots.push({col:SLOTCOL[col],nombre:p.nombre,dosis:p.dosis,precio:precioReal(f.c,k,pd,p.nombre)})}
  const serv=num((f.c.operacion||{})[f.modo==='Avión'?'avion':'dron']);
  return{nom,hoja,n:i+1,f,dias,slots,serv,haT:serv+slots.reduce((a,x)=>a+x.dosis*x.precio,0)}});
 const tot={area:0,Avión:0,Drone:0};let fmax='';for(const d of det)if(d.f){tot.area+=d.f.area;tot[d.f.modo]=(tot[d.f.modo]||0)+d.f.area;if(d.f.fecha>fmax)fmax=d.f.fecha}
 return{todas,de,det,tot,fmax,c0,cics}}
async function pedidoSemanaXlsx(semana,anio){const{det,tot,fmax,c0}=await armarSemana(semana,anio);
 const L=nuevoLibro();const H=L.hoja('semana');const cl=L.colL;
 const n10={sz:10},hd={b:true,sz:10,h:'center',fill:COL.verde,bd:'tb'},barra={b:true,sz:10,fill:COL.verdeo,bd:'tb'};
 H.ancho('A',4.7).ancho('B',20).ancho('C',9).ancho('D',10).ancho('E',6).ancho('F',6).ancho('G',11).ancho('H',8);for(let i=9;i<=31;i++)H.ancho(i,i%2?16:8);
 H.c('A3','VIESFRUT S.A',{b:true}).c('A4','Pedido de productos para Control Sigatoka',{b:true});
 H.c('B6','Semana',{b:true,sz:10,h:'center',bd:'tb'}).c('C6',+semana,{b:true,sz:10,h:'center',bd:'tb'}).c('D6',+anio,{b:true,sz:10,h:'center',bd:'tb'}).c('E6',(c0.ciclo.includes(' y ')?'Ciclos ':'Ciclo ')+c0.ciclo,{b:true,sz:10});

 H.m('B8:C8','Fecha aplicación',hd).c('D8','Area (ha)',hd).c('M8','Servicio',hd).c('N8','Area (ha)',hd).c('O8','Dist %',hd);
 H.m('B9:C9',fmax?{fecha:fmax}:null,{sz:10,h:'center',fmt:F_FECHA}).c('D9',tot.area,{sz:10,fmt:F_2b});
 [['Avión',9],['Drone',10],['B. Mochila',11]].forEach(([s,rr])=>{H.c('M'+rr,s,{sz:10,h:'center'}).c('N'+rr,tot[s]||0,{sz:10,fmt:F_2b}).c('O'+rr,tot.area?(tot[s]||0)/tot.area:0,{sz:10,fmt:'0%'})});
 H.c('D12',tot.area,{sz:10,fmt:F_2b,fill:COL.salmon,bd:'tb'});
 const enc=(rr,titulo,cab,uni)=>{H.m(`A${rr}:F${rr}`,titulo,barra);const r2=rr+1;
  cab.forEach(([col,t,u])=>H.c(col+r2,t,{b:true,sz:10,h:'center',fill:u?COL.azulu:COL.verde,bd:'tb',wrap:true}));H.alto(r2,30);return r2+1};
 const nombresCab=[['I','Fungicida 1'],['K','Fungicida 2'],['M','Bioestimulante'],['O','Microelemento'],['Q','Microelemento'],['S','Aceite Agricola'],['U','Coadyudante'],['W','Foliar 1'],['Y','Foliar 2'],['AA','Foliar 3'],['AC','Foliar 4'],['AE','Foliar 5']];
 /* SUPERFICIE & DOSIS / HA */
 let r=enc(14,'SUPERFICIE & DOSIS/ HA',[['A','N°'],['B','Finca'],['C','Servicio'],['D','Area (ha)'],['E','Sem apl'],['F','Ciclo'],['G','Fecha'],['H','Días Ciclo'],...nombresCab.flatMap(([c0,t])=>[[c0,t],[cl(L.colN(c0)+1),c0==='S'?'Dosis gl/ha':'Dosis (lt/ha)']])]);
 for(const d of det){const f=d.f;const ult=d.n===SECTORES.length;const b=ult?'b':'';
  H.c('A'+r,d.n,{sz:10,h:'center',bd:b}).c('B'+r,d.nom,{sz:10,bd:b}).c('C'+r,f?f.modo:'-',{sz:10,h:'center',bd:b}).c('D'+r,f?f.area:0,{sz:10,h:'center',fmt:F_2b,bd:b})
   .c('E'+r,f?+isoWeek(f.fecha):'-',{sz:10,h:'center',fmt:F_0b,bd:b}).c('F'+r,f?f.ciclo:0,{sz:10,h:'center',fmt:F_0b,bd:b}).c('G'+r,f?{fecha:f.fecha}:'-',{sz:10,h:'center',fmt:F_FECHA,bd:b}).c('H'+r,d.dias==null?0:d.dias,{sz:10,h:'center',fmt:F_0b,bd:b});
  for(const[c0]of nombresCab){const cn=L.colN(c0);const s=(d.slots||[]).find(x=>x.col===cn);H.rc(r,cn,s?s.nombre:0,{sz:10,h:'center',fmt:F_0b,bd:'l'+b,shrink:true});H.rc(r,cn+1,s?s.dosis:0,{sz:10,h:'right',fmt:c0==='S'?F_1b:F_2b,bd:'r'+b})}
  r++}
 H.c('D'+r,tot.area,{sz:10,h:'right',fmt:F_2b,fill:COL.salmon,bd:'b'});
 /* CANTIDADES TOTALES */
 const cabEn=[['I','Plague Control 1'],['K','Plague Control 2'],['M','Biostim 1'],['O','Biostim 2'],['Q','Microelem'],['S','Agricultural oil'],['U','Coadyuvant'],['W','Foliar 1'],['Y','Foliar 2'],['AA','Foliar 3'],['AC','Foliar 4'],['AE','Foliar 5']];
 const tabla=(r0,titulo,unidad,valor,fmtv)=>{let rr=enc(r0,titulo,[['A','N°'],['B','Sector'],['C',''],['D',''],['E',''],['F',''],['G','Date'],['H','Cycle days'],...cabEn.flatMap(([c0,t])=>[[c0,t],[cl(L.colN(c0)+1),unidad(c0),1]])]);
  const sum={};for(const d of det){const f=d.f;H.c('A'+rr,d.n,{sz:10,h:'center'}).c('B'+rr,d.nom,{sz:10});for(const cc of['C','D','E','F'])H.c(cc+rr,null,{fill:COL.gris});
   H.c('G'+rr,f?{fecha:f.fecha}:0,{sz:10,h:'center',fmt:F_FECHA}).c('H'+rr,d.dias==null?0:d.dias,{sz:10,h:'center',fmt:F_0b});
   for(const[c0]of cabEn){const cn=L.colN(c0);const s=(d.slots||[]).find(x=>x.col===cn);H.rc(rr,cn,s?s.nombre:'-',{sz:10,h:'center',bd:'l',shrink:true});const v=s?valor(s,f):0;H.rc(rr,cn+1,v,{sz:10,h:'right',fmt:fmtv,bd:'r'});sum[cn+1]=(sum[cn+1]||0)+v}rr++}
  return{rr,sum}};
 let t1=tabla(r+3,'CANTIDADES TOTALES',c0=>c0==='S'?'gl':'lt',(s,f)=>s.dosis*f.area,F_2b);
 H.m(`A${t1.rr}:B${t1.rr}`,'TOTAL',{b:true,sz:10,h:'center'});for(const cn in t1.sum)H.rc(t1.rr,+cn,t1.sum[cn],{b:true,sz:10,h:'right',fmt:F_2b,bd:'t'});
 const t2=tabla(t1.rr+2,'COSTO UNITARIO PRODUCTOS',c0=>c0==='S'?'$/gl':'$/lt',s=>s.precio,F_2b);
 /* COSTO TOTAL / HECTÁREA TRATADA */
 const r3=t2.rr+2;H.m(`A${r3}:F${r3}`,'COSTO TOTAL / HECTAREA TRATADA',barra);const rh=r3+1;const azH={b:true,sz:10,h:'center',fill:COL.azulu,bd:'tb',wrap:true},vH={b:true,sz:10,h:'center',fill:COL.verde,bd:'tb',wrap:true};
 H.c('A'+rh,'N°',vH).c('B'+rh,'Sector',vH).c('C'+rh,'$/ha total',azH).c('D'+rh,'Area (ha)',vH).c('E'+rh,'',vH).c('F'+rh,'$/ha serv',vH).c('G'+rh,'Date',vH).c('H'+rh,'Cycle days',vH);
 for(const[c0,t]of cabEn){const cn=L.colN(c0);H.rc(rh,cn,t,vH);H.rc(rh,cn+1,'$/ha',azH)}H.alto(rh,30);
 let rr3=rh+1,sumHa=0,sumC=0;
 for(const d of det){const f=d.f;H.c('A'+rr3,d.n,{sz:10,h:'center'}).c('B'+rr3,d.nom,{sz:10}).c('C'+rr3,f?d.haT:0,{sz:10,h:'right',fmt:F_2b}).c('D'+rr3,f?f.area:0,{sz:10,h:'right',fmt:F_2b}).c('E'+rr3,null,{fill:COL.gris})
   .c('F'+rr3,f?d.serv:0,{sz:10,h:'right',fmt:F_2b}).c('G'+rr3,f?{fecha:f.fecha}:0,{sz:10,h:'center',fmt:F_FECHA}).c('H'+rr3,d.dias==null?0:d.dias,{sz:10,h:'center',fmt:F_0b});
  if(f){sumHa+=f.area;sumC+=f.area*d.haT}
  for(const[c0]of cabEn){const cn=L.colN(c0);const s=(d.slots||[]).find(x=>x.col===cn);H.rc(rr3,cn,s?s.nombre:'-',{sz:10,h:'center',bd:'l',shrink:true});H.rc(rr3,cn+1,s?s.dosis*s.precio:0,{sz:10,h:'right',fmt:F_2b,bd:'r'})}rr3++}
 H.c('C'+rr3,sumHa?sumC/sumHa:0,{sz:10,h:'right',fmt:F_2b,fill:COL.salmon,bd:'b'}).c('D'+rr3,sumHa,{sz:10,h:'right',fmt:F_2b,fill:COL.salmon,bd:'b'});
 H.c('B'+(rr3+1),'Costo total de la semana',{b:true,sz:10}).c('D'+(rr3+1),sumC,{b:true,sz:10,h:'right',fmt:F_USD});
 guardarBlob(await L.blob(),`Pedido Sigatoka semana ${semana}-${anio}.xlsx`)}

/* ================= menú «Descargar plan Sigatoka» ================= */
/* ---- ver la semana en pantalla, para hacer captura y mandarla al grupo ---- */
function verSemana(semana,anio){return armarSemana(semana,anio).then(({det,tot,cics})=>{
 const fs=det.filter(d=>d.f);const fechas=fs.map(d=>d.f.fecha).sort();const rango=fechas.length?(fechas[0]===fechas[fechas.length-1]?fdl(fechas[0]):fdl(fechas[0])+' al '+fdl(fechas[fechas.length-1])):'';
 const n2=v=>Number(v).toLocaleString('es-EC',{minimumFractionDigits:2,maximumFractionDigits:2});
 const fd=f=>{const[y,m,d]=String(f).slice(0,10).split('-');return d+'/'+m+'/'+y};
 /* columnas de productos como la hoja «semana»: siempre fungicidas, bioestimulante, aceite y coadyuvante; micro y foliares si se usan */
 const COLS=[[9,'Fungicida 1','lt/ha'],[11,'Fungicida 2','lt/ha'],[13,'Bioestimulante','lt/ha'],[15,'Microelemento','lt/ha'],[17,'Microelemento','lt/ha'],[19,'Aceite agrícola','gl/ha'],[21,'Coadyuvante','lt/ha'],[23,'Foliar 1','lt/ha'],[25,'Foliar 2','lt/ha'],[27,'Foliar 3','lt/ha'],[29,'Foliar 4','lt/ha'],[31,'Foliar 5','lt/ha']];
 const usada=c=>[9,11,13,19,21].includes(c)||fs.some(d=>d.slots.some(x=>x.col===c));const cols=COLS.filter(x=>usada(x[0]));
 const prod={};for(const d of fs)for(const x of d.slots){const k=x.nombre;prod[k]=prod[k]||{nombre:k,dosis:new Set(),q:0,u:x.col===19?'gl':'lt'};prod[k].q+=x.dosis*d.f.area;prod[k].dosis.add(x.dosis)}
 const html=`<div class="vsHoja"><div class="vsCab"><div><b>VIESFRUT S.A · FRUTESCA</b><span>Pedido de productos para Control Sigatoka</span></div><div class="vsSem">Semana ${+semana} · ${+anio}<small>${cics.length>1?'Ciclos':'Ciclo'} ${esc(cics.join(' y '))} · ${esc(rango)}</small></div></div>
 <div class="vsKpi"><div><small>Área total de la semana</small><b>${n2(tot.area)} ha</b></div><div><small>Avión</small><b>${n2(tot['Avión']||0)} ha</b></div><div><small>Drone</small><b>${n2(tot.Drone||0)} ha</b></div></div>
 <div class="vsScroll"><table class="vsT"><thead><tr><th>N°</th><th class="l">Finca</th><th>Servicio</th><th>Área (ha)</th><th>Sem apl</th><th>Ciclo</th><th>Fecha</th><th>Días ciclo</th>${cols.map(x=>`<th>${x[1]}</th><th class="dos">Dosis<br>${x[2]}</th>`).join('')}</tr></thead><tbody>
 ${det.map(d=>{const f=d.f;if(!f)return `<tr class="vsNo"><td>${d.n}</td><td class="l">${esc(d.nom)}</td><td>-</td><td>-</td><td>-</td><td>-</td><td>-</td><td>-</td>${cols.map(()=>'<td>-</td><td class="dos">-</td>').join('')}</tr>`;
  return `<tr><td>${d.n}</td><td class="l"><b>${esc(d.nom)}</b></td><td>${esc(f.modo)}</td><td>${n2(f.area)}</td><td>${isoWeek(f.fecha)}</td><td>${esc(f.ciclo)}</td><td>${fd(f.fecha)}</td><td>${d.dias==null?'-':d.dias}</td>${cols.map(x=>{const sl=d.slots.find(y=>y.col===x[0]);return sl?`<td>${esc(sl.nombre)}</td><td class="dos">${x[0]===19?Number(sl.dosis).toFixed(1).replace('.',','):n2(sl.dosis)}</td>`:'<td>-</td><td class="dos">-</td>'}).join('')}</tr>`}).join('')}
 <tr class="vsTot"><td></td><td class="l">TOTAL</td><td></td><td>${n2(tot.area)}</td><td colspan="${4+cols.length*2}"></td></tr></tbody></table></div>
 <h4>Cantidades totales</h4><table class="vsT vsQ"><thead><tr><th class="l">Producto</th><th>Dosis/ha</th><th>Cantidad</th></tr></thead><tbody>
 ${Object.values(prod).map(x=>`<tr><td class="l"><b>${esc(x.nombre)}</b></td><td>${[...x.dosis].map(n2).join(' / ')} ${x.u}</td><td><b>${n2(x.q)} ${x.u}</b></td></tr>`).join('')}</tbody></table></div>`;
 let o=document.getElementById('vsOver');if(!o){o=document.createElement('div');o.id='vsOver';document.body.appendChild(o)}
 o.innerHTML=`<div class="vsBar"><span>Haga una captura de pantalla y envíela al grupo</span><button type="button" class="btn ghost sm" id="vsCerrar">✕ Cerrar</button></div><div class="vsStage">${html}</div>`;o.hidden=false;
 /* siempre en una sola pantalla: el cuadro se achica o se agranda para caber entero, sin barras de desplazamiento */
 const fit=()=>{const st=o.querySelector('.vsStage'),hj=o.querySelector('.vsHoja');if(!st||!hj||o.hidden)return;hj.style.transform='translateX(-50%)';
  const s=Math.min(st.clientWidth/hj.offsetWidth,st.clientHeight/hj.offsetHeight,1.6);hj.style.transform=`translateX(-50%) scale(${s})`};
 fit();requestAnimationFrame(fit);window.removeEventListener('resize',verSemana._fit||(()=>{}));verSemana._fit=fit;window.addEventListener('resize',fit);
 document.getElementById('vsCerrar').onclick=()=>{o.hidden=true}})}
(function(){const st=document.createElement('style');st.textContent=`#vsOver{position:fixed;inset:0;z-index:9999;background:#eef2ea;overflow:hidden;display:flex;flex-direction:column;padding:10px;color:#14261a;font-family:Inter,system-ui,sans-serif}#vsOver[hidden]{display:none}
.vsBar{display:flex;justify-content:space-between;align-items:center;gap:10px;width:100%;margin:0 0 8px;font-size:13px;color:#4b5d50}.vsBar .btn{color:#14261a;border-color:#9fb3a3}
.vsStage{flex:1;position:relative;overflow:hidden;min-height:0}.vsHoja{position:absolute;left:50%;top:0;width:max-content;transform-origin:top center;background:#fff;border-radius:14px;padding:18px;box-shadow:0 2px 14px rgba(0,0,0,.08)}
.vsCab{display:flex;justify-content:space-between;align-items:flex-start;gap:10px;border-bottom:3px solid #70ad47;padding-bottom:10px;margin-bottom:12px}.vsCab b{display:block;font-size:18px}.vsCab span{color:#4b5d50;font-size:13px}
.vsSem{background:#1d4a2c;color:#fff;border-radius:10px;padding:8px 14px;font-weight:800;font-size:20px;text-align:right}.vsSem small{display:block;font-weight:500;font-size:12px;opacity:.85}
.vsKpi{display:flex;gap:10px;margin-bottom:12px;flex-wrap:wrap}.vsKpi div{flex:1;min-width:120px;background:#e2efda;border-radius:10px;padding:8px 12px}.vsKpi small{display:block;color:#4b5d50;font-size:12px}.vsKpi b{font-size:18px}
.vsScroll{overflow:visible;margin-bottom:12px}.vsT{width:auto;border-collapse:collapse;font-size:11.5px;line-height:1.25;margin-bottom:12px;border:1px solid #7fa37a;font-variant-numeric:tabular-nums}.vsScroll .vsT{margin-bottom:0}.vsT th{background:#1d4a2c;color:#fff;padding:5px 7px;font-weight:600;font-size:11px;border:1px solid #4f7a5a;white-space:normal;vertical-align:middle;max-width:90px}.vsT th.dos{background:#2f6b45;font-size:10px;max-width:44px}.vsT td{padding:3px 7px;border:1px solid #d4e0d1;text-align:center;white-space:nowrap}.vsT tbody tr:nth-child(even) td{background:#f5f9f3}.vsT td.dos{text-align:right;color:#1f3d8a;font-weight:600;background:#eef3fb}.vsT tbody tr:nth-child(even) td.dos{background:#e6edf8}.vsT .l{text-align:left}.vsNo td{color:#b0bab2!important}.vsT tr.vsTot td{background:#fbe5d6!important;font-weight:800;border-top:2px solid #c9a58c}.vsQ{max-width:520px}.vsT .l{text-align:left}.vsTot td{background:#fbe5d6;font-weight:800}
#vsOver h4{margin:6px 0 6px;font-size:14px;background:#a9d08e;padding:5px 8px;border-radius:6px}`;document.head.appendChild(st)})();
document.addEventListener('click',e=>{const b=e.target.closest&&e.target.closest('#bVerSem');if(!b)return;
 const w=+(document.querySelector('#selSemN')||{}).value,a=+(document.querySelector('#selAnio')||{}).value;const no=document.getElementById('dlgNo');if(no)no.click();
 verSemana(w,a).catch(x=>toast(String(x.message).slice(0,160),true))});
async function abrirDescarga(){const hoy=new Date().toISOString().slice(0,10);const anios=[...new Set(Object.values(ciclos).filter(c=>c&&!c.borrado).map(c=>+c.anio).concat([+hoy.slice(0,4)]))].sort((a,b)=>b-a);
 const wHoy=+isoWeek(hoy);
 const html=`<h3>Descargar plan Sigatoka</h3>
 <label class="fum"><input type="radio" name="tDesc" value="plan" checked><span><b>Plan completo</b><small>El Excel PLAN SIGATOKA con todas las pestañas, el mismo formato de siempre.</small></span></label>
 <label class="fum"><input type="radio" name="tDesc" value="sem"><span><b>Pedido de la semana</b><small>La hoja «Pedido de productos para Control Sigatoka» de la semana elegida: lo que se fumiga, cantidades, costo unitario y costo por hectárea.</small></span></label>
 <div class="row wrap" style="margin-top:10px;align-items:flex-end"><label class="sm">Semana<select id="selSemN">${Array.from({length:53},(_,i)=>i+1).map(w=>`<option value="${w}" ${w===wHoy?'selected':''}>${w}</option>`).join('')}</select></label>
 <label class="sm">Año<select id="selAnio">${anios.map(a=>`<option value="${a}">${a}</option>`).join('')}</select></label>
 <button type="button" class="btn ghost" id="bVerSem">👁 Visualizar</button></div>`;
 if(!(await ask(html,'⬇ Descargar')))return;
 const tipo=(document.querySelector('[name="tDesc"]:checked')||{}).value;
 try{if(tipo==='sem'){const w=+(document.querySelector('#selSemN')||{}).value,a=+(document.querySelector('#selAnio')||{}).value;toast('Preparando el pedido de la semana…');await pedidoSemanaXlsx(w,a)}else await bajarPlan()}
 catch(e){toast(String(e.message).slice(0,160),true)}}
