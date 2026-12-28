import {PDFDocument,PDFName,PDFString,PDFHexString,PDFTextField,PDFCheckBox,PDFDropdown,PDFRadioGroup,rgb,degrees} from 'pdf-lib'
import {getDocument} from 'pdfjs-dist'
import {createWorker} from 'tesseract.js'
import {office,exportOffice,documentPages} from './office.js'
import {FileText,Combine,Scissors,Minimize2,Image,Images,RotateCw,Files,ListOrdered,Stamp,FileType,Trash2,Presentation,Sheet,FileOutput,GalleryHorizontalEnd,Table2,PencilLine,Signature,CodeXml,LockOpen,Lock,ArrowDownUp,Archive,Wrench,ScanLine,ScanText,Columns2,Square,Crop,ClipboardList,Sparkles,Languages,FileCode,Workflow,createElement} from 'lucide'
const icons=[FileText,Combine,Scissors,Minimize2,Image,Images,RotateCw,Files,ListOrdered,Stamp,FileType,Trash2,Presentation,Sheet,FileOutput,GalleryHorizontalEnd,Table2,PencilLine,Signature,CodeXml,LockOpen,Lock,ArrowDownUp,Archive,Wrench,ScanLine,ScanText,Columns2,Square,Crop,ClipboardList,Sparkles,Languages,FileCode,Workflow]
const colors=['#3165b9','#ea603d','#e96a4a','#6b983b','#c19618','#c19618','#a35386','#e06342','#a35386','#a35386','#4774b9','#e06342','#de6137','#348452','#3165b9','#de6137','#348452','#a35386','#386fa2','#bd9013','#386fa2','#386fa2','#e06342','#386fa2','#6b983b','#e06342','#6b983b','#386fa2','#386fa2','#a35386','#a35386','#7153d0','#7153d0','#7153d0','#e06342']
export const artwork=i=>'<i style="--c:'+colors[i]+'">'+createElement(icons[i]).outerHTML+'</i>'
export const extra=[
['PDF a PowerPoint','Cada página se convierte en una diapositiva como imagen.','P',2,'Crear PowerPoint'],
['PDF a Excel','Extrae texto y columnas por posición en hojas editables. Revisa las cifras.','X',2,'Crear Excel'],
['Word a PDF','Convierte tu DOCX a PDF con texto seleccionable, márgenes y alineación del documento original.','W',2,'Crear PDF'],
['PowerPoint a PDF','Convierte PPTX a páginas de imagen. Revisa fórmulas, gráficos, fuentes y objetos complejos.','P',2,'Crear PDF'],
['Excel a PDF','Convierte hojas XLSX a tablas con ajuste de ancho.','X',2,'Crear PDF'],
['Editar PDF','Añade texto, dibujos, figuras o imágenes sobre tus páginas.','Aa',4,'Guardar PDF'],
['Firmar PDF','Dibuja tu firma en la página. Es una marca visual sin certificado digital.','✎',5,'Guardar firma'],
['HTML a PDF','Convierte un archivo HTML local con texto, tablas e imágenes incrustadas.','<>',2,'Crear PDF'],
['Desbloquear PDF','Abre tu PDF con su contraseña válida y guarda una copia sin clave.','PDF',5,'Guardar copia'],
['Proteger PDF','Cifra el PDF con una contraseña que solo tú conozcas.','PDF',5,'Proteger PDF'],
['Ordenar PDF','Arrastra los archivos y escribe el nuevo orden de sus páginas.','↕',1,'Ordenar'],
['PDF a PDF/A','Crea una copia visual para archivo PDF/A-2b. Requiere validación externa para uso oficial.','A',2,'Generar copia'],
['Reparar PDF','Intenta reconstruir la estructura de un PDF dañado recuperable.','+',3,'Intentar reparación'],
['Escanear a PDF','Usa la cámara del móvil o selecciona fotos para crear tu documento.','IMG',2,'Crear escaneo'],
['OCR PDF','Reconoce en español el texto de páginas escaneadas y crea un PDF con búsqueda.','OCR',3,'Reconocer texto'],
['Comparar PDF','Selecciona dos PDF para destacar diferencias visibles lado a lado.','A/B',4,'Crear comparación'],
['Censurar PDF','Dibuja rectángulos sobre datos sensibles. La copia se crea desde píxeles, sin la capa de texto original.','■',5,'Crear copia censurada'],
['Recortar PDF','Dibuja el área que deseas conservar. Se recorta la vista, sin borrar contenido oculto.','✂',4,'Recortar PDF'],
['Formularios PDF','Rellena campos compatibles o dibuja nuevos campos de texto y casillas.','Ab',4,'Guardar formulario'],
['Resumir con IA','Usa la IA local del navegador si está disponible. Si no, selecciona frases clave por frecuencia.','IA',6,'Resumir'],
['Traducir PDF','Traduce el texto sin conservar el diseño. Requiere traducción local en el navegador y puede descargar idiomas.','文',6,'Traducir'],
['PDF a Markdown','Extrae títulos, párrafos, listas y enlaces de documentos con texto.','MD',2,'Crear Markdown'],
['Flujo de trabajo','Combina, gira, numera y aplica marcas en una sola operación. Guarda los ajustes en este dispositivo.','→',7,'Ejecutar flujo']]
const $=id=>document.getElementById(id),val=id=>$(id)?.value,fail=m=>{throw Error('!'+m)},status=m=>$('status').textContent=m
const select=(id,title,opts)=>'<label>'+title+' <select id="'+id+'">'+opts.split('|').map(t=>'<option>'+t+'</option>').join('')+'</select></label>'
const pw='<label>Contraseña <input type="password" id="key" autocomplete="off" maxlength="80"></label>'
const order='<label>Orden <input id="order" placeholder="Ej. 3, 1-2, 4"></label><small>Se cuentan todas las páginas en el orden de los archivos. Vacío conserva todas.</small>'
const visual=[17,18,28,29,30]
let changes=[],sheet,context,bg,idx=1,doc,job,generation=0,loaded=false
export function config(i,file,opts,art){
 file.accept=({14:'.docx',15:'.pptx',16:'.xlsx',19:'.html,.htm',25:'.jpg,.jpeg,.png,.webp'})[i]||'.pdf'
 file.multiple=[22,25,27,34].includes(i)
 file.removeAttribute('capture')
 art.innerHTML=artwork(i)
 opts.innerHTML=({
 16:select('orientation','Papel','A4 horizontal|A4 vertical'),
 20:pw,21:pw+'<label>Repetir <input type="password" id="repeat" autocomplete="off"></label>',
 22:order,25:select('filter','Acabado','Color|Gris|Alto contraste')+'<button id="camera">Usar cámara</button>',
 31:select('length','Extensión','Breve|Media|Detallada'),
 32:select('format','Salida','PDF de texto traducido|TXT')+select('from','Desde','Español|Inglés|Portugués|Francés|Italiano|Alemán')+select('to','Hacia','Inglés|Español|Portugués|Francés|Italiano|Alemán'),
 34:order+select('turn','Giro','0|90|180|270')+'<label><input id="num" type="checkbox" checked> Numerar</label><input placeholder="Marca opcional" id="stamp" maxlength="28"><button id="keep">Guardar ajustes</button>'
 })[i]||''
 $('cameraInput')?.remove()
 if(i===32&&!globalThis.Translator)opts.insertAdjacentHTML('afterbegin','<p role="status">La traducción local no está disponible aquí. Abre TicoPDF en Chrome de escritorio con Translator habilitado.</p>')
 if(i===25){
 let input=document.createElement('input');input.hidden=true;input.type='file';input.accept='image/*';input.setAttribute('capture','environment');input.id='cameraInput'
 input.onchange=()=>{if(input.files.length){file.files=input.files;file.dispatchEvent(new Event('change'));input.value=''}}
 file.after(input);$('camera').onclick=()=>input.click()
 }
 if(i===34){
 try{let o=JSON.parse(localStorage.ticoFlow);$('turn').value=o.turn;$('num').checked=o.num;$('stamp').value=o.stamp;$('order').value=o.order}catch{}
 $('keep').onclick=()=>{try{localStorage.ticoFlow=JSON.stringify({turn:val('turn'),num:$('num').checked,stamp:val('stamp'),order:val('order')});status('Ajustes guardados.')}catch{status('El navegador no permite guardar ajustes.')}}
 }
 if(visual.includes(i))opts.innerHTML='<div id="fields"></div><section><button id="prev">←</button><strong id="counter"></strong><button id="next">→</button></section>'+
 (i===17?select('brush','Añadir','Texto|Lápiz|Rectángulo|Imagen')+'<input id="label" placeholder="Escribe tu texto" maxlength="180"><input id="picture" hidden type="file" accept="image/png,image/jpeg"><label>pt <input id="size" type="number" min="6" max="100" value="14"></label>':i===30?select('brush','Campo','Texto|Casilla'):'')+
 ([17,18].includes(i)?'<input id="ink" aria-label="Color" type="color" value="#172648">':'')+
 '<button id="undo">Deshacer</button><small>'+(i===17?'Toca para insertar texto. Arrastra para dibujar o colocar imágenes.':i===18?'Firma con el dedo o el mouse.':'Arrastra sobre la página para marcar un área.')+'</small><canvas id="sheet"></canvas>'
}
function paint(ctx,a){
 ctx.save();ctx.strokeStyle=ctx.fillStyle=a.color;ctx.lineWidth=2;ctx.lineCap='round';ctx.lineJoin='round'
 if(a.kind==='Texto'){ctx.font=a.size+'px Arial';ctx.fillText(a.text,a.x,a.y)}
 else if(a.kind==='Imagen'){if(a.img)ctx.drawImage(a.img,a.x,a.y,a.w,a.h)}
 else if(a.kind==='Lápiz'){ctx.beginPath();for(let p of a.pts)ctx.lineTo(...p);ctx.stroke()}
 else if(a.kind==='black'){ctx.fillStyle='black';ctx.fillRect(a.x,a.y,a.w,a.h)}
 else{ctx.strokeRect(a.x,a.y,a.w,a.h);if(a.kind==='field'){ctx.fillStyle='#4488ff33';ctx.fillRect(a.x,a.y,a.w,a.h)}}
 ctx.restore()
}
function redraw(temp){
 if(!bg)return
 context.drawImage(bg,0,0)
 for(let a of changes)if(a.page===idx)paint(context,a)
 if(temp)paint(context,temp)
}
async function canvasOf(page,limit=1900){
 let v=page.getViewport({scale:1}),viewport=page.getViewport({scale:Math.min(3,limit/Math.max(v.width,v.height))})
 let c=document.createElement('canvas');c.width=Math.ceil(viewport.width);c.height=Math.ceil(viewport.height)
 await page.render({canvasContext:c.getContext('2d'),viewport}).promise
 return c
}
export async function setup(i,files){
 let g=++generation
 if(job){job.destroy().catch(()=>{});job=null}
 loaded=false;changes=[];bg=null;idx=1
 if(!files.length||!visual.includes(i))return
 const bytes=await files[0].arrayBuffer();if(g!==generation)return
 sheet=$('sheet');context=sheet.getContext('2d')
 job=getDocument({data:bytes.slice(0),isEvalSupported:false,useSystemFonts:true})
 let d=await job.promise;if(g!==generation)return;doc=d
 let rendering=false,img
 async function show(n){
 if(rendering||n<1||n>d.numPages)return
 rendering=true;loaded=false
 let c=await canvasOf(await d.getPage(n),1200)
 if(g!==generation)return
 idx=n;bg=c;sheet.width=c.width;sheet.height=c.height;redraw();$('counter').textContent=n+' / '+d.numPages
 rendering=false;loaded=true
 }
 $('prev').onclick=()=>show(idx-1);$('next').onclick=()=>show(idx+1)
 $('undo').onclick=()=>{let n=changes.findLastIndex(a=>a.page===idx);if(n>=0)changes.splice(n,1);redraw()}
 if(i===17){
 $('brush').onchange=()=>{$('picture').hidden=val('brush')!=='Imagen';$('label').hidden=val('brush')!=='Texto'}
 $('picture').onchange=async()=>{img=await createImageBitmap($('picture').files[0])}
 }
 if(i===30){
 let pd=await PDFDocument.load(bytes);if(g!==generation)return
 $('fields').replaceChildren()
 for(let f of pd.getForm().getFields()){
 if(f.isReadOnly())continue
 let input=document.createElement('input'),label=document.createElement('label')
 if(f instanceof PDFTextField)input.value=f.getText()||''
 else if(f instanceof PDFCheckBox){input.type='checkbox';input.checked=f.isChecked()}
 else if(f instanceof PDFDropdown||f instanceof PDFRadioGroup){input=document.createElement('select');input.add(new Option('',''));for(let x of f.getOptions())input.add(new Option(x,x));input.value=[f.getSelected()].flat()[0]||''}
 else continue
 input.dataset.field=f.getName();label.append(f.getName()+' ',input);$('fields').append(label)
 }
 }
 let a
 function pos(e){let r=sheet.getBoundingClientRect();return [Math.max(0,Math.min(sheet.width,(e.clientX-r.left)*sheet.width/r.width)),Math.max(0,Math.min(sheet.height,(e.clientY-r.top)*sheet.height/r.height))]}
 sheet.onpointerdown=e=>{
 if(!loaded)return
 let [x,y]=pos(e),kind=({18:'Lápiz',28:'black',29:'crop',30:'field'})[i]||val('brush')
 if(kind==='Texto'&&!val('label').trim()){status('Escribe el texto antes de colocarlo.');return}
 if(kind==='Imagen'&&!img){status('Selecciona una imagen.');return}
 sheet.setPointerCapture(e.pointerId)
 a={x,y,page:idx,w:0,h:0,kind,pts:[[x,y]],img,color:val('ink')||'#2064dc',size:Math.min(100,Math.max(6,+val('size')||14))*sheet.width/595,text:val('label'),checkbox:val('brush')==='Casilla',cw:sheet.width,ch:sheet.height}
 }
 sheet.onpointermove=e=>{if(!a)return;let [x,y]=pos(e);a.w=x-a.x;a.h=y-a.y;a.pts.push([x,y]);redraw(a)}
 sheet.onpointerup=e=>{if(!a)return;sheet.onpointermove(e)
 if(a.w<0){a.x+=a.w;a.w=-a.w}if(a.h<0){a.y+=a.h;a.h=-a.h}
 if(['Texto','Lápiz'].includes(a.kind)||a.w>4&&a.h>4){if(i===29)changes=changes.filter(t=>t.page!==idx);changes.push(a)}
 a=null;redraw()}
 sheet.onpointercancel=()=>{a=null;redraw()}
 await show(1)
}
async function qpdf(bytes,args){
 const script=QJS+'\nself.onmessage=async({data})=>{try{self.fetch=async()=>new Response(data.wasm,{headers:{"Content-Type":"application/wasm"}});let m=await Module({print:()=>{},printErr:()=>{}});m.FS.writeFile("in.pdf",data.bytes);let code=m.callMain(data.args);if(code&&code!==3)throw Error();self.postMessage(m.FS.readFile("out.pdf"))}catch{self.postMessage(null)}}'
 const url=URL.createObjectURL(new Blob([script],{type:'text/javascript'})),worker=new Worker(url)
 try{
 const out=await new Promise(resolve=>{const t=setTimeout(()=>resolve(null),45000);worker.onmessage=e=>{clearTimeout(t);resolve(e.data)};worker.onerror=e=>{console.error(e.message);clearTimeout(t);resolve(null)};worker.postMessage({bytes,args,wasm:decode(QWASM)})})
 if(!out)fail('No se pudo procesar el documento. Comprueba la contraseña y el estado del PDF.')
 return [out,'pdf']
 }finally{worker.terminate();URL.revokeObjectURL(url)}
}
const decode=s=>Uint8Array.from(atob(s),v=>v.charCodeAt(0))
function archival(out){
 const id=PDFHexString.of(crypto.randomUUID().replaceAll("-",""));out.context.trailerInfo.ID=out.context.obj([id,id])
 const ctx=out.context,icc=ctx.register(ctx.flateStream(decode(ICC),{N:3}))
 const intent=ctx.register(ctx.obj({Type:'OutputIntent',S:'GTS_PDFA1',OutputConditionIdentifier:PDFString.of('sRGB IEC61966-2.1'),DestOutputProfile:icc}))
 out.catalog.set(PDFName.of('OutputIntents'),ctx.obj([intent]))
 const xmp='<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" pdfaid:part="2" pdfaid:conformance="B"/></rdf:RDF></x:xmpmeta><?xpacket end="w"?>'
 out.catalog.set(PDFName.of('Metadata'),ctx.register(ctx.stream(new TextEncoder().encode(xmp),{Type:'Metadata',Subtype:'XML'})))
}
async function imagePage(out,c,w,h,lossless=false){
 let pic=lossless?await out.embedPng(c.toDataURL('image/png')):await out.embedJpg(c.toDataURL('image/jpeg',.94))
 let p=out.addPage([w,h]);p.drawImage(pic,{width:w,height:h});return p
}
async function output(out){return [await out.save({useObjectStreams:false}),'pdf']}
async function applyChanges(i,bytes){
 if(!loaded)fail('Espera a que cargue la página.')
 if(!changes.length&&i!==30)fail('Marca el cambio en la vista previa antes de guardar.')
 if(i===28){
 let out=await PDFDocument.create()
 for(let n=1;n<=doc.numPages;n++){
 status('Censurando página '+n)
 let pg=await doc.getPage(n),v=pg.getViewport({scale:1}),c=await canvasOf(pg,1200)
 for(let a of changes.filter(t=>t.page===n))paint(c.getContext('2d'),a)
 await imagePage(out,c,v.width,v.height,true);c.width=0
 }
 return output(out)
 }
 let pdf=await PDFDocument.load(bytes)
 if(i===30){
 let form=pdf.getForm()
 for(let input of $('fields').querySelectorAll('[data-field]')){
 let f=form.getField(input.dataset.field)
 if(f instanceof PDFTextField)f.setText(input.value)
 else if(f instanceof PDFCheckBox)input.checked?f.check():f.uncheck()
 else if(input.value)f.select(input.value)
 }
 if(!changes.length&&!$('fields').children.length)fail('Dibuja un campo sobre la página.')
 }
 for(let [j,a] of changes.entries()){
 let p=pdf.getPage(a.page-1),{width:w,height:h,x:ox,y:oy}=p.getCropBox(),r=(p.getRotation().angle+360)%360
 let x=a.x/a.cw,y=a.y/a.ch,u=a.w/a.cw,v=a.h/a.ch
 let [X,Y,W,H]=({0:[x,1-y-v,u,v],90:[y,x,v,u],180:[1-x-u,y,u,v],270:[1-y-v,1-x-u,v,u]})[r]
 let rect={x:ox+X*w,y:oy+Y*h,width:W*w,height:H*h}
 if(i===29)p.setCropBox(rect.x,rect.y,rect.width,rect.height)
 else if(i===30){
 let f=a.checkbox?pdf.getForm().createCheckBox('Marca_'+Date.now()+'_'+j):pdf.getForm().createTextField('Texto_'+Date.now()+'_'+j)
 f.addToPage(p,{...rect,borderWidth:1})
 }else{
 let c=document.createElement('canvas');c.width=a.cw;c.height=a.ch;paint(c.getContext('2d'),a)
 let pic=await pdf.embedPng(c.toDataURL())
 p.drawImage(pic,{x:ox+([90,180].includes(r)?w:0),y:oy+([180,270].includes(r)?h:0),width:r%180?h:w,height:r%180?w:h,rotate:degrees(r)})
 }
 }
 return output(pdf)
}
async function flow(files,i){
 let out=await PDFDocument.create(),refs=[]
 for(let file of files){let d=await PDFDocument.load(await file.arrayBuffer());for(let id of d.getPageIndices())refs.push([d,id])}
 let seq=[]
 if(val('order').trim())for(let range of val('order').split(',')){
 let m=range.trim().match(/^(\d+)(?:-(\d+))?$/),a=Number(m?.[1]),b=Number(m?.[2]||a)
 if(!a||b<a||b>refs.length||seq.length+b-a>999)fail('Revisa el orden. Hay '+refs.length+' páginas disponibles.')
 for(let n=a;n<=b;n++)seq.push(refs[n-1])
 }else seq=refs
 for(let [d,id] of seq){
 let p=out.addPage((await out.copyPages(d,[id]))[0])
 if(i===34){
 p.setRotation(degrees((p.getRotation().angle+Number(val('turn')))%360))
 if($('num').checked)p.drawText(String(out.getPageCount()),{x:p.getWidth()/2,y:14,size:11})
 if(val('stamp').trim())p.drawText(val('stamp'),{x:p.getWidth()*.1,y:p.getHeight()*.45,size:Math.min(40,p.getWidth()/val('stamp').length),opacity:.25,rotate:degrees(25)})
 }
 }
 return output(out)
}
async function scan(files){
 let out=await PDFDocument.create()
 for(let file of files){
 let im=await createImageBitmap(file),c=document.createElement('canvas'),s=Math.min(1,2300/Math.max(im.width,im.height))
 c.width=im.width*s;c.height=im.height*s
 let ctx=c.getContext('2d');ctx.fillStyle='white';ctx.fillRect(0,0,c.width,c.height)
 ctx.filter=val('filter')==='Gris'?'grayscale(1)':val('filter')==='Color'?'none':'grayscale(1) contrast(2.5)'
 ctx.drawImage(im,0,0,c.width,c.height);im.close()
 await imagePage(out,c,595,595*c.height/c.width)
 }
 return output(out)
}
async function ocr(d,out){
 let url=URL.createObjectURL(new Blob([`const nativeFetch=self.fetch.bind(self);self.fetch=async(u,...args)=>String(u).startsWith("data:")?nativeFetch(u,...args):new Response(Uint8Array.from(atob("${SPANISH}"),c=>c.charCodeAt(0)));\n`,OCRJS],{type:'text/javascript'})),worker
 try{
 worker=await createWorker('spa',1,{workerPath:url,workerBlobURL:false,cacheMethod:'none'})
 let count=0
 for(let n=1;n<=d.numPages;n++){
 status('Reconociendo '+n+' / '+d.numPages)
 let pg=await d.getPage(n),v=pg.getViewport({scale:1}),c=await canvasOf(pg)
 let page=await imagePage(out,c,v.width,v.height),s=v.width/c.width
 let {data}=await worker.recognize(c,{},{blocks:true})
 for(let b of data.blocks||[])for(let p of b.paragraphs)for(let l of p.lines)for(let word of l.words){
 const {x0,y0,y1}=word.bbox,t=word.text.replace(/[^\x20-\x7e\xa0-\xff]/g,'')
 if(t){page.drawText(t,{x:x0*s,y:v.height-y1*s,size:Math.max(3,(y1-y0)*s),opacity:0});count++}
 }
 c.width=0
 }
 if(!count)fail('No se reconoció texto. Prueba con un escaneo más claro.')
 return output(out)
 }finally{if(worker)await worker.terminate();URL.revokeObjectURL(url)}
}
async function compare(d,d2,out){
 for(let i=1;i<=Math.max(d.numPages,d2.numPages);i++){
 status('Comparando página '+i)
 let c=document.createElement('canvas');c.width=1800;c.height=1250
 let ctx=c.getContext('2d',{willReadFrequently:true});ctx.fillStyle='white';ctx.fillRect(0,0,c.width,c.height)
 for(let [j,doc] of [d,d2].entries()){
 ctx.fillStyle='#21314a';ctx.font='bold 20px Arial';ctx.fillText((j?'B':'A')+'   /   '+i,20+j*900,29)
 if(i>doc.numPages)continue
 let im=await canvasOf(await doc.getPage(i),1200),s=Math.min(880/im.width,1200/im.height)
 ctx.drawImage(im,10+j*900,40,im.width*s,im.height*s)
 }
 let a=ctx.getImageData(0,40,900,1200),b=ctx.getImageData(900,40,900,1200)
 for(let n=0;n<a.data.length;n+=4)if(Math.max(...[0,1,2].map(k=>Math.abs(a.data[n+k]-b.data[n+k])))>45){
 for(let z of [a,b]){z.data[n]=255;z.data[n+1]*=.48;z.data[n+2]*=.48}
 }
 ctx.putImageData(a,0,40);ctx.putImageData(b,900,40);await imagePage(out,c,900,625)
 }
 return output(out)
}
async function textTools(i,d,engine){
 const sections=[]
 for(let n=1;n<=d.numPages;n++){
 let pg=await d.getPage(n),items=(await pg.getTextContent()).items.filter(t=>t.str?.trim()),lines=[],prev
 for(let t of items){
 if(!prev||Math.abs(prev.transform[5]-t.transform[5])>3)lines.push({size:t.height,s:t.str})
 else lines.at(-1).s+=' '+t.str
 prev=t
 }
 let median=lines.map(l=>l.size).sort((a,b)=>a-b)[Math.floor(lines.length/2)]||11
 let str=lines.map(l=>i!==33?l.s:(l.size>median*1.35?'## ':'')+l.s.replace(/^[•▪]\s*/,'- ')).join(i===33?'\n\n':' ')
 if(i===33)for(let a of await pg.getAnnotations())if(/^https?:\/\//.test(a.url||''))str+='\n\n<'+a.url+'>'
 sections.push(str)
 }
 let text=sections.join('\n\n')
 if(!text.trim())fail('Aplica OCR PDF primero para reconocer el texto del escaneo.')
 if(i===33)return [sections.join('\n\n---\n\n'),'md']
 if(i===32){
 let translated=[]
 try{
 for(let s of sections)for(let part of s.match(/.{1,1700}(?:\s|$)|.{1,1700}/gs)||[]){
 status('Traduciendo…');translated.push(await engine.translate(part))
 }
 if(val('format')==='TXT')return [translated.join('\n'),'txt']
 const pdf=await PDFDocument.create(),el=document.createElement('div')
 for(const part of translated){const p=document.createElement('p');p.textContent=part;el.append(p)}
 await documentPages(pdf,el)
 return output(pdf)
 }finally{engine.destroy()}
 }
 let count=({Breve:3,Media:6,Detallada:10})[val('length')]
 if(engine){
 try{let parts=[]
 for(let chunk of text.match(/[\s\S]{1,4200}/g))parts.push(await engine.summarize(chunk))
 return [parts.join('\n\n'),'txt','Resumen con IA local.']
 }catch{}finally{engine.destroy()}
 }
 let sentences=text.match(/[^.!?\n]+[.!?]?/g)||[text],freq=new Map()
 const tokens=s=>s.toLowerCase().match(/[\p{L}]{5,}/gu)||[]
 for(let word of tokens(text))freq.set(word,1+(freq.get(word)||0))
 let scores=sentences.map((s,j)=>({s:s.trim(),j,score:tokens(s).reduce((a,t)=>a+freq.get(t),0)/Math.sqrt(s.length)}))
 return [scores.filter(x=>x.s).sort((a,b)=>b.score-a.score).slice(0,count).sort((a,b)=>a.j-b.j).map(x=>'• '+x.s).join('\n\n'),'txt','Frases clave por frecuencia. IA local no disponible.']
}
export async function convert(i,files){
 if(visual.includes(i)&&!loaded)fail('Espera a que se abra la página.')
 let engine
 if(i===32){
 const languages={Español:'es',Inglés:'en',Portugués:'pt',Francés:'fr',Italiano:'it',Alemán:'de'}
 let opts={sourceLanguage:languages[val('from')],targetLanguage:languages[val('to')]}
 if(opts.sourceLanguage===opts.targetLanguage)fail('Elige dos idiomas distintos.')
 if(!globalThis.Translator)fail('Este navegador no ofrece traducción local. Prueba Chrome de escritorio con la función Translator habilitada.')
 try{status('Preparando el idioma…');engine=await Translator.create(opts)}catch{fail('El navegador no pudo activar ese par de idiomas. Comprueba la descarga del idioma.')}
 }
 if(i===31&&globalThis.Summarizer)try{engine=await Summarizer.create({type:'key-points',length:({Breve:'short',Media:'medium',Detallada:'long'})[val('length')],outputLanguage:'es'})}catch{}
 if(i===25)return scan(files)
 if(i===22||i===34)return flow(files,i)
 if(i===27&&files.length!==2)fail('Selecciona exactamente dos archivos PDF.')
 let data=await files[0].arrayBuffer(),bytes=new Uint8Array(data)
 if(visual.includes(i))return applyChanges(i,data)
 if([14,15,16,19].includes(i))return office(i,data,val('orientation'))
 if(i===24){
 try{return await qpdf(bytes,['in.pdf','out.pdf'])}catch{
 try{
 const recovered=await PDFDocument.load(bytes,{throwOnInvalidObject:true})
 if(!recovered.getPageCount())throw Error()
 const result=await recovered.save({useObjectStreams:false})
 const test=await PDFDocument.load(result)
 if(test.getPageCount()!==recovered.getPageCount())throw Error()
 return [result,'pdf','Índice reconstruido. Revisa todas las páginas antes de usar la copia.']
 }catch{fail('No se pudo reconstruir el PDF. Revisa si está protegido o si faltan datos.')}
 }
 }
 if(i===20||i===21){
 let key=val('key')
 if(!key||key.startsWith('-')||new TextEncoder().encode(key).length>100)fail('Escribe una contraseña de hasta 100 bytes que no empiece con guion.')
 if(i===21){
 if(key.length<8||key!==val('repeat'))fail('Usa al menos 8 caracteres y repite la misma clave.')
 return qpdf(bytes,['--encrypt',key,key,'256','--','in.pdf','out.pdf'])
 }
 return qpdf(bytes,['--password='+key,'--decrypt','in.pdf','out.pdf'])
 }
 const open=buf=>getDocument({data:buf,isEvalSupported:false,useSystemFonts:true})
 let task=open(data),second
 try{
 let d=await task.promise,out=await PDFDocument.create({updateMetadata:false})
 if(d.numPages>100)fail('Divide el archivo en bloques de hasta 100 páginas.')
 if(i===12||i===13)return await exportOffice(i,d,canvasOf)
 if(i>=31)return await textTools(i,d,engine)
 if(i===26)return await ocr(d,out)
 if(i===27){second=open(await files[1].arrayBuffer());return await compare(d,await second.promise,out)}
 if(i===23){
 for(let n=1;n<=d.numPages;n++){
 status('Preparando página '+n)
 let p=await d.getPage(n),v=p.getViewport({scale:1}),c=await canvasOf(p,2100)
 await imagePage(out,c,v.width,v.height);c.width=0
 }
 archival(out);return output(out)
 }
 }finally{await task.destroy();if(second)await second.destroy()}
}
