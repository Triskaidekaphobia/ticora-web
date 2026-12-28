import {extra,setup,convert,config,artwork} from './extras.js'
import './auth.js'
import {editableWord} from './editable.js'
import {PDFDocument,degrees,rgb} from 'pdf-lib'
import {getDocument,GlobalWorkerOptions} from 'pdfjs-dist'
import Zip from 'jszip'
GlobalWorkerOptions.workerSrc=URL.createObjectURL(new Blob([WORKER],{type:'text/javascript'}))
const $=id=>document.getElementById(id)
const tools=[
['PDF a Word','','W','Convertir a Word'],
['Unir PDF','Combina varios PDF en el orden que prefieras.','+','Unir archivos'],
['Dividir PDF','Separa por páginas o rangos y descarga los resultados en un ZIP.','✂','Separar páginas'],
['Comprimir PDF','Reduce el peso de documentos con fotos. Se convierten las páginas en imágenes y se pierde el texto seleccionable.','↘','Comprimir'],
['PDF a JPG','Convierte cada página en una imagen JPG. Recibe todas juntas en un ZIP.','JPG','Crear imágenes'],
['JPG a PDF','Junta imágenes JPG o PNG en un documento de una página por foto.','IMG','Crear PDF'],
['Rotar PDF','Gira todas las páginas en sentido horario.','↻','Girar páginas'],
['Extraer páginas','Elige las páginas que deseas conservar en un nuevo PDF.','↗','Extraer páginas'],
['Numerar páginas','Añade el número de cada página al pie del documento.','#','Numerar páginas'],
['Marca de agua','Añade un texto semitransparente en diagonal sobre cada página.','Aa','Añadir marca'],
['PDF a texto','Descarga el texto seleccionable en un archivo TXT. No incluye OCR.','TXT','Extraer texto'],
['Eliminar páginas','Indica qué páginas quieres quitar. El archivo original se conserva.','−','Eliminar páginas']]
const colors=['#245bd8','#7748cc','#e95845','#08886e','#ca710b','#ce487d']
let mode=0,files=[],busy=false,url
function icon(t,c){return '<i style="--c:'+c+'">'+t+'</i>'}
let category=0,dragIndex=-1
const queue=[]
let active=0
function pump(){
 while(active<2&&queue.length){
 const fn=queue.shift();active++;fn().catch(()=>{}).finally(()=>{active--;pump()})
 }
}
async function preview(file,row,label){
 if(!row.isConnected||!/[.](pdf|jpe?g|png|webp)$/i.test(file.name))return
 let canvas=document.createElement('canvas'),ctx=canvas.getContext('2d'),job
 try{
 if(file.name.toLowerCase().endsWith('.pdf')){
 job=getDocument({data:await file.arrayBuffer(),isEvalSupported:false,useSystemFonts:true})
 let doc=await job.promise
 if(!row.isConnected||!/[.](pdf|jpe?g|png|webp)$/i.test(file.name))return
 label.textContent+=' · '+doc.numPages+(doc.numPages===1?' página':' páginas')
 let pg=await doc.getPage(1),v=pg.getViewport({scale:1}),viewport=pg.getViewport({scale:200/Math.max(v.width,v.height)})
 canvas.width=viewport.width;canvas.height=viewport.height
 await pg.render({canvasContext:ctx,viewport}).promise
 }else{
 let img=await createImageBitmap(file),scale=200/Math.max(img.width,img.height)
 canvas.width=scale*img.width;canvas.height=scale*img.height;ctx.drawImage(img,0,0,canvas.width,canvas.height);img.close()
 }
 canvas.title='Vista previa';row.prepend(canvas)
 }finally{if(job)await job.destroy()}
}
const options={
 2:'<label>Rangos <input id="param" placeholder="Ej. 1-3, 4-6"></label><small>Déjalo vacío para separar todas las páginas.</small>',
 3:'<label>Compresión <select id="param"><option value="normal">Equilibrada</option><option value="strong">Máxima reducción</option><option value="soft">Mayor calidad</option></select></label>',
 4:'<label>Resolución <select id="param"><option value="2">144 ppp</option><option value="3">216 ppp</option><option value="1">72 ppp</option></select></label>',
 5:'<label>Papel <select id="param"><option value="original">Ajustado a la imagen</option><option value="portrait">A4 vertical</option><option value="landscape">A4 horizontal</option></select></label> <label>Margen <select id="marg"><option value="0">Ninguno</option><option value="14">5 mm</option><option value="28">10 mm</option></select></label>',
 8:'<label>Posición <select id="param"><option value="center">Centro</option><option value="left">Izquierda</option><option value="right">Derecha</option></select></label> <label>Iniciar en <input type="number" min="1" max="9999" id="first" value="1"></label>',
 9:'<label>Texto <input id="param" maxlength="35" value="BORRADOR"></label> <label>Opacidad <select id="opacity"><option value=".28">28 %</option><option value=".12">12 %</option><option value=".5">50 %</option></select></label>'
}

const groups=['Todas','Organizar','Convertir','Optimizar','Editar']
const desc=['Convierte tus documentos a Word editable.','Combina documentos en el orden que elijas.','Separa un documento por páginas o rangos.','Reduce el tamaño de documentos con imágenes.','Guarda cada página como imagen JPG.','Crea un PDF con tus fotos JPG o PNG.','Gira todas las páginas de tu documento.','Guarda solo las páginas que necesitas.','Agrega números al pie de cada página.','Añade un texto en diagonal a tu PDF.','Recupera el texto seleccionable en formato TXT.','Quita páginas sin modificar el original.']
tools.push(...extra.map(([n,d,t,c,a])=>[n,d,t,a]))
desc.push(...extra.map(row=>row[5]||row[1]))
groups.push('Seguridad','Inteligencia','Automatizar')
function grid(){
 $('filters').replaceChildren()
 groups.forEach((label,n)=>{let btn=document.createElement('button');btn.textContent=label;btn.className=n===category?'chosen':'';btn.onclick=()=>{category=n;grid()};$('filters').append(btn)})

 $('grid').replaceChildren()
  ;[1,2,3,0,12,13,14,15,16,17,4,5,18,9,6,19,20,21,22,23,24,8,25,26,27,28,29,30,31,32,33,34,7,11,10].forEach(i=>{
 let [name,,tag]=tools[i]
 if(category&&([2,1,1,3,2,2,4,1,4,4,2,1][i]||extra[i-12][3])!==category)return
 if(!name.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').includes($('search').value.trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')))return
 let b=document.createElement('button');b.dataset.tool=i;b.innerHTML=artwork(i)+name+'<small>'+desc[i]+'</small>';b.className='';b.disabled=busy;b.onclick=()=>{init(i);scrollTo(0,0)};$('grid').append(b)})
 if(!$('grid').children.length)$('grid').textContent='No se encontraron herramientas.'
}
$('search').oninput=grid
function init(i){
 $('work').hidden=false;$('home').hidden=$('catalog').hidden=true;mode=i;files=[];const [name,desc,tag,action]=tools[i]
 $('title').innerHTML=name.replace(/(\S+)$/,'<span>$1</span>');$('intro').textContent=desc;$('intro').hidden=i===0;$('go').textContent=action
 $('art').innerHTML=icon(i===5?'IMG':'PDF',i===5?colors[5]:'#ed494d')+'→'+icon(i===5?'PDF':tag,i===5?'#ed494d':colors[i%6])
 $('file').multiple=[1,5].includes(i);$('file').accept=i===5?'image/jpeg,image/png':'.pdf'
 $('opts').innerHTML=options[i]||([7,11].includes(i)?'<label>Páginas <input id="param" placeholder="Ej. 1, 3-5"></label>':i===6?'<label>Giro <select id="param"><option>90</option><option>180</option><option>270</option></select> °</label>':i===9?'<label>Texto <input id="param" maxlength="35" value="BORRADOR"></label>':'')
 if(i>=12)config(i,$('file'),$('opts'),$('art'))
 grid();draw()
}
function draw(){
 $("hint").hidden=!!files.length
 if(url)URL.revokeObjectURL(url)
 $('download').hidden=true;$('status').textContent='';$('list').replaceChildren()
 $('pick').hidden=false;$('pick').className=files.length?'':'primary'
 $('pick').textContent=files.length?($('file').multiple?'Añadir archivos':'Cambiar archivo'):mode===5?'Seleccionar imágenes':mode===1?'Seleccionar archivos PDF':'Seleccionar archivo PDF'
 $('hint').textContent='O arrastra '+($('file').multiple?'tus archivos':'tu PDF')+' aquí · Máximo 20 MB'
 $('go').hidden=$('reset').hidden=!files.length;$('opts').hidden=!files.length||!$('param')
 $('art').hidden=!!files.length
 if(mode>=12){
 $('opts').hidden=(!files.length&&mode!==25)||!$('opts').innerHTML
 $('pick').textContent=files.length?($('file').multiple?'Añadir archivos':'Cambiar archivo'):({14:'Seleccionar Word',15:'Seleccionar PowerPoint',16:'Seleccionar Excel',19:'Seleccionar HTML',25:'Tomar o elegir foto',27:'Seleccionar dos PDF'}[mode]||'Seleccionar archivo PDF')
 $('hint').textContent='Arrastra tus archivos aquí · Máximo 20 MB'
 setup(mode,files).catch(()=>{$('status').textContent='No se pudo abrir la vista previa.'})
 }
 files.forEach((f,i)=>{
 let r=document.createElement('div');r.className='row';let s=document.createElement('span');s.textContent=f.name+' · '+Math.ceil(f.size/1000)+' KB';r.append(s)
 for(let [label,delta] of [['↑',-1],['↓',1],['×',0]]){
 if(!files[i+delta])continue
 let b=document.createElement('button');b.textContent=label;b.title=delta?delta<0?'Subir':'Bajar':'Quitar';b.onclick=()=>{let [x]=files.splice(i,1);if(delta)files.splice(i+delta,0,x);draw()};r.append(b)}
 $('list').append(r)
 if(files.length>1){
 r.draggable=true
 r.ondragstart=e=>{dragIndex=i;e.dataTransfer.setData('text/plain',String(i))}
 r.ondragend=()=>dragIndex=-1
 r.ondragover=e=>{if(dragIndex>=0){e.preventDefault();e.stopPropagation()}}
 r.ondrop=e=>{if(dragIndex<0||busy)return;e.preventDefault();e.stopPropagation();files.splice(i,0,files.splice(dragIndex,1)[0]);dragIndex=-1;draw()}
 }
 queue.push(()=>preview(f,r,s));pump()})
}
function accept(batch){
 if(busy||!batch.length)return; if(!$('download').hidden)init(mode)
 let a=$('file').multiple?files.concat([...batch]):[...batch]
 if(a.length>($('file').multiple?20:1)||a.some(f=>mode>=12?!$('file').accept.split(',').includes('.'+f.name.split('.').pop().toLowerCase()):!(mode===5?/\.(png|jpe?g)$/i:/\.pdf$/i).test(f.name))||a.reduce((s,f)=>s+f.size,0)>20000000){$('status').textContent='Revisa el formato, la cantidad y el límite total de 20 MB.';return}
 files=a;draw()
}
$('pick').onclick=()=>$('file').click()
$('file').onchange=e=>{accept(e.target.files);e.target.value=''}
$('reset').onclick=()=>init(mode)
window.ondragover=window.ondrop=e=>e.preventDefault()
$('drop').ondragover=()=>$('drop').className='over'
$('drop').ondragleave=()=>$('drop').className=''
$('drop').ondrop=e=>{$('drop').className='';accept(e.dataTransfer.files)}
function fail(message){throw new Error('!'+message)}
let note=''
async function processPDF(){
 let f=files[0],param=$('param')?.value.trim(),out=await PDFDocument.create()
 if(mode>=12){let result=await convert(mode,files);note=result[2]||'';return result}
 if([0,3,4,10].includes(mode)){
 const job=getDocument({data:await f.arrayBuffer(),isEvalSupported:false,useSystemFonts:true})
 try{
 const doc=await job.promise,pages=[],zip=new Zip(),missing=[]
 if(mode===0){
 const result=await editableWord(doc,msg=>$('status').textContent=msg)
 note=result.note
 return [result.data,'docx']
 }
 if(doc.numPages>([3,4].includes(mode)?80:300))fail('Divide el PDF antes de convertirlo. Máximo 80 páginas para imágenes y 300 para texto.')
 for(let n=1;n<=doc.numPages;n++){
 $('status').textContent='Página '+n+' de '+doc.numPages
 const page=await doc.getPage(n)
 if(mode===10){
 let lines=[],line,y
 for(let t of (await page.getTextContent()).items){
 if(!t.str)continue
 if(!line||Math.abs(t.transform[5]-y)>3){line=['',t.height||11];lines.push(line)}
 line[0]+=t.str;y=t.transform[5];if(t.hasEOL)line=null
 }
 if(!lines.some(l=>l[0].trim())){missing.push(n);lines.push(['[Página '+n+' sin texto seleccionable]',11])}
 pages.push(lines)
 }else{
 let v=page.getViewport({scale:1}),viewport=page.getViewport({scale:Math.min(mode===3?({normal:1.2,strong:.9,soft:1.8}[param]):Number(param),3200/Math.max(v.width,v.height))})
 let c=document.createElement('canvas');c.width=viewport.width;c.height=viewport.height
 await page.render({canvasContext:c.getContext('2d'),viewport}).promise
 let jpg=await new Promise(r=>c.toBlob(r,'image/jpeg',mode===3?({normal:.57,strong:.35,soft:.83}[param]):.92))
 if(mode===4)zip.file('pagina-'+String(n).padStart(3,'0')+'.jpg',jpg)
 else out.addPage([v.width,v.height]).drawImage(await out.embedJpg(await jpg.arrayBuffer()),{width:v.width,height:v.height})
 c.width=c.height=0
 }
 page.cleanup()
 }
 if(mode===4)return [await zip.generateAsync({type:'blob'}),'zip']
 if(mode!==3){
 if(missing.length===doc.numPages)fail('Este PDF no tiene texto seleccionable. Los escaneos requieren OCR.')
 if(missing.length)note='Sin texto en las páginas '+missing.join(', ')+'.'
 return [pages.map(p=>p.map(x=>x[0]).join('\n')).join('\n\n'),'txt']
 }
 }finally{await job.destroy()}
 }else if(mode===5){
 for(let file of files){
 let img=await createImageBitmap(file)
 let c=document.createElement('canvas'),scale=Math.min(1,2400/Math.max(img.width,img.height))
 c.width=img.width*scale;c.height=img.height*scale
 let ctx=c.getContext('2d');ctx.fillStyle='white';ctx.fillRect(0,0,c.width,c.height);ctx.drawImage(img,0,0,c.width,c.height);img.close()
 let photo=await out.embedJpg(c.toDataURL('image/jpeg',.94))
 let width=c.width*.75,height=c.height*.75
 let m=Number($('marg').value),[pw,ph]=param==='original'?[width+2*m,height+2*m]:param==='portrait'?[595,842]:[842,595]
 let ratio=Math.min((pw-2*m)/width,(ph-2*m)/height)
 width*=ratio;height*=ratio
 out.addPage([pw,ph]).drawImage(photo,{x:(pw-width)/2,y:(ph-height)/2,width,height})
 }
 }else{
 if(mode===1&&files.length<2)fail('Selecciona al menos dos PDF.')
 for(let file of files){
 let doc=await PDFDocument.load(await file.arrayBuffer()),ids=doc.getPageIndices()
 if(mode===2){
 if(ids.length>200)fail('Máximo 200 páginas por división.')
 let z=new Zip()
 if(param.length>1800)fail('Reduce el número de rangos.');let sets=param?param.split(',').map(part=>{
 let m=part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/),a=Number(m?.[1]),b=Number(m?.[2]||a)
 if(!a||b<a||b>ids.length)fail('Rango incorrecto. Usa páginas de 1 a '+ids.length+'.')
 return Array.from({length:b-a+1},(_,j)=>a-1+j)
 }):ids.map(id=>[id])
 if(sets.reduce((a,b)=>a+b.length,0)>200)fail('Hasta 200 páginas por operación.')
 for(let [j,set] of sets.entries()){
 let d=await PDFDocument.create();for(let page of await d.copyPages(doc,set))d.addPage(page)
 z.file('parte-'+String(j+1).padStart(3,'0')+'.pdf',await d.save())
 }
 return [await z.generateAsync({type:'blob'}),'zip']
 }
 if(mode===7||mode===11){
 let chosen=new Set()
 for(let part of param.split(',')){
 let m=part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/),a=+m?.[1],b=+(m?.[2]??a)
 if(!a||a>b||b>ids.length)fail('Indica páginas válidas entre 1 y '+ids.length+'.')
 for(let i=a;i<=b;i++)chosen.add(i-1)
 }
 ids=mode===7?[...chosen]:ids.filter(i=>!chosen.has(i))
 if(!ids.length)fail('Conserva al menos una página.')
 }
 for(let page of await out.copyPages(doc,ids)){
 out.addPage(page)
 if(mode===6)page.setRotation(degrees((page.getRotation().angle+Number(param))%360))
 if(mode===8){
 let first=Number($('first').value)
 if(!Number.isInteger(first)||first<1||first>9999)fail('Elige un número inicial entre 1 y 9999.')
 let value=String(first+out.getPageCount()-1)
 page.drawText(value,{x:param==='left'?22:param==='right'?page.getWidth()-22-value.length*6:(page.getWidth()-value.length*6)/2,y:16,size:11})
 }
 if(mode===9){
 if(!param||/[^\x20-\xff]/.test(param))fail('Escribe una marca con letras latinas, sin emojis.')
 let size=Math.min(54,page.getWidth()/(param.length*.9))
 page.drawText(param,{x:page.getWidth()/2-size*param.length*.24,y:page.getHeight()*.4,size,rotate:degrees(28),opacity:Number($('opacity').value),color:rgb(.2,.32,.6)})
 }
 }
 }
 }
 let bytes=await out.save()
 if(mode===3){
 if(bytes.length>=f.size)fail('El original ya pesa menos. Se conserva tu archivo sin cambios.')
 note='Reducción del '+Math.round(100*(1-bytes.length/f.size))+' %.'
 }
 return [bytes,'pdf']
}
$('go').onclick=async()=>{
 busy=true;note='';grid();document.querySelectorAll('button,input,select').forEach(b=>b.disabled=true)
 $('status').textContent='Procesando…';$('drop').classList.add('working')
 try{
 let [data,ext]=await processPDF()
 url=URL.createObjectURL(new Blob([data],{type:({md:'text/markdown',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',pdf:'application/pdf',txt:'text/plain;charset=utf-8',zip:'application/zip',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'})[ext]}))
 let link=$('download');link.href=url;link.download=files[0].name.replace(/\.[^.]+$/,'')+'-TicoPDF.'+ext;link.hidden=false;link.textContent='Descargar '+ext.toUpperCase()+' · '+Math.ceil((data.size||data.byteLength||new Blob([data]).size)/1000)+' KB'
 for(let id of ['pick','opts','go','hint'])$(id).hidden=true
 if(mode>=12)$('opts').replaceChildren();$('list').replaceChildren();$('status').textContent='Listo para descargar. '+note;$('status').style.marginBottom='14px'
 }catch(e){console.error(e);$('status').textContent=e.message?.startsWith('!')?e.message.slice(1):'No pudimos leer el archivo. Comprueba que esté completo y sin contraseña.'}
 finally{$('drop').classList.remove('working');busy=false;document.querySelectorAll('button,input,select').forEach(b=>{if(!b.closest('#buttons'))b.disabled=false})}
}

function home(e){
 e?.preventDefault()
 if(busy)return
 files=[];$('opts').replaceChildren();draw();$('work').hidden=true;$('home').hidden=$('catalog').hidden=false
 $('search').value='';category=0;grid();scrollTo(0,0)
}
for(let id of ['brand','back','all'])$(id).onclick=home
$('brand').onkeydown=e=>{if(e.key==='Enter')home(e)}
document.querySelectorAll('[data-mode]').forEach(a=>a.onclick=e=>{e.preventDefault();if(!busy){init(+a.dataset.mode);scrollTo(0,0)}})
grid()
