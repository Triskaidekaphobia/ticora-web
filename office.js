import {sheetTable} from './excel.js'
import ExcelJS from 'exceljs/dist/exceljs.min.js'
import PPTX from 'pptxgenjs'
import Zip from 'jszip'
import {PDFDocument} from 'pdf-lib'
import clean from 'dompurify'
import {word} from './word.js'
import render from 'html2canvas'
const message=s=>document.getElementById('status').textContent=s
export async function exportOffice(i,d,canvasOf){
 if(i===12){
 let ppt=new PPTX()
 const page=await d.getPage(1),v=page.getViewport({scale:1}),width=10,height=Math.max(1,Math.min(50,10*v.height/v.width))
 ppt.defineLayout({name:'PDF',width,height});ppt.layout='PDF';ppt.author='TicoPDF'
 for(let n=1;n<=d.numPages;n++){
 message('Diapositiva '+n)
 let c=await canvasOf(await d.getPage(n),1700),scale=Math.min(width/c.width,height/c.height)
 let w=c.width*scale,h=c.height*scale
 ppt.addSlide().addImage({data:c.toDataURL('image/jpeg',.93),x:(width-w)/2,y:(height-h)/2,w,h});c.width=0
 }
 return [await ppt.write({outputType:'blob',compression:true}),'pptx']
 }
 let book=new ExcelJS.Workbook(),count=0
 for(let n=1;n<=d.numPages;n++){
 let pg=await d.getPage(n),sheet=book.addWorksheet('Página '+n)
 let rows=[],cells=(await pg.getTextContent()).items.filter(t=>t.str?.trim()).sort((a,b)=>b.transform[5]-a.transform[5])
 for(let t of cells){
 let y=t.transform[5],x=t.transform[4],row=rows.at(-1)
 if(!row||Math.abs(row.y-y)>3){row={y,items:[]};rows.push(row)}
 row.items.push({x,str:t.str.trim(),w:t.width})
 }
 let cols=[]
 for(let row of rows){
 row.cells=[]
 for(let t of row.items.sort((a,b)=>a.x-b.x)){
 let last=row.cells.at(-1)
 if(last&&t.x-last.end<6){last.str+=' '+t.str;last.end=t.x+t.w}
 else{row.cells.push({...t,end:t.x+t.w});if(!cols.some(x=>Math.abs(x-t.x)<9))cols.push(t.x)}
 }
 }
 cols.sort((a,b)=>a-b)
 for(let [j,row] of rows.entries()){
 let prev=0
 for(let t of row.cells){
 let col=Math.max(prev+1,cols.length>35?prev+1:cols.findIndex(x=>Math.abs(x-t.x)<9)+1)
 let c=sheet.getCell(j+1,col);c.value=t.str;count++;prev=col
 let column=sheet.getColumn(col);column.width=Math.max(column.width||12,Math.min(60,t.str.length+4));c.alignment={wrapText:true,vertical:'middle'}
 }
 }
 sheet.getRow(1).font={bold:true,color:{argb:'FF18438F'}}
 }
 if(!count)throw Error('!El PDF no contiene texto seleccionable. Aplica OCR PDF primero.')
 return [await book.xlsx.writeBuffer(),'xlsx']
}
const tags=(el,tag)=>Array.from(el.getElementsByTagNameNS('*',tag))
const xml=s=>new DOMParser().parseFromString(s,'application/xml')
import {slides} from './slides.js'
export async function documentPages(out,el,landscape=false){
 let w=landscape?842:595,h=landscape?595:842
 Object.assign(el.style,{background:'white',padding:'12px',font:'16px/1.35 Arial',color:'#121d31',width:(w-48)*1.34+'px',position:'fixed',top:'0',left:'0',zIndex:'-10',overflowWrap:'anywhere',textAlign:'left'})
 el.querySelectorAll('img').forEach(img=>{if(!/^data:image\/(png|jpe?g|webp|gif);base64,/i.test(img.getAttribute('src')||''))img.remove();else img.style.maxWidth='100%'})
 el.querySelectorAll('table').forEach(t=>{t.style.cssText='width:100%;table-layout:fixed;border-collapse:collapse;font-size:13px'})
 el.querySelectorAll('td,th').forEach(t=>t.style.cssText+=';border:1px solid #9297a0;padding:5px;overflow-wrap:anywhere')
 document.body.append(el)
 try{
 await Promise.all(Array.from(el.querySelectorAll('img'),im=>im.decode().catch(()=>{})))
 if(!el.innerText.trim()&&!el.querySelector('img'))throw Error('!No hay contenido compatible.')
 let step=Math.floor(el.offsetWidth*(h-48)/(w-48))
 let bounds=el.getBoundingClientRect(),ranges=[]
 const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT)
 let text
 while((text=walker.nextNode())){
 let range=new Range();range.selectNodeContents(text)
 for(let r of range.getClientRects())ranges.push([r.top-bounds.top,r.bottom-bounds.top])
 }
 if(el.scrollHeight>step*100)throw Error('!El documento supera las 100 páginas.')
 for(let y=0;y<el.scrollHeight;){
 let end=Math.min(y+step,el.scrollHeight)
 for(let [a,b] of ranges)if(a<end&&b>end&&a>y+step*.7)end=Math.floor(a)
 let c=await render(el,{scale:1.5,logging:false,y,height:end-y,width:el.offsetWidth,scrollX:0,scrollY:0,backgroundColor:'#fff',onclone:doc=>{doc.querySelectorAll('script').forEach(x=>x.remove())}})
 let img=await out.embedJpg(c.toDataURL('image/jpeg',.94)),ih=(w-48)*c.height/c.width
 out.addPage([w,h]).drawImage(img,{x:24,y:h-24-ih,width:w-48,height:ih})
 y=end;c.width=0
 }
 }finally{el.remove()}
}
export async function office(i,data,orientation){
 if(i===14)return word(data)
 let out=await PDFDocument.create()
 if(i===15){const info=await slides(data,out);return [await out.save(),"pdf",info]}
 else if(i===16){
 const notes=new Set(['Se usan los resultados guardados, sin recalcular.'])
 if(Object.keys((await Zip.loadAsync(data)).files).some(x=>/^xl\/(charts|media)\//.test(x)))notes.add('Los gráficos e imágenes de Excel no se incluyen.')
 let workbook=new ExcelJS.Workbook()
 await workbook.xlsx.load(data)
 for(let sheet of workbook.worksheets){
 if(sheet.state!=='visible'||!sheet.actualRowCount)continue
 if(sheet.columnCount>100||sheet.rowCount>5000)throw Error('!Reduce el área de la hoja antes de convertir.')
 const el=sheetTable(sheet,workbook,notes)
 await documentPages(out,el,orientation==='A4 horizontal')
 }
 if(out.getPageCount())return [await out.save(),'pdf',[...notes].join(' ')]
 }else{
 let html=new TextDecoder().decode(data)
 let el=document.createElement('div')
 const inert=document.createElement("template");inert.innerHTML=html;inert.content.querySelectorAll("img").forEach(im=>{if(!/^data:image\/(png|jpe?g|webp|gif);base64,/i.test(im.getAttribute("src")||""))im.remove()});el.append(clean.sanitize(inert.content,{RETURN_DOM_FRAGMENT:true,ALLOWED_TAGS:['p','div','span','article','section','table','thead','tr','tbody','td','th','img','br','h1','h2','h3','h4','h5','strong','b','i','em','ol','ul','li','pre','code','u','sup','sub','hr','blockquote'],ALLOWED_ATTR:['colspan','rowspan','src','alt'],ALLOWED_URI_REGEXP:/^data:image\/(?:png|jpe?g|webp|gif);base64,/i}))
 await documentPages(out,el)
 }
 if(!out.getPageCount())throw Error('!No hay páginas compatibles.')
 return [await out.save(),'pdf']
}
