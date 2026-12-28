import {layout} from './layout.js'
import {createWorker} from 'tesseract.js'
export async function editableWord(doc,status){
 if(doc.numPages>300)throw Error('!Divide el PDF en bloques de hasta 300 páginas.')
 let worker,url
 async function recognize(c,i,k){
 status('Reconociendo texto · '+i+' de '+doc.numPages)
  if(!worker){
 url=URL.createObjectURL(new Blob([`const nativeFetch=self.fetch.bind(self);self.fetch=async function(path){if(String(path).startsWith('data:'))return nativeFetch(path);if(!String(path).endsWith('spa.traineddata.gz')) throw Error('Archivo OCR no disponible');return new Response(Uint8Array.from(atob("${SPANISH}"),c=>c.charCodeAt(0)))};\n`,OCRJS],{type:'text/javascript'}))
 worker=await createWorker('spa',1,{workerPath:url,workerBlobURL:false,cacheMethod:'none'})
 }
 let {data}=await worker.recognize(c,{},{blocks:true,text:true})

 let items=[],ctx=c.getContext('2d')
 for(const block of data.blocks||[])for(const para of block.paragraphs)for(const line of para.lines){
   for(const word of line.words){
    const {x0,x1,y0,y1}=word.bbox
    if(!word.text.trim()||word.confidence<28||x1<=x0||y1<=y0)continue
    const pixels=ctx.getImageData(x0,y0,x1-x0,y1-y0).data
    let tones=[]
    for(let i=0;i<pixels.length;i+=4)tones.push((pixels[i]+pixels[i+1]+pixels[i+2])/3)
    tones.sort((a,b)=>a-b)
    const bg=Math.round(tones[Math.floor(tones.length*.85)])
    if(bg<140)continue
    ctx.fillStyle='rgb('+bg+','+bg+','+bg+')'
    ctx.fillRect(x0-1,y0-1,x1-x0+2,y1-y0+2)
    items.push({str:word.text,pos:[x0/k,y1/k],width:(x1-x0)/k,height:Math.max(3,(line.bbox.y1-line.bbox.y0)/k*1.05)})
   }
 }
 return items
 }
 try{
 const [data,scans,empty]=await layout(doc,recognize,n=>status('Página '+n+' de '+doc.numPages))
 return {data,note:(scans.length?'Revisa el texto reconocido en las páginas escaneadas. ':'')+(empty.length?'Sin texto editable en páginas '+empty.join(', ')+'.':'')}
 }finally{if(worker)await worker.terminate();if(url)URL.revokeObjectURL(url)}
}
