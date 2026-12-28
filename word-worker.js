import {convertToPdf} from 'docx-to-pdf-wasm'
self.onmessage=async({data:{data,wasm}})=>{
 try{
 const bytes=Uint8Array.from(atob(wasm),c=>c.charCodeAt(0))
 const module=await WebAssembly.compile(bytes)
 const pdf=await convertToPdf(module,new Uint8Array(data))
 self.postMessage(pdf,[pdf.buffer])
 }catch{self.postMessage(null)}
}
