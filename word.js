import {fixedDoc} from './fixed.js'
import {preservePages} from './breaks.js'
export async function word(data){
 let fixed;try{fixed=await fixedDoc(data)}catch{throw Error('!No se pudo conservar la plantilla de este formulario. Expórtalo desde Word.')};if(fixed)return fixed
 data=await preservePages(data)
 const url=URL.createObjectURL(new Blob([WORD_SCRIPT],{type:'text/javascript'}))
 let worker,timer
 try{
 worker=new Worker(url)
 const bytes=await new Promise((resolve,reject)=>{
 const fail=()=>reject(Error('!No se pudo leer el diseño. Guarda una copia DOCX sin contraseña y vuelve a intentarlo.'))
 worker.onerror=fail
 worker.onmessage=e=>e.data?.length?resolve(e.data):fail()
 timer=setTimeout(()=>reject(Error('!El documento tardó demasiado. Prueba dividiéndolo en partes.')),90000)
 worker.postMessage({data,wasm:WORD_BINARY},[data])
 })
 return [bytes,'pdf','Revisa la paginación. Las fuentes no disponibles se sustituyen por similares.']
 }finally{clearTimeout(timer);worker?.terminate();URL.revokeObjectURL(url)}
}
