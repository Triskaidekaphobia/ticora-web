import Zip from 'jszip'
const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const child=(el,name)=>Array.from(el.children).find(n=>n.namespaceURI===w&&n.localName===name)
export async function preservePages(buffer){
 const zip=await Zip.loadAsync(buffer),file=zip.file('word/document.xml')
 if(!file||file._data?.uncompressedSize>32000000)throw Error('!Revisa el tamaño y el formato DOCX del documento.')
 const doc=new DOMParser().parseFromString(await file.async('string'),'application/xml')
 if(doc.querySelector('parsererror'))throw Error('!El contenido del DOCX no es válido.')
 const create=name=>doc.createElementNS(w,'w:'+name)
 const hasContent=p=>p.getElementsByTagNameNS(w,'t').length||['drawing','pict','object','fldChar','instrText','br','tab','sym','sectPr','numPr'].some(k=>p.getElementsByTagNameNS(w,k).length)
 function startPage(p){
 let props=child(p,'pPr')
 if(!props){props=create('pPr');p.prepend(props)}
 const mark=child(props,'pageBreakBefore')||create('pageBreakBefore')
 mark.setAttributeNS(w,'w:val','1');props.append(mark)
 }
 for(const br of Array.from(doc.getElementsByTagNameNS(w,'br'))){
 if(br.getAttributeNS(w,'type')!=='page')continue
 const run=br.parentNode,p=run.parentNode
 if(run.localName!=='r'||p.localName!=='p'||p.parentNode.localName!=='body')continue
 const after=create('p'),right=create('r')
 if(child(p,'pPr'))after.append(child(p,'pPr').cloneNode(true))
 if(child(run,'rPr'))right.append(child(run,'rPr').cloneNode(true))
 while(br.nextSibling)right.append(br.nextSibling)
 after.append(right)
 while(run.nextSibling)after.append(run.nextSibling)
 br.remove()
 const next=p.nextElementSibling
 if(!hasContent(after)&&next?.localName==='p')startPage(next)
 else{startPage(after);p.after(after)}
 if(!hasContent(p)&&!child(child(p,'pPr')||p,'pageBreakBefore')&&p.previousElementSibling)p.remove()
 }
 for(const p of doc.getElementsByTagNameNS(w,'p')){
 if(p.parentNode.localName!=='body'||hasContent(p))continue
 const run=create('r'),t=create('t');t.textContent='\u00a0';run.append(t);p.append(run)
 }
 zip.file('word/document.xml',new XMLSerializer().serializeToString(doc))
 return zip.generateAsync({type:'arraybuffer'})
}
