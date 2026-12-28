import Zip from 'jszip'
import {PDFDocument,StandardFonts,pushGraphicsState,popGraphicsState,concatTransformationMatrix} from 'pdf-lib'
const list=(n,t)=>Array.from(n.getElementsByTagNameNS('*',t)),one=(n,t)=>list(n,t)[0]
const parse=x=>new DOMParser().parseFromString(x,'application/xml')
export async function fixedDoc(data){
 const zip=await Zip.loadAsync(data),src=zip.file('word/document.xml')
 if(!src||src._data?.uncompressedSize>32000000)return
 const xml=await src.async('string')
 if(!xml.includes('txbxContent'))return
 const doc=parse(xml),boxes=list(doc,'rect'),pics=list(doc,'anchor')
 if(!boxes.length||pics.length!==1||list(doc,'sectPr').length!==1||list(doc,'t').length!==boxes.length||list(doc,'br').length)return
 const pageSize=one(doc,'pgSz'),width=Number(pageSize?.getAttribute('w:w'))/20,height=Number(pageSize?.getAttribute('w:h'))/20
 const ext=one(pics[0],'extent')
 if(!width||!height||Math.abs(Number(ext?.getAttribute('cx'))/12700-width)>2||Math.abs(Number(ext?.getAttribute('cy'))/12700-height)>2)return
 const rel=parse(await zip.file('word/_rels/document.xml.rels').async('string'))
 const id=one(pics[0],'blip')?.getAttribute('r:embed'),path=list(rel,'Relationship').find(e=>e.getAttribute('Id')===id)?.getAttribute('Target')
 if(!/^media\/[^/]+\.(png|jpe?g)$/i.test(path))return
 const pdf=await PDFDocument.create(),page=pdf.addPage([width,height]),bytes=await zip.file('word/'+path).async('uint8array')
 page.drawImage(await (/png$/i.test(path)?pdf.embedPng(bytes):pdf.embedJpg(bytes)),{width,height})
 const normal=await pdf.embedFont(StandardFonts.Helvetica),bold=await pdf.embedFont(StandardFonts.HelveticaBold)
 for(const box of boxes){
 const st=box.getAttribute('style')||'',val=k=>Number(st.match(new RegExp(k+':([0-9.-]+)pt'))?.[1])
 const x=val('margin-left'),y=val('margin-top'),t=one(box,'t')?.textContent
 if(!Number.isFinite(x+y)||!t||!st.includes('relative:page'))return
 const size=Number(one(box,'sz')?.getAttribute('w:val')||22)/2,font=one(box,'b')?bold:normal
 const ratio=Number(one(box,'w')?.getAttribute('w:val')||100)/100
 page.pushOperators(pushGraphicsState(),concatTransformationMatrix(ratio,0,0,1,x,height-y-size))
 page.drawText(t,{font,size,x:0,y:0})
 page.pushOperators(popGraphicsState())
 }
 return [await pdf.save(),'pdf','Se conservaron la plantilla y las posiciones de los cuadros de texto. Comprueba las fuentes antes de imprimir.']
}
