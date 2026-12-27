import Zip from 'jszip'
const esc=s=>s.replace(/[\x00-\x08\x0b-\x1f]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pack='http://schemas.openxmlformats.org/package/2006/relationships'
const tw=n=>Math.round(n*20)
const em=n=>Math.round(n*12700)
export async function layout(doc,recognize,progress){
 let zip=new Zip(),body='',links='',idx=0,scans=[],empty=[],total=0
 for(let i=1;i<=doc.numPages;i++){
 progress(i)
 let page=await doc.getPage(i),v=page.getViewport({scale:1}),k=Math.min(1,1500/Math.max(v.width,v.height)),w=k*v.width,h=k*v.height
 let viewport=page.getViewport({scale:Math.min(2.5,2500/Math.max(v.width,v.height))})
 let c=document.createElement('canvas');c.width=Math.ceil(viewport.width);c.height=Math.ceil(viewport.height)
 let ctx=c.getContext('2d'),items=(await page.getTextContent()).items.filter(t=>t.str?.trim())
 let use=items.length&&items.every(t=>Math.abs(t.transform[1])<.01&&t.transform[0]>0)&&!v.rotation
 let colors=new Map(),count=0,fill=ctx.fillText,stroke=ctx.strokeText
 if(use){ctx.fillText=ctx.strokeText=(str,x,y)=>{
 count++
 const m=ctx.getTransform(),px=(m.a*x+m.c*y+m.e)/viewport.scale,py=(m.b*x+m.d*y+m.f)/viewport.scale
 if(typeof ctx.fillStyle==='string'&&/^#[0-9a-f]{6}$/i.test(ctx.fillStyle))colors.set(Math.round(px)+','+Math.round(py),ctx.fillStyle.slice(1))
 }}
 await page.render({canvasContext:ctx,viewport}).promise
 
 ctx.fillText=fill;ctx.strokeText=stroke
 if(!use||!count){
   items=await recognize(c,i,viewport.scale)
   if(items.length)scans.push(i)
   else empty.push(i)
 }
 let blob=await new Promise(r=>c.toBlob(r,'image/png'))
 total+=blob.size
 if(total>90000000||idx+items.length>25000)throw Error('!Documento demasiado complejo. Prueba con menos páginas.')
 zip.file('word/media/p'+i+'.png',blob)
 c.width=c.height=0
 links+='<Relationship Id="i'+i+'" Type="'+rel+'/image" Target="media/p'+i+'.png"/>'
 const ext='cx="'+em(w)+'" cy="'+em(h)+'"'
 let bg=`<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${ext}/><wp:wrapNone/><wp:docPr id="${i}" name="Página ${i}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${i}" name="Página ${i}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="i${i}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${ext}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
 let boxes=''
 for(let t of items){
 let [x,y]=t.pos||v.convertToViewportPoint(t.transform[4],t.transform[5])
 let size=Math.max(2,t.height*k),width=t.width*k
 let color=colors.get(Math.round(x)+","+Math.round(y))||"000000";let name=t.fontName&&page.commonObjs.has(t.fontName)?page.commonObjs.get(t.fontName).name:'';let bold=/bold|black|heavy/i.test(name);ctx.font=(bold?'bold ':'')+size+'px Arial'
 let scale=Math.max(30,Math.min(200,Math.round(100*width/(ctx.measureText(t.str).width||1))))
 boxes+=`<w:r><w:pict><v:rect id="txt${++idx}" filled="f" stroked="f" style="position:absolute;margin-left:${(x*k).toFixed(2)}pt;margin-top:${(y*k-size*.94).toFixed(2)}pt;width:${(width*1.15+5).toFixed(2)}pt;height:${(size*1.55+2).toFixed(2)}pt;z-index:${idx};mso-position-horizontal-relative:page;mso-position-vertical-relative:page"><v:textbox inset="0,0,0,0" style="mso-wrap-style:none"><w:txbxContent><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${tw(size*1.18)}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${bold?'<w:b/>':''}<w:color w:val="${color}"/><w:w w:val="${scale}"/><w:sz w:val="${Math.round(size*2)}"/></w:rPr><w:t xml:space="preserve">${esc(t.str)}</w:t></w:r></w:p></w:txbxContent></v:textbox><w10:wrap type="none" anchorx="page" anchory="page"/></v:rect></w:pict></w:r>`
 }
 let section=`<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${tw(w)}" w:h="${tw(h)}"/><w:pgMar w:top="0" w:bottom="0" w:left="0" w:right="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`
 body+='<w:p><w:pPr><w:spacing w:line="20" w:lineRule="exact" w:after="0"/>'+(i<doc.numPages?section:'')+'</w:pPr>'+bg+boxes+'</w:p>'+(i===doc.numPages?section:'')
 page.cleanup()
 }
 zip.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
 zip.file('_rels/.rels','<Relationships xmlns="'+pack+'"><Relationship Id="doc" Type="'+rel+'/officeDocument" Target="word/document.xml"/></Relationships>')
 zip.file('word/_rels/document.xml.rels','<Relationships xmlns="'+pack+'">'+links+'</Relationships>')
 zip.file('word/document.xml',`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:r="${rel}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${body}</w:body></w:document>`)
 if(!idx)throw Error('!No se pudo reconocer texto editable. Prueba con un PDF más nítido.')
 return [await zip.generateAsync({type:'blob',compression:'DEFLATE'}),scans,empty]
}
