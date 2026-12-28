import Zip from 'jszip'
const children=(e,t)=>Array.from(e?.children||[]).filter(n=>n.localName===t)
const child=(e,t)=>children(e,t)[0]
const all=(e,t)=>Array.from(e?.getElementsByTagNameNS('*',t)||[])
const first=(e,t)=>all(e,t)[0],attr=(e,t,d)=>e?.getAttribute(t)??d
const num=(e,t,d=0)=>Number(attr(e,t,d))
const resolve=(base,path)=>new URL(path,'https://local.invalid/'+base).pathname.slice(1)
export async function slides(data,out){
 const z=await Zip.loadAsync(data),cache=new Map(),warnings=new Set()
 async function read(path){
  if(!path||!z.file(path))return
  const d=new DOMParser().parseFromString(await z.file(path).async('string'),'application/xml')
  if(first(d,'parsererror'))throw Error('!Hay una parte dañada en la presentación.')
  return d.documentElement
 }
 async function part(path){
  if(!path)return
  if(cache.has(path))return cache.get(path)
  const root=await read(path),links=all(await read(path.replace(/([^/]+)$/,'_rels/$1.rels')),'Relationship').filter(e=>attr(e,'TargetMode')!=='External')
  const link=(id,type)=>{let v=links.find(e=>type?attr(e,'Type').endsWith('/'+type):attr(e,'Id')===id);if(v)return resolve(path,attr(v,'Target'))}
  const item={root,link,tree:first(root,'spTree')};cache.set(path,item);return item
 }
 const pres=await part('ppt/presentation.xml'),size=first(pres.root,'sldSz'),W=num(size,'cx'),H=num(size,'cy'),s=Math.min(1920/W,2500/H)
 const ids=children(first(pres.root,'sldIdLst'),'sldId')
 if(!W||!H||!ids.length)throw Error('!Presentación sin diapositivas válidas.')
 for(let [i,id] of ids.entries()){
  document.getElementById('status').textContent='Diapositiva '+(i+1)+' de '+ids.length
  const slide=await part(pres.link(attr(id,'r:id'))),layout=await part(slide.link(null,'slideLayout')),master=await part(layout?.link(null,'slideMaster')),theme=await part(master?.link(null,'theme'))
  const layers=[master,layout,slide].filter(x=>x?.tree),map=first(master?.root,'clrMap'),scheme=first(theme?.root,'clrScheme')
  const canvas=document.createElement('canvas');canvas.width=Math.round(W*s);canvas.height=Math.round(H*s)
  const ctx=canvas.getContext('2d');ctx.scale(s,s)
  function color(el,fallback){
   let a=first(el,'schemeClr'),v=attr(a,'val'),key=attr(map,v,({bg1:'lt1',tx1:'dk1',bg2:'lt2',tx2:'dk2'})[v]||v)
   let e=a?child(scheme,key):el,hex=attr(first(e,'srgbClr'),'val')||attr(first(e,'sysClr'),'lastClr')
   if(!/^[\da-f]{6}$/i.test(hex))return fallback
   const alpha=num(first(el,'alpha'),'val',100000)/100000
   return '#'+hex+Math.round(255*alpha).toString(16).padStart(2,'0')
  }
  async function image(el,layer,w,h){
   const blip=first(el,'blip')
   if(!blip)return
   const file=z.file(layer.link(attr(first(blip,'svgBlip'),'r:embed')||attr(blip,'r:embed'))||'missing')
   if(!file){warnings.add('imágenes vinculadas');return}
   try{
    let im
    if(/\.wmf$/i.test(file.name)){im=formula(await file.async('uint8array'));warnings.add('fórmulas')}
    else if(/\.svg$/i.test(file.name)){
     im=new Image();let url=URL.createObjectURL(new Blob([await file.async('uint8array')],{type:'image/svg+xml'}))
     try{im.src=url;await im.decode()}finally{URL.revokeObjectURL(url)}
    }else im=await createImageBitmap(await file.async('blob'))
    const crop=first(el,'srcRect'),f=k=>num(crop,k)/100000
    ctx.drawImage(im,f('l')*im.width,f('t')*im.height,(1-f('l')-f('r'))*im.width,(1-f('t')-f('b'))*im.height,0,0,w,h);im.close?.()
   }catch{warnings.add('imágenes vectoriales o fórmulas')}
  }
  ctx.fillStyle='white';ctx.fillRect(0,0,W,H)
  for(const layer of [...layers].reverse()){
   let bg=first(layer.root,'bg')
   if(bg){ctx.fillStyle=color(bg,'white');ctx.fillRect(0,0,W,H);await image(bg,layer,W,H);break}
  }
  function text(body,w,h,base){
   const bp=child(body,'bodyPr'),l=num(bp,'lIns',91440),t=num(bp,'tIns',45720),aw=w-l-num(bp,'rIns',91440),ah=h-t-num(bp,'bIns',45720)
   if(aw<=0)return
   let lines=[],total=0
   for(let p of children(body,'p')){
    const prop=child(p,'pPr'),level='lvl'+(num(prop,'lvl')+1)+'pPr',style=first(body,level)||first(base,level),def=child(prop,'defRPr')||child(style,'defRPr')
    let row=[],width=0,height=0
    const flush=()=>{if(!row.length)return;let ht=height*1.16;lines.push({row,width,ht,align:attr(prop,'algn',attr(style,'algn','l'))});total+=ht;row=[];width=height=0}
    let bullet=attr(child(prop,'buChar'),'char','')
    for(let run of p.children){
     if(run.localName==='br'){flush();continue}
     const str=child(run,'t')?.textContent.replaceAll('\uF044','Δ').replaceAll('\uF0AE','→');if(!str)continue
     let rp=child(run,'rPr'),size=num(rp,'sz',num(def,'sz',1800))*127*num(first(bp,'normAutofit'),'fontScale',100000)/100000
     let face=attr(child(rp,'latin'),'typeface','Arial').replace(/[^a-zA-Z0-9 -]/g,'')
     const bold=num(rp,'b',num(def,'b'))||/black|bold|heavy/i.test(face)
     const font=(num(rp,'i')?'italic ':'')+(bold?'900 ':'')+(size*s)+'px "'+face+'",Arial,sans-serif'
     const ink=color(child(rp,'solidFill'),color(child(def,'solidFill'),color(first(base,'fontRef'),'#16191f')))
     ctx.font=font
     for(const token of ((bullet?bullet+'  ':'')+str).match(/\S+|\s+/gu)||[]){
      let tw=ctx.measureText(token).width/s
      if(row.length&&width+tw>aw*1.08&&token.trim()&&attr(bp,'wrap')!=='none')flush()
      row.push({token,font,ink,offset:width,size,heavy:/black|heavy/i.test(face)});width+=tw;height=Math.max(height,size)
     }
     bullet=''
    }
    flush()
   }
   ctx.save();ctx.translate(l,t);ctx.scale(1/s,1/s);ctx.textBaseline='middle'
   let y=Math.max(0,ah-total)*({ctr:.5,b:1}[attr(bp,'anchor')]||0)
   for(let {row,width,ht,align} of lines){
    ctx.save();ctx.translate(Math.max(0,aw-width)*s*({ctr:.5,r:1}[align]||0),(y+ht/2)*s);ctx.scale(Math.min(1,aw/width),1)
    for(let r of row){ctx.font=r.font;ctx.fillStyle=r.ink;ctx.fillText(r.token,r.offset*s,0);if(r.heavy){ctx.strokeStyle=r.ink;ctx.lineWidth=r.size*s*.025;ctx.strokeText(r.token,r.offset*s,0)}}
    ctx.restore();y+=ht
   }
   ctx.restore()
  }
  async function draw(tree,layer){
   for(let el of tree.children){
    let type=el.localName
    if(type==='graphicFrame'||type==='AlternateContent'){let pic=first(el,'pic');if(pic)await draw({children:[pic]},layer);else warnings.add('objetos');continue}
    if(!['pic','sp','grpSp','cxnSp'].includes(type)||num(first(el,'cNvPr'),'hidden'))continue
    let ph=first(el,'ph');if(ph&&layer!==slide)continue
    let base=ph?Array.from(layout?.tree?.children||[]).find(e=>first(e,'ph')&&num(first(e,'ph'),'idx')===num(ph,'idx')):null
    let sp=child(el,type==='grpSp'?'grpSpPr':'spPr'),xf=child(sp,'xfrm')||first(base,'xfrm')
    if(!xf)continue
    let off=child(xf,'off'),ext=child(xf,'ext'),w=num(ext,'cx'),h=num(ext,'cy')
    ctx.save();ctx.translate(num(off,'x')+w/2,num(off,'y')+h/2);ctx.rotate(num(xf,'rot')*Math.PI/10800000);ctx.scale(num(xf,'flipH')?-1:1,num(xf,'flipV')?-1:1);ctx.translate(-w/2,-h/2)
    if(type==='grpSp'){
     let ex=child(xf,'chExt'),o=child(xf,'chOff')
     ctx.scale(w/(num(ex,'cx')||w||1),h/(num(ex,'cy')||h||1));ctx.translate(-num(o,'x'),-num(o,'y'));await draw(el,layer)
    }else{
     let shape=attr(child(sp,'prstGeom'),'prst'),ln=child(sp,'ln'),fill=color(child(sp,'solidFill'),null)
     ctx.beginPath()
     if(type==='cxnSp'||shape==='line'){ctx.moveTo(0,0);ctx.lineTo(w,h)}
     else if(shape==='ellipse')ctx.ellipse(w/2,h/2,w/2,h/2,0,0,Math.PI*2)
     else ctx.roundRect(0,0,w,h,shape==='roundRect'?Math.min(w,h)*.16:0)
     if(fill){ctx.fillStyle=fill;ctx.fill()}
     if(ln&&!child(ln,'noFill')){ctx.strokeStyle=color(ln,'#34465c');ctx.lineWidth=num(ln,'w',12700);ctx.stroke()}
     await image(el,layer,w,h)
     if(child(el,'txBody'))text(child(el,'txBody'),w,h,base||el)
    }
    ctx.restore()
   }
  }
  for(const l of layers)if(l===slide||attr(slide.root,'showMasterSp')!=='0')await draw(l.tree,l)
  const pic=await out.embedJpg(await (await new Promise(r=>canvas.toBlob(r,'image/jpeg',.94))).arrayBuffer())
  out.addPage([W/12700,H/12700]).drawImage(pic,{width:W/12700,height:H/12700});canvas.width=0
 }
 return warnings.size?'Revisa las fórmulas y los gráficos. Algunos pueden faltar o variar. Para máxima fidelidad, exporta desde PowerPoint.':'Revisa fuentes y elementos complejos.'
}
// Subconjunto de WMF para vistas previas de Equation Editor. No ejecuta objetos OLE.
function formula(d){
 const v=new DataView(d.buffer,d.byteOffset,d.byteLength),c=document.createElement('canvas'),g=c.getContext('2d'),fonts=[],decode=new TextDecoder('windows-1252')
 let x=0,y=0,font,drawn=false,align=0
 for(let j=18;j+6<=d.length;){
  const end=j+2*v.getUint32(j,true),id=v.getUint16(j+4,true);if(end<j+6||end>d.length)throw Error()
  const u=k=>v.getInt16(j+6+k*2,true)
  if(id===0x20c){
   if(u(1)<=0||u(0)<=0)throw Error()
   const f=Math.min(1400/u(1),800/u(0));c.width=Math.ceil(u(1)*f);c.height=Math.ceil(u(0)*f);g.scale(f,f)
  }else if(id===0x214){x=u(1);y=u(0)}
  else if(id===0x213){g.beginPath();g.moveTo(x,y);g.lineTo(x=u(1),y=u(0));g.stroke()}
  else if(id===0x12e)align=u(0)
  else if([0x2fa,0x2fb,0x2fc].includes(id)){
   let i=fonts.indexOf(null)
   fonts[i<0?fonts.length:i]={id,size:Math.abs(u(0)),italic:d[j+16],face:decode.decode(d.slice(j+24,end)).split('\0')[0],width:Math.abs(u(1))}
  }else if(id===0x1f0&&u(0)>=0)fonts[u(0)]=null
  else if(id===0x12d){
   let f=fonts[u(0)];if(f?.id===0x2fb)font=f
   if(f?.id===0x2fa)g.lineWidth=f.width||4
  }else if(id===0xa32&&font){
   let n=u(2),start=j+14+(u(3)&6?8:0),pos=start+n+(n%2)
   if(n<0||pos>end)throw Error()
   g.font=(font.italic?'italic ':'')+font.size+'px "Times New Roman",serif'
   g.textBaseline='alphabetic'
   let a=align&1?x:u(1),b=align&1?y:u(0)
   for(let k=0;k<n;k++){
    let ch=decode.decode(d.subarray(start+k,start+k+1))
    if(font.face==='Symbol')ch=({D:'Δ',p:'π',q:'θ',w:'ω',a:'α',b:'β',m:'μ','®':'→','×':'·','-':'−','¥':'∞','±':'±','£':'≤','³':'≥'})[ch]||ch
    g.fillText(ch,a,b);drawn=true;a+=pos+2*k+2<=end?v.getInt16(pos+2*k,true):g.measureText(ch).width
   }
  }
  j=end
 }
 if(!drawn)throw Error()
 return c
}
