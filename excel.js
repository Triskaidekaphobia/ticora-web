import SSF from 'ssf'
const rgb=x=>/^[0-9a-f]{8}$/i.test(x?.argb)?'#'+x.argb.slice(-6):''
export function sheetTable(sheet,book,notes){
 const el=document.createElement('div'),title=document.createElement('h3');title.textContent=sheet.name;el.append(title)
 const rows=[]
 sheet.eachRow(row=>{if(!row.hidden)rows.push(row)})
 let cols=Array.from({length:sheet.columnCount},(_,i)=>i+1).filter(i=>!sheet.getColumn(i).hidden)
 for(let start=0;start<cols.length;start+=10){
 const table=document.createElement('table'),group=document.createElement('colgroup'),part=cols.slice(start,start+10)
 table.append(group);el.append(table)
 for(const n of part){
 const weight=k=>Math.min(60,Math.max(6,sheet.getColumn(k).width||12));const col=document.createElement('col');col.style.width=100*weight(n)/part.reduce((a,k)=>a+weight(k),0)+'%';group.append(col)
 }
 const seen=new Set()
 for(const [ri,row] of rows.entries()){
 const tr=table.insertRow()
 for(const [ci,n] of part.entries()){
 const c=row.getCell(n).master
 if(seen.has(c.address))continue
 seen.add(c.address)
 const td=tr.insertCell()
 if(c.isMerged){
 for(let j=ci+1;j<part.length&&row.getCell(part[j]).master===c;j++)td.colSpan++
 for(let j=ri+1;j<rows.length&&rows[j].getCell(n).master===c;j++)td.rowSpan++
 }
 const v=c.formula?c.result:c.value
 let text=c.text
 if(c.formula&&v==null){text='='+c.formula;notes.add('Hay fórmulas sin resultado guardado. Recalcula y guarda en Excel.')}
 else if(v instanceof Date||typeof v==='number'){
 const isDate=v instanceof Date,serial=isDate?v.getTime()/86400000+25569-(book.properties.date1904?1462:0):v
 try{text=SSF.format(c.numFmt|| (isDate?'dd/mm/yyyy':'General'),serial,{date1904:!!book.properties.date1904})}catch{text=isDate?v.toISOString().slice(0,10):String(v);notes.add('Revisa los formatos personalizados.')}
 td.style.textAlign='right'
 }else if(typeof v==='boolean')text=v?'VERDADERO':'FALSO'
 td.textContent=text
 const st=td.style
 if(c.font?.bold)st.fontWeight='bold'
 if(c.font?.italic)st.fontStyle='italic'
 if(c.font?.underline)st.textDecoration='underline'
 if(rgb(c.fill?.fgColor))st.backgroundColor=rgb(c.fill.fgColor)
 if(rgb(c.font?.color))st.color=rgb(c.font.color)
 if(c.alignment?.horizontal)st.textAlign=c.alignment.horizontal
 }
 }
 }
 return el
}
