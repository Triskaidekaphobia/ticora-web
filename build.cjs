const modules=fsPath=>require('fs').existsSync(fsPath)?fsPath:'../'+fsPath
const fs=require('fs'),read=p=>fs.readFileSync(modules(p),'utf8')
const script=require('esbuild').buildSync({entryPoints:['app.js'],bundle:true,minify:true,write:false,platform:'browser',define:{OCRJS:JSON.stringify(read('node_modules/tesseract.js-core/tesseract-core-lstm.wasm.js')+'\n;'+read('node_modules/tesseract.js/dist/worker.min.js')),SPANISH:JSON.stringify(fs.readFileSync(modules('node_modules/@tesseract.js-data/spa/4.0.0_best_int/spa.traineddata.gz')).toString('base64')),CONFIG:read('firebase-config.json'),WORKER:JSON.stringify(read('node_modules/pdfjs-dist/build/pdf.worker.min.mjs'))}}).outputFiles[0].text
fs.mkdirSync('dist',{recursive:true})
let licenses=['pdfjs-dist/LICENSE','pdf-lib/LICENSE.md','jszip/LICENSE.markdown','tesseract.js/LICENSE.md','tesseract.js-core/LICENSE'].map(p=>read('node_modules/'+p)).join('\n')
fs.writeFileSync('dist/index.html',read('page.html')+'<script>'+script.replace(/<\/script/gi,'<\\/script')+'</script><template>'+licenses.replaceAll('<','&lt;')+'</template>')
