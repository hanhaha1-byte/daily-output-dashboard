const fs=require('fs')
const read=name=>fs.readFileSync('netlify-site/'+name,'utf8')
let html=read('index.html')
for(const name of ['exceljs.min.js','app.js']){
 const code=read(name).replace(/<\/script/gi,'<\\/script')
 html=html.replace('<script src="'+name+'"></script>',()=>'<script>\n'+code+'\n</script>')
}
fs.writeFileSync('HJH.html',html+'\n<!-- ExcelJS 4.4.0\n'+read('LICENSE')+'\n-->')
