const fs=require('node:fs'),assert=require('node:assert/strict')
global.ExcelJS=require('./netlify-site/exceljs.min.js')
const {read,calculate,excel}=require('./netlify-site/app.js')
async function test(){
  const inputs=['mes_prod','sap_sales'].map(k=>fs.readFileSync('input/'+k+'_20261221.csv','utf8'))
  const files=await Promise.all(inputs.map((s,i)=>read(new File([s],'test.csv'),i)))
  const data=calculate(files)
  assert.deepEqual(data.totals,[1800,1760,19,1400,65500])
  const output=new ExcelJS.Workbook()
  await output.xlsx.load(await excel(data))
  assert.equal(output.getWorksheet('일일실적').getCell('G10').value,65500)
  for(let i=5;i<=9;i++)assert.equal(output.getWorksheet('합계_대조표').getCell('D'+i).value,0)
  for(const [t,text] of inputs.entries()){
    const book=new ExcelJS.Workbook()
    book.addWorksheet('자료').addRows(text.trim().split(/\r?\n/).map(s=>s.split(',')))
    assert.deepEqual(await read(new File([await book.xlsx.writeBuffer()],'자료.xlsx'),t),files[t])
  }
  assert.throws(()=>calculate([files[0],[['2026-12-20','A',1,1]]]),/최신 일자/)
  await assert.rejects(read(new File([inputs[0].replace('980','')],'test.csv'),0),/2행/)
  console.log('PASS')
}
test().catch(e=>{console.error(e.message);process.exitCode=1})
