const names=['MES','SAP']
const fields=[['일자','품목코드','라인','계획','실적','불량'],['일자','품목코드','출고','매출(천원)']]
const headers=['품목코드','라인','계획','생산','불량','출고','매출(천원)']
function check(ok,message){if(!ok)throw Error(message)}
function csv(text){
  const rows=[]
  let row=[],field='',quoted=false
  text=text.replace(/\r\n?/g,'\n')+'\n'
  for(let i=0;i<text.length;i++){
    const c=text[i]
    if(c==='"'){
      if(quoted&&text[i+1]==='"'){field+='"';i++}
      else {
        check(quoted?/[,\n]/.test(text[i+1]):!field,'CSV 따옴표를 확인하세요.')
        quoted=!quoted
      }
    }else if(!quoted&&(c===','||c==='\n')){
      row.push(field);field=''
      if(c==='\n'){rows.push(row);row=[]}
    }else field+=c
  }
  check(!quoted,'CSV 따옴표가 닫히지 않았습니다.')
  return rows
}
async function read(file,t){
  const buf=await file.arrayBuffer()
  let rows=[]
  if(/\.csv$/i.test(file.name)){
    let text
    try{text=new TextDecoder('utf-8',{fatal:true}).decode(buf)}
    catch{text=new TextDecoder('euc-kr',{fatal:true}).decode(buf)}
    rows=csv(text)
  }else{
    check(/\.xlsx$/i.test(file.name),'xlsx 또는 csv 파일을 선택하세요.')
    try{
      const book=new ExcelJS.Workbook()
      await book.xlsx.load(buf)
      book.worksheets[0].eachRow((row,n)=>{
        rows[n-1]=row.values.slice(1).map(x=>x?.richText?x.richText.map(p=>p.text).join(''):x)
      })
    }catch{throw Error('엑셀 파일을 열 수 없습니다. 첫 시트를 CSV로 저장해 다시 올려주세요.')}
  }
  const head=(rows[0]||[]).map(x=>String(x).replace(/\s/g,''))
  const indices=fields[t].map(h=>{
    check(head.includes(h),'첫 행에 ‘'+h+'’ 열이 필요합니다.')
    check(head.indexOf(h)===head.lastIndexOf(h),h+' 열이 두 개 이상입니다.')
    return head.indexOf(h)
  })
  const out=[]
  rows.forEach((row,i)=>{
    if(!i||!row.some(x=>String(x??'').trim()))return
    const values=indices.map((j,k)=>{
      const x=row[j], loc=(i+1)+'행 ‘'+fields[t][k]+'’'
      check(typeof x==='string'||typeof x==='number'||x instanceof Date,loc+'에 값을 입력하세요. 수식은 값으로 붙여넣으세요.')
      const v=String(x).trim()
      check(v,loc+'이 비어 있습니다.')
      if(!k){
        const date=x instanceof Date?x.toISOString().slice(0,10):v.replace(/^(\d{4})[.\/-]?(\d{2})[.\/-]?(\d{2})$/,'$1-$2-$3')
        check(/^\d{4}-\d\d-\d\d$/.test(date)&&Number.isFinite(Date.parse(date))&&new Date(date).toISOString().startsWith(date),loc+' 날짜를 YYYY-MM-DD로 입력하세요.')
        return date
      }
      if(k===1)return v.toUpperCase()
      if(!t&&k===2){check(v!=='SAP 합계',loc+'에 다른 라인명을 사용하세요.');return v}
      check(/^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(v)&&Math.abs(Number(v.replaceAll(',','')))<=Number.MAX_SAFE_INTEGER,loc+' 숫자를 확인하세요.')
      return Number(v.replaceAll(',',''))
    })
    out.push(values)
  })
  check(out.length,'실적 데이터가 없습니다.')
  return out
}
const add=(a,b)=>Number((a+b).toFixed(10))
function calculate(files){
  const days=files.map(rows=>rows.reduce((d,r)=>r[0]>d?r[0]:d,''))
  check(days[0]===days[1],'최신 일자가 다릅니다. MES '+days[0]+' / SAP '+days[1]+' · 같은 날짜의 파일로 교체하세요.')
  const date=days[0],prev=new Date(Date.parse(date)-86400000).toISOString().slice(0,10)
  const groups=new Map(),warnings=[],raw=[0,0,0,0,0],changes=[]
  files.forEach((data,t)=>{
    const seen=new Set(),before=new Map(),today=new Map()
    for(const r of data){
      const [day,code]=r
      if(day!==date&&day!==prev)continue
      const nums=r.slice(t?2:3),map=day===date?today:before
      map.set(code,nums.map((n,k)=>add(map.get(code)?.[k]??0,n)))
      if(day!==date)continue
      const sig=JSON.stringify(r)
      if(seen.has(sig))warnings.push(names[t]+' '+code+' 중복 의심 행 포함')
      seen.add(sig)
      const line=t?'SAP 합계':r[2],key=JSON.stringify([code,line])
      const row=groups.get(key)||[code,line,null,null,null,null,null]
      nums.forEach((n,k)=>{
        const j=k+3*t
        raw[j]=add(raw[j],n)
        row[j+2]=add(row[j+2]??0,n)
      })
      groups.set(key,row)
    }
    if(!before.size)changes.push(names[t]+' 전일 자료 없음')
    else for(const code of new Set([...today.keys(),...before.keys()])){
      for(const k of t?[0,1]:[1]){
        const a=before.get(code)?.[k],b=today.get(code)?.[k],label=code+' '+headers[2+3*t+k]
        if(!a||b===undefined)changes.push(label+' 비교 불가')
        else{
          const pct=(b-a)*100/Math.abs(a)
          if(Math.abs(pct)>=10)changes.push(label+' '+(pct>0?'+':'')+pct.toFixed(1)+'%')
        }
      }
    }
  })
  const rows=[...groups.values()].sort((a,b)=>a[0].localeCompare(b[0])||Number(a[1]==='SAP 합계')-Number(b[1]==='SAP 합계'))
  const totals=raw.map((_,j)=>rows.reduce((sum,r)=>add(sum,r[j+2]??0),0))
  const audit=raw.map((n,j)=>[headers[j+2],n,totals[j],add(n,-totals[j]),n===totals[j]?'일치':'불일치'])
  const notes=[date+' · 원본 대조 '+audit.filter(r=>!r[3]).length+'/5 일치','전일 대비 ±10% 이상 · '+(changes.join(' / ')||'없음'),'확인 사항 · '+([...new Set(warnings)].join(' / ')||'없음')]
  rows.push(['전체 합계',null,...totals])
  return {date,rows,totals,audit,notes}
}
async function excel({date,rows,audit,notes}){
  const book=new ExcelJS.Workbook()
  function sheet(name,cols,body,subtitle){
    const s=book.addWorksheet(name,{views:[{state:'frozen',ySplit:4}],pageSetup:{orientation:'landscape',fitToPage:true,fitToHeight:0,fitToWidth:1}})
    cols.forEach((_,i)=>s.getColumn(i+1).width=i<2?23:18)
    function put(i,data,color,bold=false){
      const row=s.getRow(i)
      row.values=data;row.height=i===1?32:23
      row.eachCell({includeEmpty:true},c=>{
        c.font={name:'맑은 고딕',size:i===1?15:10,bold,color:{argb:i===4||i===1?'FFFFFFFF':'FF163552'}}
        c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF'+color}}
        c.alignment={vertical:'middle'}
        if(typeof c.value==='number')c.numFmt='#,##0.##########'
      })
    }
    put(1,[name+'   |   '+date],'163552',true)
    put(2,[subtitle],'E5F5F2')
    for(const i of [1,2])s.mergeCells(i,1,i,cols.length)
    put(4,cols,'087969',true)
    body.forEach((r,i)=>put(i+5,r,r[0]==='전체 합계'?'C4E4EF':r[1]==='SAP 합계'?'E1F3F1':i%2?'F3F6FA':'FFFFFF',r[0]==='전체 합계'))
  }
  sheet('일일실적',headers,rows,date+'   MES는 라인별, SAP는 품목별 합계입니다.')
  sheet('합계_대조표',['항목','원본 합계','보고서 합계','차이','일치 여부'],audit,notes[0])
  return book.xlsx.writeBuffer()
}
if(typeof document==='undefined')module.exports={read,calculate,excel}
else{
  const q=s=>document.querySelector(s),files=[null,null],buttons=[],urls=[]
  let version=0,demo=false
  function clear(){
    version++
    q('#result').hidden=true
    urls.splice(0).forEach(url=>URL.revokeObjectURL(url))
    q('#status').className=''
    q('#status').textContent=''
  }
  function reset(){
    clear();demo=false
    buttons.forEach((b,t)=>{
      files[t]=null;b.className='drop'
      b.querySelector('span').textContent='여기로 끌어 놓거나 클릭하세요'
      b.querySelector('strong').textContent='파일 선택  ＋'
    })
  }
  function message(text,error=false){
    q('#status').textContent=text
    q('#status').className=error?'error':''
  }
  function link(id,content,name){
    const url=URL.createObjectURL(new Blob([content]))
    urls.push(url);q(id).href=url;q(id).download=name
  }
  async function render(){
    if(!files.every(Boolean))return
    const current=version
    message('보고서 작성 중…')
    try{
      const data=calculate(files),buf=await excel(data)
      if(current!==version)return
      const {date,notes,rows,totals}=data,key=date.replaceAll('-','')
      const prefix=demo?'예시_':''
      link('#xlsx',buf,prefix+'일일실적보고서_'+key+'.xlsx')
      link('#md',notes.join('\n'),prefix+'요약_'+key+'.md')
      q('#date').textContent=(demo?'예시 · ':'')+date+' 실적'
      q('#notes').textContent=notes.join('\n')
      const metrics=q('#metrics'),table=q('table')
      metrics.replaceChildren();table.replaceChildren()
      const fmt=n=>typeof n==='number'?n.toLocaleString('ko-KR',{maximumFractionDigits:10}):n??'—'
      totals.forEach((n,i)=>{
        const box=document.createElement('div'),value=document.createElement('b')
        box.textContent=headers[i+2];value.textContent=fmt(n);box.append(value);metrics.append(box)
      })
      for(const r of [headers,...rows.slice(0,30),...(rows.length>30?[rows.at(-1)]:[])]){
        const tr=table.insertRow()
        r.forEach(v=>{const c=document.createElement(r===headers?'th':'td');c.textContent=fmt(v);tr.append(c)})
      }
      q('#result').hidden=false
      const mismatch=data.audit.some(r=>r[3])
      message((mismatch?'합계가 다릅니다. 대조표를 확인하세요.':'✓ 보고서 완성 · 원본 합계 5개 항목 모두 일치')+(rows.length>30?' · 상세 내역은 첫 30행만 표시합니다.':''),mismatch)
    }catch(e){if(current===version)message(e.message,true)}
  }
  const epochs=[0,0]
  async function upload(t,file){
    if(demo)reset()
    clear()
    const id=++epochs[t],b=buttons[t],label=b.querySelector('span')
    files[t]=null;b.className='drop';label.textContent='읽는 중…'
    try{
      const rows=await read(file,t)
      if(id!==epochs[t])return
      files[t]=rows;b.classList.add('ready')
      label.textContent=file.name+' · '+rows.length+'행'
      b.querySelector('strong').textContent='✓ 파일 교체'
      await render()
    }catch(e){
      if(id!==epochs[t])return
      label.textContent=file.name+' · '+e.message
      b.querySelector('strong').textContent='다시 선택'
      message(names[t]+' 파일을 확인하세요.',true)
    }
  }
  names.forEach((name,t)=>{
    const b=document.createElement('button'),input=document.createElement('input')
    input.type='file';input.accept='.xlsx,.csv'
    b.innerHTML='<svg width="50" height="50" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"><path d="'+(t?'M2 5h13v13H2z M15 9h4l3 5v4h-7 M8 18a2 2 0 1 1-4 0 2 2 0 1 1 4 0 M21 18a2 2 0 1 1-4 0 2 2 0 1 1 4 0':'M2 21V10l7 4v-4l6 4 1-11h4l2 18z M6 17h2m3 0h2m3 0h2')+'"/></svg>'+name+(t?' 출고·매출':' 생산 실적')+'<span></span><strong></strong>'
    b.onclick=()=>input.click()
    input.onchange=()=>{if(input.files.length)upload(t,input.files[0]);input.value=''}
    b.ondragover=e=>e.preventDefault()
    b.ondrop=e=>{
      e.preventDefault()
      if(e.dataTransfer.files.length===1)upload(t,e.dataTransfer.files[0])
      else message('각 칸에 파일을 하나씩 올려주세요.',true)
    }
    buttons.push(b);q('.grid').append(b)
  })
  function restart(){epochs[0]++;epochs[1]++;reset()}
  q('#reset').onclick=restart
  q('#demo').onclick=async()=>{
    restart();demo=true
    const id=version
    const samples=["일자,라인,품목코드,계획,실적,불량\n2026-12-20,A라인,P-101,1000,800,12\n2026-12-20,B라인,P-101,200,200,2\n2026-12-20,B라인,P-202,600,580,5\n2026-12-21,A라인,P-101,1000,980,12\n2026-12-21,B라인,P-101,200,200,2\n2026-12-21,B라인,P-202,600,580,5","일자,품목코드,출고,매출(천원)\n2026-12-20,P-101,950,47500\n2026-12-20,P-202,500,20000\n2026-12-21,P-101,950,47500\n2026-12-21,P-202,450,18000"]
    const parsed=await Promise.all(samples.map((s,t)=>read(new File([s],'sample.csv'),t)))
    if(id!==version)return
    buttons.forEach((b,t)=>{
      files[t]=parsed[t];b.classList.add('ready')
      b.querySelector('span').textContent='예시 자료 · 12월 20~21일'
      b.querySelector('strong').textContent='내 파일로 시작'
    })
    render()
  }
  reset()
}
