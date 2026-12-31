// Run with HyperFormula 3.1.0 installed outside the application.
const { HyperFormula } = require('hyperformula')
const fs = require('node:fs')
const assert = require('node:assert')
assert.equal(HyperFormula.version, '3.1.0')
const inputs = [
  ['East','Open',100,2], ['East','Closed',250,3], ['West','Open',75,1],
  ['North','Open',40,4], ['East','Open',60,2]
]
const cases = new Set()
const add = formula => cases.add('=' + formula)
for (let start = 1; start <= 5; start++) {
  for (let end = start; end <= 5; end++) {
    const range = col => col+start+':'+col+end
    for (const fn of ['SUM','MIN','MAX','AVERAGE','COUNT','MEDIAN','SUMSQ','COUNTA','ROWS']) {
      add(fn+'('+range('C')+')')
    }
    for (const condition of ['East','West','<>East','N*','?ast']) {
      add('COUNTIF('+range('A')+',"'+condition+'")')
      add('SUMIF('+range('A')+',"'+condition+'",'+range('C')+')')
    }
    add('SUMPRODUCT('+range('C')+','+range('D')+')')
    add('COUNTIFS('+range('B')+',"Open",'+range('C')+',">=60")')
    add('SUMIFS('+range('C')+','+range('B')+',"Open",'+range('D')+',">1")')
    add('INDEX('+range('C')+','+(end-start+1)+')')
    add('AVERAGE('+range('D')+')')
  }
  for (const n of [1,2,3,4,5]) {
    add('LEFT(A'+start+','+n+')')
    add('RIGHT(B'+start+','+n+')')
    add('MID(B'+start+','+n+',2)')
    add('ROUND(C'+start+'/7,'+n+')')
    add('IF(D'+start+'>'+n+',C'+start+'*D'+start+',0)')
    add('IFS(D'+start+'='+n+',"yes",1=1,"no")')
    add('SWITCH(D'+start+','+n+',1,0)')
  }
  for (const name of ['East','North','West','Missing']) {
    add('IFNA(VLOOKUP("'+name+'",A1:D'+start+',3,0),-1)')
    add('IFERROR(MATCH("'+name+'",A1:A'+start+',0),0)')
  }
  for (const fn of ['LEN','LOWER','UPPER']) add(fn+'(A'+start+')')
  add('SUM(C'+start+':D'+start+')')
}
for (const year of [1901,1999,2000,2024,2025,2028]) {
  for (const month of [1,2,3,6,9,12]) add('DATE('+year+','+month+',28)')
}
for (const n of [-10,-3,-1,0,1,2,4,8,27,100]) {
  for (const expr of ['ABS(@)','SIGN(@)','SQRT(ABS(@))','INT(@/3)','ROUND(@/3,2)','IFERROR(1/(@),99)']) add(expr.replace('@',n))
}
for (const key of [1,2,3,4,5,6,7,8,9,10]) {
  add('VLOOKUP('+key+',I1:J4,2,1)')
  add('HLOOKUP('+key+',K1:N2,2,1)')
  add('MATCH('+key+',I1:I4,1)')
}
for (const line of fs.readFileSync('tests/excel.tsv','utf8').split('\n')) {
  cases.delete(line.split('\t')[0])
}
const rows = inputs.map(r=>r.slice())
;[1,4,7,10].forEach((key,i) => { rows[i][8] = rows[0][10+i] = key; rows[i][9] = rows[1][10+i] = key*10 })
Array.from(cases).forEach((formula,i) => {
  rows[i] ??= []
  rows[i][6] = formula
})
const hf = HyperFormula.buildFromArray(rows, {
  licenseKey:'gpl-v3', precisionRounding:15, leapYear1900:true, nullDate:{year:1899,month:12,day:31}
})
let output = ''
Array.from(cases).forEach((formula,row) => {
  let result = hf.getCellValue({sheet:0,row,col:6})
  // HyperFormula 3.1 truncates INT toward zero. Excel rounds down.
  const integer = /^=INT[(](-?[0-9]+)[/]3[)]$/.exec(formula)
  if (integer) result = Math.floor(Number(integer[1]) / 3)
  if (!['number','string'].includes(typeof result)) throw Error(formula+' '+JSON.stringify(result))
  output += formula+'\t'+result+'\n'
})
hf.destroy()
fs.writeFileSync('tests/independent.tsv',output)
console.log(cases.size+' distinct cases')
