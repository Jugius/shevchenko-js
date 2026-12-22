// Generate independent full-name outputs from the pinned upstream library.
const fs=require('fs');
const path=require('path');
const s=require('shevchenko');
const cases=JSON.parse(fs.readFileSync(path.resolve(__dirname,'../test/cases.json'),'utf8'));
const methods=[s.inNominative,s.inGenitive,s.inDative,s.inAccusative,s.inInstrumental,s.inLocative,s.inVocative];
(async()=>{
 const rows=[];
 for(const c of cases){
  const input={gender:c.gender,familyName:c.familyName,givenName:c.givenName,patronymicName:c.patronymicName};
  const expected=[];
  for(const method of methods){const r=await method(input);expected.push([r.familyName,r.givenName,r.patronymicName].join(' '))}
  rows.push({id:c.id,name:[c.familyName,c.givenName,c.patronymicName].join(' '),gender:c.gender,expected});
 }
 fs.writeFileSync(path.resolve(__dirname,'../test/reference.json'),JSON.stringify(rows,null,2)+'\n');
})();
