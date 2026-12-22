"""Generate ASCII-only VBA data from pinned shevchenko.js rules and model.
Runtime has no dependencies. Build-time input is MIT licensed upstream data.
"""
from pathlib import Path
import json,struct,base64,collections,itertools
base=Path(__file__).resolve().parent; dest=base.parent/'modules'; test=base.parent/'test'
src=json.loads((base/'upstream.json').read_text()); d=json.loads((base/'dfa.json').read_text())
rules=src['rules']; tr=d['transition']
# Only states accessible from a single start marker and ordinary characters.
states=[tr[0][d['start']]]; indexes={states[0]:0}; transitions=[]; matches=[]
for orig in states:
    row=[]
    for nxt in tr[orig][:d['start']]:
        if nxt not in indexes:indexes[nxt]=len(states);states.append(nxt)
        row.append(indexes[nxt])
    transitions.append(row);matches.append(d['matches'][tr[orig][d['end']]])
# Identical transition columns can share an alphabet class.
columns={}; colmap=[]
for col in zip(*transitions):colmap.append(columns.setdefault(col,len(columns)))
width=len(columns);cols=list(columns)
matrix=[[col[i] for col in cols] for i in range(len(states))]
case_names=['nominative','genitive','dative','accusative','instrumental','locative','vocative']
slots=[('familyName',None),('familyName','noun'),('familyName','adjective'),('givenName','noun'),('patronymicName',None)]
def winner(ids,gender,app,wc):
    candidates=[]
    for i in ids:
        r=rules[i];specific=app in r['applicationType']
        if gender not in r['gender']:continue
        if r['applicationType'] and not specific:continue
        if app=='patronymicName' and not specific:continue
        if wc and r['wordClass']!=wc:continue
        candidates.append((-r['priority'],-int(specific),i))
    return min(candidates)[2]+1 if candidates else 0
b=bytearray()
def u8(x):b.extend(struct.pack('<B',x))
def u16(x):b.extend(struct.pack('<H',x))
def string(s):
    a=s.encode('utf-16-le');u16(len(a)//2);b.extend(a)
b.extend(b'NDB1');u16(len(states));u16(width);u16(len(d['alphabet'][:d['other']]));u8(colmap[d['other']])
for i,c in enumerate(d['alphabet'][:d['other']]):u16(ord(c));u8(colmap[i])
for row in matrix:
    for t in row:u16(t)
for ids in matches:
    for g in ['masculine','feminine']:
        for app,wc in slots:u8(winner(ids,g,app,wc))
u16(len(rules))
import re
for rule in rules:
    sizes=[int(x) for x in re.findall(r'\(\.\{(\d+)\}\)',rule['pattern']['modify'])]
    assert len(sizes)<=3 and ''.join('(.{'+str(n)+'})' for n in sizes)+'$'==rule['pattern']['modify']
    u8(len(sizes))
    for n in sizes:u8(n)
    for case in case_names:
        commands=rule['grammaticalCases'][case]
        u8(1 if commands else 0)
        if commands:
            cmd=commands[0]
            for group in range(len(sizes)):
                action=cmd.get(str(group));u8({None:0,'append':1,'replace':2}[action['action'] if action else None])
                if action:string(action['value'])
cache=src['cache'];u16(len(cache))
for word,wc in sorted(cache.items()):string(word);u8(1 if wc=='noun' else 2)
weights=base64.b64decode(src['model']['weightData']);assert len(weights)==1089*4
u16(len(weights)//4);b.extend(weights)
def compress(raw):
    raw=bytes(raw)
    # Simple LZ-style byte stream, decoded with pure VBA (no DLL).
    out=bytearray(struct.pack('<I',len(raw))); positions={}; pos=0; literals=bytearray()
    def flush():
        while literals:
            n=min(128,len(literals));out.append(n-1);out.extend(literals[:n]);del literals[:n]
    while pos<len(raw):
        key=raw[pos:pos+3];prev=positions.get(key,-1);n=0
        if prev>=0 and 0<pos-prev<=65535 and len(key)==3:
            limit=min(130,len(raw)-pos)
            while n<limit and raw[prev+n]==raw[pos+n]:n+=1
        if n>=3:
            flush();out.append(128+n-3);out.extend(struct.pack('<H',pos-prev))
            for i in range(pos,pos+n):positions[raw[i:i+3]]=i
            pos+=n
        else:
            positions[key]=pos;literals.append(raw[pos]);pos+=1
            if len(literals)==128:flush()
    flush();return out

def render_blob(module,function,raw,path):
    for old in path.parent.glob(module+'Part*.bas'):old.unlink()
    encoded=base64.b64encode(compress(raw)).decode()
    chunks=[encoded[i:i+240] for i in range(0,len(encoded),240)]
    groups=[chunks[i:i+64] for i in range(0,len(chunks),64)]
    lines=[f'Attribute VB_Name = "{module}"','Option Explicit','',
      "' Generated from shevchenko.js 4.0.3 (MIT). See LICENSE-upstream.txt.",
      "' ASCII-only source containing compressed, embedded data.",
      f'Public Function {function}() As String','    Dim buffer As String','    Dim position As Long',
      f'    buffer = String$({len(encoded)}&, " ")','    position = 1']
    for i in range(len(groups)):lines.append(f'    {module}Fill{i+1:03} buffer, position')
    lines += [f'    {function} = buffer','End Function','']
    path.write_bytes(('\r\n'.join(lines)+'\r\n').encode('ascii'))
    # Keep each generated module well under the traditional VBA code limits.
    for i,group in enumerate(groups,1):
        name=f'{module}Part{i:03}'
        lines=[f'Attribute VB_Name = "{name}"','Option Explicit','',
               "' Generated data chunk (MIT). Do not edit.",
               f'Public Sub {module}Fill{i:03}(ByRef buffer As String, ByRef position As Long)']
        lines += [f'    PutChunk buffer, position, "{chunk}"' for chunk in group]
        lines+=['End Sub','','Private Sub PutChunk(ByRef buffer As String, ByRef position As Long, ByVal chunk As String)',
                 '    Mid$(buffer, position, Len(chunk)) = chunk','    position = position + Len(chunk)','End Sub','']
        (path.parent/(name+'.bas')).write_bytes(('\r\n'.join(lines)+'\r\n').encode('ascii'))
    print(module,len(groups),'parts',len(encoded),'encoded characters')

render_blob('modNDDataBlob','ND_EncodedData',b,dest/'modNDDataBlob.bas')
print('Runtime DFA:',len(states),'states',width,'classes',len(matrix)*width,'transitions; data',len(b),'bytes')
# A separate optional module contains oracle outputs, not production code.
b=bytearray()
rows=json.loads((test/'reference.json').read_text())
u16(len(rows))
for row in rows:
    string(row['id']);string(row['name']);u8(1 if row['gender']=='masculine' else 2)
    for v in row['expected']:string(v)
classes=json.loads((test/'classifier-reference.json').read_text())
u16(len(classes))
for item in classes:string(item['word']);u8(1 if item['wordClass']=='noun' else 2)
render_blob('modNDTestData','ND_EncodedTestData',b,test/'modNDTestData.bas')
print('Test data:',len(rows),'rows',len(b),'bytes')
