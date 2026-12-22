"""Read the *actual* BAS embedded bytes and compare a portable table interpreter
to the frozen upstream oracle. Does not claim to execute Excel/VBA."""
from pathlib import Path
import base64,struct,re,json,time,math
root=Path(__file__).resolve().parent.parent
def blob(file):
    s=''.join(p.read_text('ascii') for p in sorted(file.parent.glob(file.stem+'Part*.bas')))
    compressed=base64.b64decode(''.join(re.findall(r'PutChunk buffer, position, "([A-Za-z0-9+/=]+)"',s)),validate=True)
    size,=struct.unpack_from('<I',compressed,0); pos=4; raw=bytearray()
    while len(raw)<size:
        control=compressed[pos];pos+=1
        if control<128:
            n=control+1;raw.extend(compressed[pos:pos+n]);pos+=n
        else:
            n=control-128+3;distance,=struct.unpack_from('<H',compressed,pos);pos+=2
            assert 0<distance<=len(raw)
            for _ in range(n):raw.append(raw[-distance])
    assert pos==len(compressed) and len(raw)==size
    return raw
class Reader:
 def __init__(self,data):self.data=data;self.pos=0
 def u8(self):v=self.data[self.pos];self.pos+=1;return v
 def u16(self):v,=struct.unpack_from('<H',self.data,self.pos);self.pos+=2;return v
 def text(self):n=self.u16();s=self.data[self.pos:self.pos+n*2].decode('utf-16-le');self.pos+=n*2;return s
 def f32(self):v,=struct.unpack_from('<f',self.data,self.pos);self.pos+=4;return v
 def done(self):assert self.pos==len(self.data)
r=Reader(blob(root/'modules/modNDDataBlob.bas'))
assert bytes(r.u8() for _ in range(4))==b'NDB1'
states,width,n,other=r.u16(),r.u16(),r.u16(),r.u8()
alphabet={chr(r.u16()):r.u8() for _ in range(n)}
tr=[[r.u16() for _ in range(width)] for _ in range(states)]
winners=[[r.u8() for _ in range(10)] for _ in range(states)]
rules=[None]
for _ in range(r.u16()):
 sizes=[r.u8() for _ in range(r.u8())]
 cases=[]
 for c in range(7):
  if not r.u8():cases.append(None);continue
  commands=[]
  for _ in sizes:
   a=r.u8();commands.append((a,r.text() if a else ''))
  cases.append(commands)
 rules.append((sizes,cases))
cache={r.text():r.u8() for _ in range(r.u16())}
weights=[r.f32() for _ in range(r.u16())];r.done()
assert len(weights)==1089 and len(cache)==1152 and len(rules)==125
inp=[[weights[1056+j]+sum(weights[i*16+k]*weights[544+k*16+j] for k in range(16)) for j in range(16)] for i in range(34)]
modelalphabet='абвгґдеєжзиіїйклмнопрстуфхцчшщьюя'
def classifier(w):
 if w in cache:return cache[w]
 h=[0.]*16
 for c in w[-20:].rjust(20,'-'):
  idx=modelalphabet.find(c)+1
  h=[max(0,inp[idx][j]+sum(h[k]*weights[800+k*16+j] for k in range(16))) for j in range(16)]
 return 1 if weights[1088]+sum(h[j]*weights[1072+j] for j in range(16))>=0 else 2
def apply(word,c,g,slot,last,corrected):
 low=word.lower()
 if slot==0:
  if not last and sum(ch in 'аоуеиіяюєї' for ch in low)==1:return word
  if corrected and low=='пікассо':return word
  if (g==1 and low.endswith(('ой','ий','ій','их'))) or (g==2 and low.endswith(('а','я'))):slot=classifier(low)
 state=0
 for ch in low:state=tr[state][alphabet.get(ch,other)]
 rule=winners[state][(g-1)*5+slot]
 if not rule:return word
 sizes,cases=rules[rule];commands=cases[c]
 if commands is None:return word
 p=len(word)-sum(sizes)
 if p<0:return word
 out=word[:p]
 for size,(a,v) in zip(sizes,commands):
  x=word[p:p+size];p+=size;out+=x if a==0 else x+v if a==1 else v
 return ''.join(ch.lower() if word[min(i,len(word)-1)]==word[min(i,len(word)-1)].lower() else ch.upper() for i,ch in enumerate(out))
def decline(name,g,c,corrected=False):
 if c==0:return name
 return ' '.join('-'.join(apply(w,c,g,slot,k==len(parts)-1,corrected) for k,w in enumerate(parts)) for slot,part in zip([0,3,4],name.split(' ')) for parts in [part.split('-')])
rows=json.loads((root/'test/reference.json').read_text())
t=Reader(blob(root/'test/modNDTestData.bas'))
assert t.u16()==len(rows)
for row in rows:
 assert t.text()==row['id'] and t.text()==row['name']
 assert t.u8()==(1 if row['gender']=='masculine' else 2)
 assert [t.text() for _ in range(7)]==row['expected']
classes=json.loads((root/'test/classifier-reference.json').read_text())
assert t.u16()==len(classes)
for item in classes:
 assert t.text()==item['word']
 expected=1 if item['wordClass']=='noun' else 2
 assert t.u8()==expected
 assert classifier(item['word'].lower())==expected,item
t.done()
print(f'Classifier parity: {len(classes)}/{len(classes)}')
matches=0;corrections=[];fail=[]
for row in rows:
 g=1 if row['gender']=='masculine' else 2
 for c,expected in enumerate(row['expected']):
  got=decline(row['name'],g,c)
  if got!=expected:fail.append((row['id'],c,expected,got))
  else:matches+=1
  corr=decline(row['name'],g,c,True)
  if corr!=got:corrections.append((row['id'],c,got,corr))
assert not fail,fail[:20]
assert len(corrections)>0 and all('пікасс' in r[2].lower() and r[3].split()[0].lower()=='пікассо' for r in corrections)
print(f'Embedded tables: {states} states x {width} classes; {len(rules)-1} rules; {len(cache)} cached classes; {len(weights)} weights')
print(f'Exact upstream parity: {matches}/{len(rows)*7}')
print('Corrected upstream differences:',json.dumps(corrections,ensure_ascii=False))
# ASCII and import-safe CRLF, short physical lines, no external operations in production.
for p in (root/'modules').glob('*.bas'):
 content=p.read_bytes();content.decode('ascii')
 assert b'\n' not in content.replace(b'\r\n',b'')
 assert max(map(len,content.splitlines()))<1023
 # Scan executable code only. Comments mention the excluded APIs.
 for line in content.decode().splitlines():
  if line.lstrip().startswith("'"):continue
  assert not re.search(r'\b(CreateObject|GetObject|Shell|Declare|Open\s+.+\s+For\s+|WScript|XMLHTTP)\b',line,re.I),(p,line)
print('Production source audit: ASCII/CRLF, line lengths, no process/network/COM/WinAPI/file open.')
