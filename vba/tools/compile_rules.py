"""Compile pinned regex rules to a native VBA-friendly deterministic automaton.
No regex library is needed on the destination machine.
"""
import json,re,sys,collections
from re import _parser as P, _constants as C
from pathlib import Path
base=Path(__file__).resolve().parent
data=json.loads((base/'upstream.json').read_text())
rules=data['rules']
# Input to VBA is a validated single-line name part, lowercased.
# ASCII digit class and non-ASCII explicit literals match the JS regex semantics.
chars=set()
def gather(seq):
 for op,arg in seq:
  if op in (C.LITERAL,C.NOT_LITERAL): chars.add(chr(arg))
  elif op==C.IN:
   for a,b in arg:
    if a==C.LITERAL:chars.add(chr(b))
    elif a==C.RANGE:chars.update(chr(x) for x in range(b[0],b[1]+1))
  elif op==C.SUBPATTERN:gather(arg[3])
  elif op==C.BRANCH:
   for branch in arg[1]:gather(branch)
  elif op in (C.MAX_REPEAT,C.MIN_REPEAT):gather(arg[2])
  elif op in (C.ASSERT,C.ASSERT_NOT):gather(arg[1])
for r in rules:gather(P.parse(r['pattern']['find'],0))
for s in ('0','1','2','3','4','5','6','7','8','9',' ','\t','\n','\r'):chars.add(s)
alphabet=sorted(chars)
# Other bucket means a non-whitespace, non-digit literal not mentioned in regex.
alphabet+=['<OTHER>','<START>','<END>']
nA=len(alphabet);other=nA-3;begin=nA-2;end=nA-1
normal=set(range(nA-2))
def category(c,x):
 v=alphabet[x]
 if c==C.CATEGORY_DIGIT:return len(v)==1 and v in '0123456789'
 if c==C.CATEGORY_NOT_DIGIT:return not category(C.CATEGORY_DIGIT,x)
 if c==C.CATEGORY_SPACE:return len(v)==1 and v.isspace()
 if c==C.CATEGORY_NOT_SPACE:return not category(C.CATEGORY_SPACE,x)
 raise ValueError(c)
def mask(xs):
 return sum(1<<x for x in xs)
eps=[];edges=[];final={}
def new():
 i=len(eps);eps.append([]);edges.append([]);return i
def arc(s,t,xs):edges[s].append((mask(xs),t))
def seq_frag(seq):
 a=new();b=a
 for op,arg in seq:
  p,q=frag(op,arg);eps[b].append(p);b=q
 return a,b
def frag(op,arg):
 a,b=new(),new()
 if op==C.LITERAL:arc(a,b,[alphabet.index(chr(arg))])
 elif op==C.NOT_LITERAL:arc(a,b,normal-{alphabet.index(chr(arg))})
 elif op==C.ANY:arc(a,b,[x for x in normal if alphabet[x] not in ('\r','\n','\u2028','\u2029')])
 elif op==C.IN:
  xs=set();neg=False
  for k,v in arg:
   if k==C.NEGATE:neg=True
   elif k==C.LITERAL:xs.add(alphabet.index(chr(v)))
   elif k==C.CATEGORY:xs.update(x for x in normal if category(v,x))
   elif k==C.RANGE:xs.update(alphabet.index(chr(x)) for x in range(v[0],v[1]+1))
   else:raise ValueError(k)
  arc(a,b,normal-xs if neg else xs)
 elif op==C.CATEGORY:arc(a,b,[x for x in normal if category(arg,x)])
 elif op==C.AT:
  if arg==C.AT_BEGINNING:arc(a,b,[begin])
  elif arg==C.AT_END:arc(a,b,[end])
  else:raise ValueError(arg)
 elif op==C.SUBPATTERN:
  p,q=seq_frag(arg[3]);eps[a].append(p);eps[q].append(b)
 elif op==C.BRANCH:
  for branch in arg[1]:
   p,q=seq_frag(branch);eps[a].append(p);eps[q].append(b)
 elif op in (C.MAX_REPEAT,C.MIN_REPEAT):
  lo,hi,items=arg
  pos=a
  for _ in range(lo):
   p,q=seq_frag(items);eps[pos].append(p);pos=q
  if hi==C.MAXREPEAT:
   p,q=seq_frag(items);eps[pos].extend([b,p]);eps[q].append(pos)
  else:
   for _ in range(hi-lo):
    p,q=seq_frag(items);eps[pos].extend([b,p]);pos=q
   eps[pos].append(b)
 else:raise ValueError((op,arg))
 return a,b
root=new()
arc(root,root,normal|{begin})
negative_id=len(rules)
for i,r in enumerate(rules):
 parsed=list(P.parse(r['pattern']['find'],0))
 if any(op==C.ASSERT_NOT for op,_ in parsed):
  assert i==98 and parsed[0][0]==C.AT and parsed[1][0]==C.ASSERT_NOT
  neg=[parsed[0]]+list(parsed[1][1][1])
  a,b=seq_frag(neg);eps[root].append(a);final[b]=negative_id
  parsed=[parsed[0]]+parsed[2:]
 a,b=seq_frag(parsed);eps[root].append(a);final[b]=i
print('NFA',len(eps),'alphabet',nA,flush=True)
# Precompute epsilon closures and edge sets using Python integer bitmaps.
def closure_one(i):
 seen={i};stack=[i]
 while stack:
  p=stack.pop()
  for q in eps[p]:
   if q not in seen:seen.add(q);stack.append(q)
 return mask(seen)
cl=[closure_one(i) for i in range(len(eps))]
moves=[]
for i in range(len(eps)):
 row=[0]*nA
 for xs,t in edges[i]:
  for x in range(nA):
   if xs>>x&1:row[x]|=cl[t]
 moves.append(row)
def iterbits(bits):
 while bits:
  bit=bits&-bits;yield bit.bit_length()-1;bits-=bit
start=cl[root];states=[start];index={start:0};transition=[];matches=[]
for bits in states:
 out=[0]*nA
 hits=[]
 for i in iterbits(bits):
  if i in final:hits.append(final[i])
  for a,dst in enumerate(moves[i]):
   out[a]|=dst
 if negative_id in hits and 98 in hits:hits.remove(98)
 matches.append(sorted(i for i in hits if i!=negative_id))
 row=[]
 for b in out:
  if b not in index:index[b]=len(states);states.append(b)
  row.append(index[b])
 transition.append(row)
 if len(states)>100000:raise RuntimeError('DFA expansion exceeded limit')
print('DFA',len(states),'transitions',len(states)*nA,flush=True)
# Minimize DFA by partition-refinement; exact same hit list required.
groups={}
part=[groups.setdefault(tuple(m),len(groups)) for m in matches]
while True:
 groups={}
 p2=[groups.setdefault((part[i],*(part[d] for d in row)),len(groups)) for i,row in enumerate(transition)]
 if len(set(p2))==len(set(part)):break
 part=p2
reps={}
for i,p in enumerate(p2):reps.setdefault(p,i)
trans=[[p2[d] for d in transition[reps[p]]] for p in range(len(reps))]
hits=[matches[reps[p]] for p in range(len(reps))]
print('minimized',len(trans),'transitions',len(trans)*nA,flush=True)
assert p2[0]==0 and len(trans)<65536
out={'alphabet':alphabet,'transition':trans,'matches':hits,'other':other,'start':begin,'end':end}
(base/'dfa.json').write_text(json.dumps(out,ensure_ascii=False,separators=(',',':')))
def match(s):
 state=trans[0][begin]
 for c in s.lower():state=trans[state][alphabet.index(c) if c in alphabet[:-3] else other]
 return hits[trans[state][end]]
# Seeded stress test against original regular expressions, incl. names and random substrings.
import random
rng=random.Random(1337)
input_cases=json.loads((base.parent/'test/cases.json').read_text())
words=[p for c in input_cases for f in ['familyName','givenName','patronymicName'] for p in c[f].split('-')]
words+=list(data['cache'])
words += [''.join(rng.choices('абвгґдеєжзиіїйклмнопрстуфхцчшщьюя0123456789-’',k=rng.randint(1,16))) for _ in range(6000)]
words += [rng.choice(words)+ending for ending in ('ин','ий','ок','ець','ня','ій','ар','ів') for _ in range(100)]
compiled=[re.compile(r['pattern']['find'],re.I|re.ASCII) for r in rules]
# Python ASCII flag also limits case folding of Cyrillic; compare on lowercase, as the VBA engine does.
for w in words:
 expected=[i for i,r in enumerate(compiled) if r.search(w.lower())]
 actual=match(w)
 if expected!=actual:raise AssertionError((w,expected,actual))
print('DFA parity verified:',len(words),'word parts',flush=True)
