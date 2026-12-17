"""Private, department-assigned question banks imported from highlighted DOCX files."""
import hashlib,io,json,re,secrets,zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


TECHNICAL_DEPARTMENTS = ('Служба эксплуатации', 'Служба энергетики')
TECHNICAL_TICKET_COUNT = 70
ELECTRICAL_SUPPLEMENT = json.loads((Path(__file__).parent / 'electrical-group3.json').read_text())

def configure_department_bank(bank, department):
 if department == 'Служба кассиров':
  return dict(bank, selection=dict(bank.get('selection', {}), count=60, half=False, unique_by_text=True), test_seconds=3600)
 if department not in TECHNICAL_DEPARTMENTS:
  return bank
 result = dict(bank, selection=dict(bank.get('selection', {}), count=TECHNICAL_TICKET_COUNT))
 if department == 'Служба энергетики':
  questions = list(bank['questions'])
  seen = {' '.join(q['question'].split()).casefold() for q in questions}
  for q in ELECTRICAL_SUPPLEMENT['questions']:
   key = ' '.join(q['question'].split()).casefold()
   if key not in seen:
    questions.append(q)
    seen.add(key)
  result['questions'] = questions
  suffix = '-g3-' + ELECTRICAL_SUPPLEMENT['version'].rsplit('-', 1)[-1]
  if not result['version'].endswith(suffix):
   result['version'] += suffix
 return result

def question_count(bank, count=None):
 if count is None:
  count = len(bank['questions']) // 2 if bank.get('selection', {}).get('half') else bank.get('selection', {}).get('count', 20)
 if not isinstance(count, int) or isinstance(count, bool) or count < 1:
  raise ValueError('Некорректное количество вопросов в билете')
 return count if bank.get('selection', {}).get('unique_by_text') else min(count, len(bank['questions']))

def initialize_test_banks(c):
 c.executescript('''CREATE TABLE IF NOT EXISTS uploaded_test_banks(id TEXT PRIMARY KEY,department TEXT NOT NULL,name TEXT NOT NULL,version TEXT NOT NULL,bank TEXT NOT NULL,filename TEXT NOT NULL,data BLOB NOT NULL,size INTEGER NOT NULL,created INTEGER NOT NULL,created_by INTEGER NOT NULL,active INTEGER NOT NULL DEFAULT 1);
 CREATE INDEX IF NOT EXISTS uploaded_tests_department ON uploaded_test_banks(department,active,created);''')

def remove_bank(c,row):
 # Keep result snapshots and their display name, but remove the source and bank.
 for attempt in c.execute('SELECT id,questions,finished FROM attempts WHERE attraction=?',(row['id'],)).fetchall():
  if attempt['finished'] is None:
   discard_attempt(c,attempt['id'])
  else:
   qs=json.loads(attempt['questions'])
   for q in qs:q['test_name']=row['name']
   c.execute('UPDATE attempts SET questions=? WHERE id=?',(json.dumps(qs,ensure_ascii=False),attempt['id']))
 c.execute('DELETE FROM uploaded_test_banks WHERE id=?',(row['id'],))

def discard_attempt(c,aid):
 for table,column in [('test_question_assignments','attempt_id'),('technical_assignments','attempt_id'),('audit','attempt')]:c.execute('DELETE FROM '+table+' WHERE '+column+'=?',(aid,))
 c.execute('DELETE FROM attempts WHERE id=?',(aid,))

def active_bank(c,department):
 row=c.execute('SELECT id,department,name,version,bank FROM uploaded_test_banks WHERE department=? AND active=1 ORDER BY created DESC,id DESC LIMIT 1',(department,)).fetchone()
 return dict(row,bank=configure_department_bank(json.loads(row['bank']), department)) if row else None

def module_name(c,module):
 row=c.execute('SELECT name FROM uploaded_test_banks WHERE id=?',(module,)).fetchone()
 if row:return row['name']
 old=c.execute('SELECT questions FROM attempts WHERE attraction=? LIMIT 1',(module,)).fetchone()
 qs=json.loads(old['questions']) if old else []
 return qs[0].get('test_name',module) if qs else module

def question_key(question):
 text=re.sub(r'^\s*\d+[.)]\s+', '', question['question'])
 return ' '.join(text.split()).casefold()

def question_history(c,user_id,bank):
 if bank.get('selection', {}).get('unique_by_text'):
  # Include previous uploads and attempts made before assignment tracking existed.
  return c.execute('SELECT questions FROM attempts WHERE user_id=? AND finished IS NOT NULL ORDER BY started DESC,id DESC',(user_id,)).fetchall()
 return c.execute('SELECT a.questions FROM test_question_assignments ca JOIN attempts a ON a.id=ca.attempt_id WHERE ca.user_id=? AND ca.version=? AND a.finished IS NOT NULL ORDER BY ca.id DESC',(user_id,bank['version'])).fetchall()

def select_questions(bank,previous_attempts=(),count=None):
 count=question_count(bank,count)
 if bank.get('selection', {}).get('unique_by_text'):
  unique={}
  for q in bank['questions']:unique.setdefault(question_key(q),q['id'])
  if len(unique)<count:
   raise ValueError('Для теста кассиров нужны '+str(count)+' уникальных вопросов. В банке доступно '+str(len(unique))+'. Попросите администратора дополнить банк вопросов.')
  counts=dict.fromkeys(unique,0);previous=set()
  for index,old in enumerate(previous_attempts):
   seen={question_key(q) for q in json.loads(old['questions'])}&unique.keys()
   if index==0:previous=seen
   for key in seen:counts[key]+=1
  keys=list(unique);rng=secrets.SystemRandom();rng.shuffle(keys)
  keys.sort(key=lambda key:(counts[key]>0,counts[key],key in previous))
  chosen=[unique[key] for key in keys[:count]];rng.shuffle(chosen)
  return chosen
 ids=[q['id'] for q in bank['questions']];counts={qid:0 for qid in ids};previous=set()
 for index,old in enumerate(previous_attempts):
  seen={q['id'] for q in json.loads(old['questions']) if q['id'] in counts}
  if index==0:previous=seen
  for qid in seen:counts[qid]+=1
 rng=secrets.SystemRandom();rng.shuffle(ids);ids.sort(key=lambda qid:(counts[qid]>0,qid in previous,counts[qid]))
 if bank.get('selection',{}).get('gost') or bank.get('selection',{}).get('electrical'):
  quota=bank['selection'].get('gost') or bank['selection']['electrical'];topic='ГОСТ' if bank['selection'].get('gost') else 'ЭЛЕКТРОБЕЗОПАСНОСТ';questions={q['id']:q for q in bank['questions']}
  gost=[qid for qid in ids if topic in questions[qid].get('section','').upper()];other=[qid for qid in ids if qid not in set(gost)]
  if len(gost)<quota or len(other)<count-quota:raise ValueError('В банке недостаточно вопросов для билета: нужны '+str(quota)+' из обязательного раздела и '+str(count-quota)+' из остальных разделов')
  chosen=gost[:quota];sections=list({questions[qid].get('section','') for qid in other});rng.shuffle(sections)
  if len(sections)>count-quota:raise ValueError('Слишком много разделов для одного билета')
  for section in sections:chosen.append(next(qid for qid in other if questions[qid].get('section','')==section))
  chosen.extend(qid for qid in other if qid not in chosen and len(chosen)<count)
 else:chosen=ids[:count]
 rng.shuffle(chosen);return chosen

def parse_docx(raw,filename):
 try:
  with zipfile.ZipFile(io.BytesIO(raw)) as z:
   if len(z.infolist())>1000 or sum(i.file_size for i in z.infolist())>40*1024*1024:raise ValueError('Слишком большой распакованный документ')
   xml=z.read('word/document.xml')
  if len(xml)>10*1024*1024:raise ValueError('Слишком большой текст документа')
  root=ET.fromstring(xml)
 except (zipfile.BadZipFile,KeyError,ET.ParseError):raise ValueError('Не удалось прочитать DOCX. Сохраните документ в формате Word DOCX')
 lines=[]
 for p in root.iter(W+'p'):
  chars=[]
  for run in p.iter(W+'r'):
   highlight=run.find(W+'rPr/'+W+'highlight');shade=run.find(W+'rPr/'+W+'shd')
   yellow=(highlight is not None and highlight.get(W+'val')=='yellow') or (shade is not None and shade.get(W+'fill','').upper() in ('FFFF00','FFF200'))
   for node in run:
    if node.tag==W+'t':chars.extend((ch,yellow) for ch in node.text or '')
    elif node.tag in (W+'br',W+'cr'):chars.append(('\n',False))
  current=[]
  for ch,marked in chars+[('\n',False)]:
   if ch!='\n':current.append((ch,marked));continue
   text=''.join(c for c,_ in current).strip();mark=any(m and not c.isspace() for c,m in current);current=[]
   if text:lines.append((text,mark))
 questions=[];prompt=[];current=None;section='';digest=hashlib.sha256(raw).hexdigest()[:12]
 for text,marked in lines:
  text=re.sub(r'^[☐☑□✓✔]\s*','',text)
  if text=='ОПЕРАТОРОВ-КОНТРОЛЕРОВ СЛУЖБЫ СЕРВИСА':continue
  if re.match(r'^тест(?:ирование)?(?:[.\s:]|$)',text,re.I):
   if prompt:raise ValueError('Перед разделом есть вопрос без вариантов ответа')
   section=text;current=None;continue
  match=re.match(r'^([АБВГДЕABCDEFабвгдеabcdef])[).]\s*(.+)$',text)
  if match:
   if current is None:
    if not prompt:raise ValueError('Перед вариантами ответа отсутствует текст вопроса')
    current=dict(id='UP-'+digest+'-'+str(len(questions)+1).zfill(3),question='\n'.join(prompt),options=[],answers=[],section=section);questions.append(current);prompt=[]
   index=len(current['options'])
   if index>=6:raise ValueError('У вопроса больше шести вариантов ответа')
   current['options'].append(dict(id='АБВГДЕ'[index],text=match[2]))
   if marked:current['answers'].append('АБВГДЕ'[index])
  else:
   if current is not None:current=None
   if not questions and re.match(r'^тест(?:ирование)?(?:\s|$)',text,re.I):continue
   prompt.append(re.sub(r'^\d+[.)]\s*','',text))
 if prompt:raise ValueError('В конце документа есть вопрос без вариантов ответа')
 if not questions:raise ValueError('В документе не найдены вопросы с вариантами ответа')
 if len(questions)>1000:raise ValueError('Допускается до 1000 вопросов в одном файле')
 for i,q in enumerate(questions,1):
  if len(q['options'])<2 or len(q['answers'])!=1:raise ValueError('Вопрос '+str(i)+': нужны варианты ответа и ровно один правильный ответ, выделенный жёлтым')
  q['answer']=q.pop('answers')[0];q['criteria']='';q['source']=filename+' — загруженный администратором тест'
 return dict(version='uploaded-docx-'+digest,questions=questions)


def export_docx(title,bank):
 from xml.sax.saxutils import escape
 paragraphs=[]
 def paragraph(text,highlight=False):
  properties='<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if highlight else ''
  # Line breaks preserve multiline options without changing their wording.
  runs='<w:br/>'.join('<w:t xml:space="preserve">'+escape(line)+'</w:t>' for line in str(text).split('\n'))
  paragraphs.append('<w:p><w:r>'+properties+runs+'</w:r></w:p>')
 paragraph(title)
 for index,q in enumerate(bank['questions'],1):
  paragraph(str(index)+'. '+q['question'])
  for option in q.get('options',[]):paragraph(option['id']+') '+option['text'],option['id'] in (q.get('answer') if isinstance(q.get('answer'),list) else [q.get('answer')]))
  if not q.get('options'):paragraph('Критерии ответа: '+str(q.get('criteria','')))
 document='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+''.join(paragraphs)+'<w:sectPr/></w:body></w:document>'
 output=io.BytesIO()
 with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:
  archive.writestr('[Content_Types].xml','<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  archive.writestr('_rels/.rels','<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  archive.writestr('word/document.xml',document)
 return output.getvalue()

