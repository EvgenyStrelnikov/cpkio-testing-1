"""Regression checks run by the Docker build before this version can go live."""
import ast
import copy
import json
import sqlite3
from contextlib import contextmanager
from pathlib import Path
import unittest
from unittest.mock import patch
import app
from testbanks import configure_department_bank, question_count, select_questions, question_key, question_history, ELECTRICAL_SUPPLEMENT

class TechnicalTickets(unittest.TestCase):
 def check_ticket(self, bank, expected, topic=None):
  questions = {q['id']: q for q in bank['questions']}
  history = []
  for _ in range(10):
   chosen = select_questions(bank, history)
   self.assertEqual(len(chosen), expected)
   self.assertEqual(len(set(chosen)), expected)
   self.assertTrue(set(chosen) <= set(questions))
   if topic:
    self.assertEqual(sum(topic in questions[qid].get('section', '').upper() for qid in chosen), 5)
    available = {q['section'] for q in bank['questions'] if topic not in q.get('section', '').upper()}
    selected = {questions[qid]['section'] for qid in chosen if topic not in questions[qid].get('section', '').upper()}
    self.assertEqual(available, selected)
   history.insert(0, {'questions': json.dumps([questions[qid] for qid in chosen])})
 def test_mechanics_70(self):
  self.assertEqual(len(app.MECHANIC['questions']), 353)
  self.check_ticket(app.MECHANIC, 70, 'ГОСТ')
 def test_electricians_70_and_supplement(self):
  self.assertEqual(len(app.ELECTRICIAN['questions']), 302)
  self.check_ticket(app.ELECTRICIAN, 70, 'ЭЛЕКТРОБЕЗОПАСНОСТ')
  self.assertEqual(len(ELECTRICAL_SUPPLEMENT['questions']), 73)
  self.assertEqual([q['source_question_number'] for q in ELECTRICAL_SUPPLEMENT['questions']], list(range(1,74)))
  for q in ELECTRICAL_SUPPLEMENT['questions']:
   self.assertTrue(q['source'])
   self.assertIn(q['answer'], [o['id'] for o in q['options']])
   self.assertEqual(next(x for x in app.ELECTRICIAN['questions'] if x['id']==q['id']), q)
 def test_unchanged_builtin_questions(self):
  for filename, bank in [('electrician-combined.json', app.ELECTRICIAN), ('mechanic-combined.json', app.MECHANIC)]:
   original=json.loads(Path(filename).read_text())
   self.assertEqual(bank['questions'][:len(original['questions'])], original['questions'])
 def test_configure_idempotent_non_mutating(self):
  raw=json.loads(Path('electrician-combined.json').read_text())
  before=copy.deepcopy(raw)
  first=configure_department_bank(raw, 'Служба энергетики')
  second=configure_department_bank(first, 'Служба энергетики')
  self.assertEqual(raw,before)
  self.assertEqual(first,second)
  duplicate=copy.deepcopy(raw)
  duplicate['questions'].append(copy.deepcopy(ELECTRICAL_SUPPLEMENT['questions'][0]))
  self.assertEqual(len(configure_department_bank(duplicate,'Служба энергетики')['questions']),302)
 def test_uploaded_bank_policy(self):
  raw=json.loads(Path('mechanic-combined.json').read_text())
  configured=configure_department_bank(raw,'Служба эксплуатации')
  self.assertEqual(question_count(configured),70)
  self.check_ticket(configured,70,'ГОСТ')
  raw=json.loads(Path('electrician-combined.json').read_text())
  configured=configure_department_bank(raw,'Служба энергетики')
  self.assertEqual(question_count(configured),70)
  self.check_ticket(configured,70,'ЭЛЕКТРОБЕЗОПАСНОСТ')
 def test_other_roles_unchanged(self):
  self.assertEqual(question_count(app.CASHIER),60)
  self.assertEqual(question_count(app.OPERATOR_BANKS['primary']),42)
  self.assertEqual(question_count(app.OPERATOR_BANKS['secondary']),23)
  with self.assertRaisesRegex(ValueError,'60 уникальных вопросов'):
   select_questions(app.CASHIER)
  self.check_ticket(app.OPERATOR_BANKS['primary'],42)
  self.check_ticket(app.OPERATOR_BANKS['secondary'],23)
 def modules(self, session=None, loaded=None):
  class Request:
   path='/api/modules'
   account_get=lambda self,path: False
   messaging_get=lambda self,path: False
   def session(self): return session
   def send(self,value,*args,**kwargs): self.result=value
  request=Request()
  with patch('app.db'), patch('app.active_bank',return_value=loaded):
   app.Handler.get(request)
  return request.result
 def test_public_module_counts(self):
  modules={m['id']:m for m in self.modules()}
  self.assertEqual((modules['electrician-combined']['questions'],modules['electrician-combined']['ticket_count']), (302,70))
  self.assertEqual((modules['mechanic-combined']['questions'],modules['mechanic-combined']['ticket_count']), (353,70))
  self.assertEqual(modules['cashier-basics']['ticket_count'],60)
 def test_uploaded_module_counts(self):
  loaded=dict(id='uploaded-test',name='Test',department='Служба энергетики',bank=app.ELECTRICIAN)
  modules=self.modules({'profile':json.dumps({'dept':'Служба энергетики'})},loaded)
  self.assertEqual(modules[0]['ticket_count'],70)
  self.assertEqual(modules[0]['questions'],302)
 def test_technical_duration(self):
  for position,bank in [('mechanic',app.MECHANIC),('electrician',app.ELECTRICIAN)]:
   self.assertEqual(app.test_duration(bank,position),2700)
   self.assertEqual(bank['test_seconds'],2700)
  self.assertEqual(app.test_duration(app.CASHIER,'cashier'),3600)
  self.assertEqual(app.test_duration(app.OPERATOR_BANKS['primary'],'operator'),1800)
  self.assertEqual(app.test_duration(app.OPERATOR_BANKS['secondary'],'operator'),1200)
 def test_public_technical_timer(self):
  modules={m['id']:m for m in self.modules()}
  for name in ['mechanic-combined','electrician-combined']:
   self.assertEqual(modules[name]['test_seconds'],2700)
   self.assertEqual(modules[name]['ticket_count'],70)
  self.assertEqual(modules['cashier-basics']['test_seconds'],3600)
 def test_uploaded_technical_timer(self):
  for dept,bank in [('Служба энергетики',app.ELECTRICIAN),('Служба эксплуатации',app.MECHANIC)]:
   loaded=dict(id='uploaded-test',name='Test',department=dept,bank=bank)
   module=self.modules({'profile':json.dumps({'dept':dept})},loaded)[0]
   self.assertEqual(module['test_seconds'],2700)
   self.assertEqual(module['ticket_count'],70)
 def test_no_answer_leak(self):
  q=ELECTRICAL_SUPPLEMENT['questions'][0]
  public=app.public_question(q)
  self.assertNotIn('answer',public)
  self.assertNotIn('source',public)
 def test_approved_docx_range_import(self):
  raw=json.loads(Path('electrician-combined.json').read_text())
  record=raw['imports'][0]
  self.assertEqual(record['number_range'],[1,109])
  self.assertEqual(len(record['selected_numbers']),63)
  self.assertEqual(len(record['existing_numbers']),16)
  imported=[q for q in raw['questions'] if q['id'].startswith('EL340-b7c177e64b10-')]
  self.assertEqual(len(imported),47)
  self.assertEqual([q['source_question_number'] for q in imported],record['added_numbers'])
  self.assertEqual(set(record['selected_numbers']),set(record['added_numbers']) | set(record['existing_numbers']))
  self.assertTrue(all(1<=n<=109 for n in record['selected_numbers']))
  self.assertEqual(len({q['id'] for q in app.ELECTRICIAN['questions']}),302)
  for q in imported:
   self.assertEqual(len(q['options']),4)
   self.assertEqual(sum(o['id']==q['answer'] for o in q['options']),1)
   self.assertNotIn('answer',app.public_question(q))
 def test_mechanic_import_and_ticket_variety(self):
  bank=app.MECHANIC
  imported=[q for q in bank['questions'] if q['id'].startswith('MECH-')]
  self.assertEqual(len(imported),234)
  for q in imported:
   self.assertEqual(len(q['options']),4)
   self.assertIn(q['answer'],[o['id'] for o in q['options']])
  byid={q['id']:q for q in bank['questions']};history=[];seen=set();previous=set()
  for _ in range(20):
   ticket=select_questions(bank,history);chosen=set(ticket)
   self.assertEqual(len(chosen),70)
   self.assertNotEqual(chosen,previous)
   self.assertLess(len(chosen & previous),60)
   seen.update(chosen);previous=chosen
   history.insert(0,{'questions':json.dumps([byid[k] for k in ticket])})
  self.assertEqual(seen,set(byid))
 def test_electrician_new_file_and_rotation(self):
  raw=json.loads(Path('electrician-combined.json').read_text());record=raw['imports'][-1]
  self.assertEqual(len(record['selected_numbers']),145)
  self.assertEqual(len(record['added_numbers']),72)
  self.assertEqual(len(record['existing_numbers']),73)
  self.assertEqual(len(record['updated_ids']),3)
  imported=[q for q in raw['questions'] if q['id'].startswith('EL340-2187c0842fd8-')]
  self.assertEqual(len(imported),72)
  self.assertEqual([q['source_question_number'] for q in imported],record['added_numbers'])
  self.assertEqual([q['source_question_number'] for q in imported if len(q['options'])==3],[215,276])
  for q in imported:
   self.assertIn(q['answer'],[o['id'] for o in q['options']])
   self.assertNotIn('answer',app.public_question(q))
  bank=app.ELECTRICIAN;byid={q['id']:q for q in bank['questions']};history=[];seen=set();previous=set()
  for _ in range(20):
   chosen=set(select_questions(bank,history));self.assertEqual(len(chosen),70)
   self.assertNotEqual(chosen,previous);seen.update(chosen);previous=chosen
   history.insert(0,{'questions':json.dumps([byid[k] for k in chosen])})
  self.assertEqual(seen,set(byid))
 def test_modified_python_syntax(self):
  for filename in ['app.py','testbanks.py']:
   ast.parse(Path(filename).read_text(), filename=filename)

class CashierTickets(unittest.TestCase):
 def bank(self):
  raw=dict(version='cashier-upload',questions=[dict(id='new-'+str(i),question='Question '+str(i),options=[dict(id='A',text='Yes'),dict(id='B',text='No')],answer='A') for i in range(128)])
  return configure_department_bank(raw,'Служба кассиров')
 def test_rotation_and_exhaustion(self):
  bank=self.bank();byid={q['id']:q for q in bank['questions']};history=[];used=set();previous=set()
  for attempt in range(8):
   chosen=set(select_questions(bank,history))
   self.assertEqual(len(chosen),60)
   fresh=set(byid)-used
   self.assertEqual(len(chosen&fresh),min(60,len(fresh)))
   self.assertFalse(chosen&previous)
   history.insert(0,{'questions':json.dumps([byid[k] for k in chosen])})
   used|=chosen;previous=chosen
  self.assertEqual(len(used),128)
 def test_content_duplicates_and_changed_ids(self):
  bank=self.bank()
  old=[dict(q,id='old-'+q['id'],question='  '+q['question'].upper()+'\n ') for q in bank['questions'][:60]]
  bank['questions'].append(dict(bank['questions'][0],id='duplicate'))
  selected=select_questions(bank,[{'questions':json.dumps(old)}])
  byid={q['id']:q for q in bank['questions']}
  self.assertEqual(len({question_key(byid[k]) for k in selected}),60)
  self.assertFalse({question_key(q) for q in old}&{question_key(byid[k]) for k in selected})
  bank['questions']=[dict(bank['questions'][0],id=str(i)) for i in range(128)]
  with self.assertRaisesRegex(ValueError,'60 уникальных вопросов'):
   select_questions(bank)
 def test_repeats_prefer_less_used_and_avoid_previous_on_ties(self):
  bank=self.bank();bank['questions']=bank['questions'][:70];qs=bank['questions']
  history=[{'questions':json.dumps(qs[:60])},{'questions':json.dumps(qs[:10])}]
  selected=set(select_questions(bank,history))
  self.assertTrue({q['id'] for q in qs[60:]}<=selected)
  self.assertFalse({q['id'] for q in qs[:10]}&selected)
 def test_history_includes_previous_uploads_only_for_same_employee(self):
  bank=self.bank();c=sqlite3.connect(':memory:');c.row_factory=sqlite3.Row
  try:
   c.execute('CREATE TABLE attempts(id TEXT,user_id INTEGER,started INTEGER,finished INTEGER,questions TEXT)')
   for row in [('old',1,10,20,'[]'),('recent',1,30,40,'[]'),('active',1,50,None,'[]'),('other',2,60,70,'[]')]:
    c.execute('INSERT INTO attempts VALUES(?,?,?,?,?)',row)
   c.execute("UPDATE attempts SET questions=? WHERE id='old'",(json.dumps(bank['questions'][:60]),))
   history=question_history(c,1,bank)
   self.assertEqual(len(history),2)
   chosen=set(select_questions(bank,history))
   self.assertFalse(chosen&{q['id'] for q in bank['questions'][:60]})
   self.assertEqual(len(question_history(c,2,bank)),1)
  finally:c.close()
 def test_uploaded_module_and_start_deadline(self):
  bank=self.bank();loaded=dict(id='uploaded-cashier',name='Cashier',department='Служба кассиров',bank=bank)
  modules=TechnicalTickets().modules({'profile':json.dumps({'dept':'Служба кассиров'})},loaded)
  self.assertEqual((modules[0]['questions'],modules[0]['ticket_count'],modules[0]['test_seconds']),(128,60,3600))
  c=sqlite3.connect(':memory:');c.row_factory=sqlite3.Row
  c.execute('CREATE TABLE attempts(id TEXT PRIMARY KEY,session TEXT,employee TEXT,started INTEGER,finished INTEGER,version TEXT,questions TEXT,answers TEXT,attraction TEXT,position TEXT,deadline INTEGER,questionnaire TEXT,user_id INTEGER)')
  c.execute('CREATE TABLE test_question_assignments(id INTEGER PRIMARY KEY,user_id INTEGER,attempt_id TEXT,version TEXT)')
  @contextmanager
  def database():
   with c:yield c
  class Request:
   path='/api/start'
   account_post=lambda self,*a:False
   messaging_post=lambda self,*a:False
   def require(self,**kwargs):return dict(user_id=1,token='session',employee='Employee',position='cashier',profile=json.dumps({'dept':'Служба кассиров'}))
   def attempt_view(self,row):return dict(row)
   def send(self,value):self.result=value
  request=Request()
  try:
   with patch('app.db',database),patch('app.expire'),patch('app.recent_questionnaire',return_value={}),patch('app.active_bank',return_value=loaded):
    app.Handler.post(request,{})
    first=request.result
    self.assertEqual(len(json.loads(first['questions'])),60)
    self.assertEqual(first['deadline']-first['started'],3600)
    # A running attempt must be resumed rather than replaced.
    app.Handler.post(request,{})
    self.assertEqual(request.result['id'],first['id'])
    c.execute('UPDATE attempts SET finished=started+100');c.commit()
    loaded['bank']=dict(bank,version='replacement-upload')
    app.Handler.post(request,{})
    second=request.result
    self.assertEqual(second['deadline']-second['started'],3600)
    self.assertFalse({question_key(q) for q in json.loads(first['questions'])}&{question_key(q) for q in json.loads(second['questions'])})
  finally:c.close()

if __name__=='__main__':
 unittest.main()

