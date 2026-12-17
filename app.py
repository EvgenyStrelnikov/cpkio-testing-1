"""ЦПКиО: сервер тестирования. Только стандартная библиотека Python."""
import base64, csv, hashlib, hmac, io, json, os, secrets, sqlite3, time
from contextlib import contextmanager
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit, quote
from appeals import AppealsMixin, initialize_appeals, error_review, correct_answer, validate_answer
from messaging import MessagingMixin, initialize_messaging, start_mail_worker
from accounts import AccountMixin, initialize_accounts, privileged_surname
from testbanks import initialize_test_banks, active_bank, parse_docx, select_questions, remove_bank, discard_attempt, configure_department_bank, question_count, question_history
from consent import CONSENT_VERSION, MIME as CONSENT_MIME, template_text, build_document

ROOT = Path(__file__).parent
SNOW_COURSE_ASSETS = frozenset(['/snow-course.js','/course-snow-cover.webp'] + [f'/course-snow-{i:02d}.webp' for i in range(1,9)])
LAGUNA_COURSE_IMAGES = frozenset(['/course-laguna-cover.jpg'] + [f'/course-laguna-{i:02d}.jpg' for i in range(1,18)])
JOB_INSTRUCTIONS = json.loads((ROOT / 'job-instructions.json').read_text())
BANK = json.loads((ROOT / 'bank.json').read_text())
QUESTIONS = {q['id']: q for q in BANK['questions']}
COASTER = json.loads((ROOT / 'coaster.json').read_text())
MILL = json.loads((ROOT / 'mill.json').read_text())
CASHIER = json.loads((ROOT / 'cashier.json').read_text())
LAGUNA = json.loads((ROOT / 'laguna.json').read_text())
CLEANER = json.loads((ROOT / 'cleaner.json').read_text())
CASHIER_FULL = configure_department_bank(CASHIER, 'Служба кассиров')
CASHIER = CASHIER_FULL
MECHANIC = json.loads((ROOT / 'mechanic-combined.json').read_text())
MECHANIC['test_seconds']=2700
MECHANIC=configure_department_bank(MECHANIC, 'Служба эксплуатации')
ELECTRICIAN = json.loads((ROOT / 'electrician-combined.json').read_text())
ELECTRICIAN['test_seconds']=2700
ELECTRICIAN=configure_department_bank(ELECTRICIAN, 'Служба энергетики')

INITIAL_OPERATOR = json.loads((ROOT / 'initial-operator.json').read_text())
TOWER_BANKS = {p: json.loads((ROOT / ('tower-' + p + '.json')).read_text()) for p in ('operator', 'mechanic', 'electrician')}
OPERATOR_BANKS={key:json.loads((ROOT/('operator-'+key+'.json')).read_text()) for key in ('primary','secondary')}
MODULES = {
    'operator-primary':dict(name='Тест первичной аттестации',bank=OPERATOR_BANKS['primary']),
    'operator-secondary':dict(name='Тест вторичной аттестации на экстрим-зону',bank=OPERATOR_BANKS['secondary']),
    'electrician-combined': dict(name='Единый тест для электриков', bank=ELECTRICIAN),
    'mechanic-combined': dict(name='Единый тест для механиков', bank=MECHANIC),
    'laguna': dict(name='Ледовый каток Лагуна', bank=LAGUNA),
    'cleaner-basics': dict(name='Стандарты работы уборщика территории', bank=CLEANER),
    'drop-tower': dict(name='Башня падения', bank=TOWER_BANKS['operator']),
    'initial-operator': dict(name='Первичная аттестация оператора-контролёра', bank=INITIAL_OPERATOR),
    'seventh-heaven': dict(name='Седьмое небо', bank=BANK),
    'russian-coaster': dict(name='Русские горки', bank=COASTER),
    'mill': dict(name='Мельница', bank=MILL),
    'cashier-basics': dict(name='Тест для кассиров', bank=CASHIER_FULL),
}
TECHNICAL_BANKS = {position: json.loads((ROOT / ('seventh-' + position + '.json')).read_text())
                   for position in ('mechanic', 'electrician')}

COASTER_TECHNICAL_BANKS = {position: json.loads((ROOT / ('coaster-' + position + '.json')).read_text())
                           for position in ('mechanic', 'electrician')}
MILL_TECHNICAL_BANKS = {position: json.loads((ROOT / ('mill-' + position + '.json')).read_text())
                        for position in ('mechanic', 'electrician')}
TECHNICAL_BY_ATTRACTION = {'seventh-heaven': TECHNICAL_BANKS, 'russian-coaster': COASTER_TECHNICAL_BANKS, 'mill': MILL_TECHNICAL_BANKS, 'drop-tower': TOWER_BANKS}
QUESTION_IMAGES = {q['image'] for banks in TECHNICAL_BY_ATTRACTION.values() for bank in banks.values() for q in bank['questions'] if q.get('image')} | {q['image'] for q in INITIAL_OPERATOR['questions'] if q.get('image')} | {q['image'] for q in CLEANER['questions'] if q.get('image')} | {q['image'] for q in CASHIER['questions'] if q.get('image')}

def test_module_name(module):
    if module in MODULES:return MODULES[module]['name']
    from testbanks import module_name
    with db() as c:return module_name(c,module)

TEST_SERVICES = {'Служба эксплуатации':'mechanic','Служба энергетики':'electrician','Служба сервиса':'operator','Служба кассиров':'cashier'}

def builtin_test_files():
    files=[]
    for department,position in TEST_SERVICES.items():
        for key,module in MODULES.items():
            if position not in available_positions(key):continue
            bank=bank_for(key,position)
            files.append(dict(id=key+'--'+position,department=department,name=module['name'],filename=key+'-'+position+'.docx',questions=len(bank['questions']),builtin=True,download='/api/admin/test-banks/builtin/'+key+'--'+position))
    return files

def is_uploaded_test(module):return module.startswith('uploaded-')
def is_question_bank_test(module):return module in ('cashier-basics','mechanic-combined','electrician-combined','operator-primary','operator-secondary') or is_uploaded_test(module)

def available_positions(attraction):
    if attraction.startswith('operator-'):return ['operator']
    if attraction == 'electrician-combined': return ['electrician']
    if attraction == 'mechanic-combined': return ['mechanic']
    if attraction == 'cleaner-basics': return ['cleaner']
    if attraction == 'cashier-basics': return ['cashier']
    return []

def bank_for(attraction, position):
    if position not in available_positions(attraction):
        raise ValueError('Для выбранной должности тест по этому аттракциону пока недоступен')
    if attraction in ('operator-primary','operator-secondary'):return OPERATOR_BANKS[attraction.split('-')[1]]
    if attraction == 'electrician-combined':return ELECTRICIAN
    if attraction == 'mechanic-combined':return MECHANIC
    if position == 'cleaner': return CLEANER
    if position == 'cashier': return CASHIER_FULL
    return MODULES[attraction]['bank'] if position == 'operator' else TECHNICAL_BY_ATTRACTION[attraction][position]

DB_PATH = os.environ.get('DB_PATH', '/data/cpkio.sqlite3')
TRAINING_TOPICS = {"safe-operation", "emergencies", "accessibility", "documentation", "organizational", "cashier-training"}
TRAINING_ATTRACTIONS = {'attraction-017', 'drop-tower', 'attraction-003', 'attraction-030', 'attraction-011', 'attraction-004', 'attraction-029', 'attraction-022', 'attraction-007', 'attraction-013', 'attraction-009', 'attraction-019', 'attraction-028', 'attraction-001', 'attraction-025', 'attraction-026', 'attraction-027', 'attraction-021', 'attraction-012', 'attraction-002', 'attraction-010', 'attraction-014', 'attraction-033', 'attraction-032', 'attraction-020', 'attraction-005', 'attraction-024', 'attraction-031', 'attraction-018', 'attraction-023', 'attraction-006', 'attraction-016', 'attraction-015'}
TRAINING_MAX_BYTES = 20 * 1024 * 1024
TRAINING_EXTENSIONS = {".pdf", ".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".jpg", ".jpeg", ".png", ".txt"}
LIMITS = {}
POSITIONS = {'operator':'Оператор-контролёр','mechanic':'Механик','electrician':'Электрик','cashier':'Кассир','cleaner':'Уборщик территории'}
TEST_SECONDS = 600

LEGACY_QUESTIONNAIRE_KEYS = ['employee', 'position', 'birth_date', 'address', 'registration', 'passport', 'phone', 'family', 'parents', 'education', 'skills', 'weaknesses', 'pc', 'experience', 'driving', 'strengths', 'shortcomings', 'hobbies', 'health', 'vacancy', 'filled_date', 'projects']
from questionnaire import QUESTIONNAIRE_FIELDS, validate_questionnaire

def recent_questionnaire(c, employee, today=None, user_id=None):
    from datetime import date, datetime, timezone, timedelta
    import calendar
    today=today or datetime.now(timezone(timedelta(hours=3))).date()
    name=' '.join(employee.split()).casefold()
    latest=None
    if user_id is not None:
        row=c.execute('SELECT questionnaire FROM account_questionnaires WHERE user_id=?',(user_id,)).fetchone()
        return json.loads(row['questionnaire']) if row else None
    else:
        rows=[row for row in c.execute("SELECT employee,questionnaire FROM attempts WHERE questionnaire!='{}' UNION ALL SELECT employee,questionnaire FROM questionnaires") if ' '.join(row['employee'].split()).casefold()==name]
    for row in rows:
        try:
            value=json.loads(row['questionnaire'])
            consent=value.get('personal_data_consent')
            if not isinstance(consent,dict) or consent.get('accepted') is not True or consent.get('version')!=CONSENT_VERSION:continue
            filled=date.fromisoformat(value['filled_date'])
            expires=filled.replace(year=filled.year+1,day=min(filled.day,calendar.monthrange(filled.year+1,filled.month)[1]))
            if filled<=today<=expires and any(all(isinstance(value.get(k),str) and value[k].strip() for k in keys) for keys in (LEGACY_QUESTIONNAIRE_KEYS,[k for k,_,_ in QUESTIONNAIRE_FIELDS if k!='additional_info'])):
                if latest is None or filled>date.fromisoformat(latest['filled_date']):latest=value
        except (ValueError,TypeError,KeyError):continue
    return latest

def db():
    from database import connection
    return connection(DB_PATH)

def initialize():
    if not os.environ.get('DATABASE_URL'):Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    with db() as c:
        if os.environ.get('DATABASE_URL'):c.execute('BEGIN IMMEDIATE')
        c.executescript('''
        PRAGMA journal_mode=WAL;
        CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY, role TEXT, expires INTEGER, csrf TEXT);
        CREATE TABLE IF NOT EXISTS attempts(id TEXT PRIMARY KEY, session TEXT, employee TEXT,
          started INTEGER, finished INTEGER, version TEXT, questions TEXT, answers TEXT,
          reviews TEXT NOT NULL DEFAULT '{}');
        CREATE TABLE IF NOT EXISTS questionnaires(employee TEXT PRIMARY KEY, questionnaire TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS training_materials(id TEXT PRIMARY KEY, topic TEXT NOT NULL,
          attraction TEXT NOT NULL, filename TEXT NOT NULL, title TEXT NOT NULL,
          size INTEGER NOT NULL, created INTEGER NOT NULL, data BLOB NOT NULL);
        CREATE INDEX IF NOT EXISTS training_materials_topic ON training_materials(topic,attraction);
        CREATE TABLE IF NOT EXISTS test_question_assignments(id INTEGER PRIMARY KEY,user_id INTEGER NOT NULL,attempt_id TEXT NOT NULL UNIQUE,version TEXT NOT NULL);
        CREATE INDEX IF NOT EXISTS cashier_test_user ON test_question_assignments(user_id,version,id);
        CREATE TABLE IF NOT EXISTS audit(at INTEGER, attempt TEXT, question INTEGER, score INTEGER, note TEXT);
        ''')
        columns={row['name'] for row in c.execute('PRAGMA table_info(attempts)')}
        if 'attraction' not in columns:
            c.execute("ALTER TABLE attempts ADD COLUMN attraction TEXT NOT NULL DEFAULT 'seventh-heaven'")

        for table, fields in {'sessions': [('employee',"TEXT NOT NULL DEFAULT ''"),('position',"TEXT NOT NULL DEFAULT 'operator'")],
                              'attempts': [('position',"TEXT NOT NULL DEFAULT 'operator'"),('deadline','INTEGER'),('timed_out','INTEGER NOT NULL DEFAULT 0'),('questionnaire',"TEXT NOT NULL DEFAULT '{}'")]}.items():
            known={row['name'] for row in c.execute('PRAGMA table_info('+table+')')}
            for name, definition in fields:
                if name not in known:c.execute('ALTER TABLE '+table+' ADD COLUMN '+name+' '+definition)
        if 'audience' not in {r['name'] for r in c.execute('PRAGMA table_info(training_materials)')}:c.execute("ALTER TABLE training_materials ADD COLUMN audience TEXT NOT NULL DEFAULT 'general'")
        if os.environ.get('DATABASE_URL'):c.execute('ALTER TABLE test_question_assignments ENABLE ROW LEVEL SECURITY')
        initialize_test_banks(c)
        for old in c.execute('SELECT id,name FROM uploaded_test_banks WHERE active=0').fetchall():remove_bank(c,old)
        for current in c.execute('SELECT id,department FROM uploaded_test_banks WHERE active=1').fetchall():
            for old in c.execute('SELECT a.id,a.attraction,a.position,u.profile FROM attempts a JOIN account_users u ON u.id=a.user_id WHERE a.finished IS NULL').fetchall():
                if old['attraction']!=current['id'] and old['position']==TEST_SERVICES.get(current['department']) and json.loads(old['profile']).get('dept')==current['department']:discard_attempt(c,old['id'])
        if os.environ.get('DATABASE_URL'):c.execute('ALTER TABLE uploaded_test_banks ENABLE ROW LEVEL SECURITY')
        initialize_accounts(c)
        initialize_messaging(c)
        initialize_appeals(c)
        if os.environ.get('DATABASE_URL'):c.execute('ALTER TABLE test_appeals ENABLE ROW LEVEL SECURITY')

def expire(c):
    c.execute('UPDATE attempts SET finished=deadline,timed_out=1 WHERE finished IS NULL AND deadline IS NOT NULL AND deadline<=?',(int(time.time()),))

def timing(a):
    return dict(position=a['position'],position_name=POSITIONS.get(a['position'],a['position']),
                timed_out=bool(a['timed_out']),deadline=a['deadline'],
                remaining=max(0,a['deadline']-int(time.time())) if a['deadline'] else None,
                duration=(a['finished'] or int(time.time()))-a['started'])

def digest(token):
    return hashlib.sha256(token.encode()).hexdigest()

def test_duration(bank, position):
    if position in ('mechanic', 'electrician'):return 2700
    if position=='cashier':return 3600
    return bank.get('test_seconds',1800 if position=='cleaner' else TEST_SECONDS)

def ticket(attraction='seventh-heaven', position='operator', previous_attempts=()):
    if attraction == 'laguna':
        bank=bank_for(attraction, position)
        closed=[q['id'] for q in bank['questions'] if q['options']]
        opened=[q['id'] for q in bank['questions'] if not q['options']]
        rng=secrets.SystemRandom()
        return rng.sample(closed,len(closed))+rng.sample(opened,len(opened))
    if attraction in ('cashier-basics','mechanic-combined','electrician-combined','operator-primary','operator-secondary'):return select_questions(bank_for(attraction,position),previous_attempts)
    if attraction == 'cleaner-basics':
        return secrets.SystemRandom().sample([q['id'] for q in bank_for(attraction, position)['questions']], 15)
    if attraction == 'initial-operator':
        bank = bank_for(attraction, position)
        return secrets.SystemRandom().sample([q['id'] for q in bank['questions']], 15)
    bank = bank_for(attraction, position)
    closed = [q['id'] for q in bank['questions'] if q['options']]
    opened = [q['id'] for q in bank['questions'] if not q['options']]
    rng = secrets.SystemRandom()
    required_closed = [1, 3] if position == 'operator' and attraction == 'russian-coaster' else []
    required_open = [29] if position == 'operator' and attraction == 'seventh-heaven' else []
    return required_closed + rng.sample([i for i in closed if i not in required_closed], 13-len(required_closed)) + required_open + rng.sample([i for i in opened if i not in required_open], 2-len(required_open))

def public_question(q):
    return {k: q[k] for k in ('id','question','options','image','image_caption','multiple') if k in q}

def summary(a):
    qs = json.loads(a['questions']); answers = json.loads(a['answers']); reviews = json.loads(a['reviews'])
    correct = evaluated = pending = 0
    for q in qs:
        if q['options']:
            evaluated += 1; correct += correct_answer(q,answers.get(str(q['id'])))
        elif str(q['id']) in reviews:
            evaluated += 1; correct += reviews[str(q['id'])]['score']
        elif str(q['id']) in answers:
            pending += 1
        else:
            evaluated += 1
    answered=sum(str(q['id']) in answers for q in qs)
    incorrect=sum(str(q['id']) in answers and (not correct_answer(q,answers[str(q['id'])]) if q['options'] else str(q['id']) in reviews and reviews[str(q['id'])]['score']==0) for q in qs)
    return dict(correct=correct,evaluated=evaluated,pending=pending,total=len(qs),answered=answered,incorrect=incorrect,unanswered=len(qs)-answered,
                percent=round(correct/evaluated*100) if evaluated else None)

# Analytics uses all attempts; the dashboard's recent-attempt list is bounded separately.
PASS_PERCENT = 80
SERVICES = {'operator': 'Служба сервиса · операторы', 'mechanic': 'Служба эксплуатации · механики',
            'electrician': 'Служба энергетики · электрики', 'cashier': 'Служба кассиров'}

def analytics(rows):
    def identity(a):
        return ' '.join(a['employee'].split()).casefold()

    def aggregate(items):
        completed = [a for a in items if a['finished'] is not None]
        checked = [(a, summary(a)) for a in completed]
        final = [(a, z) for a, z in checked if not z['pending']]
        passed = [(a, z) for a, z in final if z['total'] and z['correct'] * 100 >= PASS_PERCENT * z['total']]
        # A later pending attempt does not replace an already verified result.
        latest = {}
        for a, z in final:
            key = (identity(a), a['position'], a['attraction'])
            if key not in latest or (a['started'], a['id']) > (latest[key][0]['started'], latest[key][0]['id']):
                latest[key] = (a, z)
        people = {}
        for a, z in latest.values():
            key = (identity(a), a['position'])
            person = people.setdefault(key, dict(employee=' '.join(a['employee'].split()), position=a['position'],
                position_name=POSITIONS.get(a['position'], a['position']), correct=0, total=0, tests=0, passed_tests=0))
            person['correct'] += z['correct']; person['total'] += z['total']; person['tests'] += 1
            person['passed_tests'] += bool(z['total'] and z['correct'] * 100 >= PASS_PERCENT * z['total'])
        ranked = list(people.values())
        for person in ranked:
            person['percent'] = round(person['correct'] / person['total'] * 100, 1) if person['total'] else 0
        ranked.sort(key=lambda p: (-p['percent'], -p['tests'], p['employee'].casefold(), p['position']))
        strong = [p for p in ranked if p['percent'] >= PASS_PERCENT][:5]
        weak = sorted([p for p in ranked if p['percent'] < PASS_PERCENT], key=lambda p: (p['percent'], p['employee'].casefold()))[:5]
        return dict(attempts=len(items), completed=len(completed), active=len(items)-len(completed),
            employees=len({identity(a) for a in completed}), verified=len(final), passed=len(passed),
            failed=len(final)-len(passed), pending=len(completed)-len(final),
            successful_employees=len({identity(a) for a, z in passed}),
            pass_rate=round(len(passed)/len(final)*100, 1) if final else None,
            average=round(sum(z['correct']/z['total']*100 for a,z in final if z['total'])/len(final), 1) if final else None,
            strong=strong, weak=weak)

    return dict(pass_percent=PASS_PERCENT, overall=aggregate(rows),
        services=[dict(id=p, name=name, **aggregate([a for a in rows if a['position']==p])) for p,name in SERVICES.items()])

class Handler(AppealsMixin, MessagingMixin, AccountMixin, BaseHTTPRequestHandler):
    def account_db(self):return db()
    def account_attempt(self,a):
        return dict(id=a['id'],employee=a['employee'],attraction=a['attraction'],attraction_name=test_module_name(a['attraction']),started=a['started'],finished=a['finished'],**timing(a),**(summary(a) if a['finished'] else {}))
    def attestation_register(self):
        from datetime import datetime,timezone,timedelta
        with db() as c:attempts=c.execute('SELECT * FROM attempts WHERE finished IS NOT NULL ORDER BY finished,started,id').fetchall()
        rows=[];counts={}
        for i,a in enumerate(attempts,1):
            row=self.account_attempt(a);row['ordinal']=i;row['date']=datetime.fromtimestamp(a['finished'],timezone(timedelta(hours=4))).date().isoformat()
            row['grade']='Ожидает проверки ('+str(row['pending'])+')' if row['pending'] else 'Оценка отсутствует' if row['percent'] is None else str(row['correct'])+'/'+str(row['total'])+' · '+str(row['percent'])+'%'
            rows.append(row);counts[row['date']]=counts.get(row['date'],0)+1
        total=0;daily=[]
        for day,count in sorted(counts.items()):total+=count;daily.append(dict(date=day,count=count,total=total))
        return dict(rows=rows,daily=daily,total=len(rows))
    def learning_leaderboard(self):
        from questionnaire import DEPARTMENTS
        with db() as c:
            users=c.execute('SELECT id,name,profile FROM account_users WHERE active=1').fetchall();studies=c.execute('SELECT user_id,topic,attraction,material_id FROM documentation_studies WHERE withdrawn_at IS NULL').fetchall();attempts=c.execute('SELECT * FROM attempts WHERE finished IS NOT NULL AND user_id IS NOT NULL').fetchall()
        data={}
        for u in users:
            if privileged_surname(json.loads(u['profile']),u['name']):continue
            dept=json.loads(u['profile']).get('dept','')
            if dept in DEPARTMENTS:data[u['id']]=dict(id=u['id'],employee=u['name'],department=dept,modules=set(),documents=set(),tests=0,pending=0,scores=[])
        for r in studies:
            if r['user_id'] in data:
                row=data[r['user_id']];row['documents'].add(r['material_id'])
                if r['topic']!='documentation':row['modules'].add((r['topic'],r['attraction']))
        for a in attempts:
            if a['user_id'] not in data:continue
            score=summary(a);row=data[a['user_id']]
            if score['pending']:row['pending']+=1
            elif score['percent'] is not None:row['tests']+=1;row['scores'].append(score['percent'])
        rows=[dict(id=u['id'],employee=u['employee'],department=u['department'],studiedModules=len(u['modules']),studiedDocuments=len(u['documents']),completedTests=u['tests'],pendingTests=u['pending'],averageScore=round(sum(u['scores'])/len(u['scores']),1) if u['scores'] else None) for u in data.values() if u['modules'] or u['documents'] or u['tests'] or u['pending']]
        return dict(rows=rows,departments=DEPARTMENTS)
    server_version = 'CPKIO'
    def log_message(self, *_):
        pass # Не записывать ответы, имена и токены в HTTP-логи.

    def send(self, data, status=200, content_type='application/json; charset=utf-8', cookie=None, download=None):
        raw = json.dumps(data,ensure_ascii=False).encode() if content_type.startswith('application/json') else data
        self.send_response(status)
        for k,v in {'Content-Type':content_type,'Content-Length':str(len(raw)),'Cache-Control':'no-store',
                    'X-Content-Type-Options':'nosniff','Referrer-Policy':'no-referrer',
                    'Content-Security-Policy':"default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"}.items():
            self.send_header(k,v)
        if cookie: self.send_header('Set-Cookie',cookie)
        if download:self.send_header('Content-Disposition',"attachment; filename=document"+(''.join(ch for ch in Path(download).suffix if ch.isascii() and (ch.isalnum() or ch=='.')) or '.bin')+"; filename*=UTF-8''"+quote(download,safe=''))
        self.end_headers(); self.wfile.write(raw)

    def session(self):
        return self.account_session()

    def require(self, admin=False, mutation=False):
        s=self.session()
        if not s: raise PermissionError('Требуется вход')
        if admin and s['role']!='admin': raise PermissionError('Нет доступа')
        if mutation and not hmac.compare_digest(self.headers.get('X-CSRF-Token',''),s['csrf']):
            raise PermissionError('Обновите страницу и повторите действие')
        return s

    def require_document_admin(self,mutation=False):
        session=self.require(admin=True,mutation=mutation)
        if not privileged_surname(json.loads(session['profile']),session['employee']):raise PermissionError('Загрузка доступна только назначенным администраторам')
        return session

    def do_GET(self):
        try: self.get()
        except PermissionError as e: self.send({'error':str(e)},403)
        except (ValueError,KeyError): self.send({'error':'Запись не найдена'},404)
        except Exception: self.send({'error':'Не удалось обработать запрос'},500)

    def get(self):
        path=urlsplit(self.path).path
        if path.startswith('/api/'):
            with db() as c:expire(c)
        if self.account_get(path):return
        if self.messaging_get(path):return
        if path=='/api/admin/test-appeals' and self.appeals_get(path):return
        if path=='/api/learning-leaderboard':
            session=self.require()
            if json.loads(session['profile']).get('guest'):return self.send(dict(rows=[],departments=[]))
            return self.send(self.learning_leaderboard())
        if path in ('/api/admin/attestation-register','/api/admin/attestation-register.csv'):
            self.require(admin=True);report=self.attestation_register()
            if not path.endswith('.csv'):return self.send(report)
            from datetime import datetime,timezone,timedelta
            out=io.StringIO();writer=csv.writer(out,delimiter=';');writer.writerow(['Нарастающий итог','Сотрудник','Дата и время сдачи (Волгоград)','Модуль','Должность','Оценка','Время прохождения, сек.'])
            def cell(v):
                text=str(v or '');return "'"+text if text.lstrip().startswith(('=','+','-','@')) else text
            for r in report['rows']:writer.writerow([r['ordinal'],cell(r['employee']),datetime.fromtimestamp(r['finished'],timezone(timedelta(hours=4))).strftime('%d.%m.%Y %H:%M:%S'),cell(r['attraction_name']),cell(r['position_name']),r['grade'],r['duration']])
            return self.send(('\ufeff'+out.getvalue()).encode(),content_type='text/csv; charset=utf-8',download='attestation-register.csv')
        if path=='/health':
            with db() as c: c.execute('SELECT 1').fetchone()
            return self.send({'ok':True,'bank':BANK['version'],'modules':len(MODULES),'storage':'postgresql' if os.environ.get('DATABASE_URL') else 'sqlite'})
        if path=='/api/admin/test-banks':
            self.require_document_admin()
            with db() as c:rows=c.execute('SELECT id,department,name,filename,size,created,active,bank FROM uploaded_test_banks ORDER BY created DESC,id DESC').fetchall()
            replaced={r['department'] for r in rows}
            return self.send(dict(departments=list(TEST_SERVICES),builtins=[f for f in builtin_test_files() if f['department'] not in replaced],banks=[dict(id=r['id'],department=r['department'],name=r['name'],filename=r['filename'],size=r['size'],created=r['created'],active=bool(r['active']),questions=len(configure_department_bank(json.loads(r['bank']),r['department'])['questions'])) for r in rows]))
        if path.startswith('/api/admin/test-banks/builtin/'):
            self.require_document_admin();key=path.rsplit('/',1)[1]
            entry=next((item for item in builtin_test_files() if item['id']==key),None)
            if not entry:raise KeyError()
            with db() as c:
                if active_bank(c,entry['department']):raise KeyError()
            module,position=key.split('--')
            if module.startswith('operator-'):
                from testbanks import export_docx
                data=export_docx(entry['name'],bank_for(module,position))
            elif module in ('mechanic-combined','electrician-combined'):
                from testbanks import export_docx
                data=export_docx(entry['name'],bank_for(module,position))
            elif module in ('cashier-basics','operator-primary','operator-secondary'):data=(ROOT/'sources'/('electrician-test.docx' if module=='electrician-combined' else 'mechanic-test.docx' if module=='mechanic-combined' else 'cashier-test.docx')).read_bytes()
            else:
                from testbanks import export_docx
                data=export_docx(entry['name'],bank_for(module,position))
            return self.send(data,content_type=CONSENT_MIME,download=entry['filename'])
        if path.startswith('/api/admin/test-banks/source/'):
            self.require_document_admin();key=path.rsplit('/',1)[1]
            with db() as c:row=c.execute('SELECT filename,data FROM uploaded_test_banks WHERE id=?',(key,)).fetchone()
            if not row:raise KeyError()
            return self.send(bytes(row['data']),content_type=CONSENT_MIME,download=row['filename'])
        if path=='/api/admin/cashier-source':
            self.require_document_admin()
            with db() as c:
                if active_bank(c,'Служба кассиров'):raise KeyError()
            return self.send((ROOT/'sources'/'cashier-test.docx').read_bytes(),content_type=CONSENT_MIME,download='cashier-test.docx')
        if path.startswith('/api/account/attempt/'):
            session=self.require();aid=path.rsplit('/',1)[1]
            with db() as c:row=c.execute('SELECT * FROM attempts WHERE id=? AND user_id=?',(aid,session['user_id'])).fetchone()
            if not row:raise PermissionError('Попытка недоступна')
            return self.send(self.attempt_view(row))
        if path=='/api/modules':
            session=self.session()
            if session:
                with db() as c:loaded=active_bank(c,json.loads(session['profile']).get('dept',''))
                if loaded:
                    bank=loaded['bank'];positions=['operator','mechanic','electrician','cashier']
                    return self.send([dict(id=loaded['id'],name=loaded['name'],test_seconds=test_duration(bank,TEST_SERVICES.get(loaded['department'])),ticket_count=question_count(bank),price_questions=0,version=bank['version'],questions=len(bank['questions']),positions=positions,questions_by_position={p:len(bank['questions']) for p in positions})])
            return self.send([dict(id=k,name=m['name'],test_seconds=m['bank'].get('test_seconds',1800 if k=='cleaner-basics' else TEST_SECONDS),ticket_count=question_count(m['bank']) if is_question_bank_test(k) else 20 if k=='laguna' else 15,price_questions=0,main_questions=len(CASHIER['questions']) if k=='cashier-basics' else None,version=m['bank']['version'],questions=len(m['bank']['questions']),positions=available_positions(k),questions_by_position={p:len(bank_for(k,p)['questions']) for p in available_positions(k)}) for k,m in MODULES.items() if k!='cleaner-basics' and available_positions(k)])
        if path in QUESTION_IMAGES:
            return self.send((ROOT / 'public' / path.lstrip('/')).read_bytes(), content_type='image/jpeg')
        if path in ('/','/admin','/style.css','/laguna-course.css','/app.js','/laguna-course.js','/accounts.js','/module-laguna.jpg','/module-seventh-heaven.jpg','/module-drop-tower.jpg','/module-russian-coaster.jpg','/module-mill.jpg','/module-initial-operator.jpg','/roboto.woff','/park-wheel-background.jpg','/identity-background.jpg','/tests-background.jpg','/survey-background.jpg','/park-background.jpg','/park-logo.png','/welcome-hero.jpg','/role-operator.jpg','/role-mechanic.jpg','/role-electrician.jpg','/role-cashier.jpg','/role-cleaner.jpg') or path in LAGUNA_COURSE_IMAGES or path in SNOW_COURSE_ASSETS:
            name={'/':'index.html','/admin':'index.html'}.get(path,path[1:])
            mime={'html':'text/html; charset=utf-8','css':'text/css; charset=utf-8','js':'text/javascript; charset=utf-8','jpg':'image/jpeg','webp':'image/webp','png':'image/png','woff':'font/woff'}[name.rsplit('.',1)[1]]
            return self.send((ROOT/'public'/name).read_bytes(),content_type=mime)
        if path.startswith('/api/job-instructions/'):
            self.require()
            key=path.rsplit('/',1)[1]
            document=JOB_INSTRUCTIONS.get(key)
            if not document:return self.send({'error':'Документ не найден'},404)
            raw=base64.b64decode(document['data'],validate=True)
            extension=Path(document['filename']).suffix
            mime='application/msword' if extension=='.doc' else 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            return self.send(raw,content_type=mime,download='job-instruction-'+key+extension)
        if path=='/api/training-materials':
            self.require()
            with db() as c:
                rows=c.execute('SELECT id,topic,attraction,filename,title,size,created,audience FROM training_materials ORDER BY created,id').fetchall()
            return self.send([dict(r) for r in rows])
        if path.startswith('/api/training-materials/'):
            self.require()
            key=path.rsplit('/',1)[1]
            with db() as c: document=c.execute('SELECT filename,data FROM training_materials WHERE id=?',(key,)).fetchone()
            if not document:raise KeyError()
            raw=bytes(document['data'])
            self.send_response(200)
            self.send_header('Content-Type','application/octet-stream')
            self.send_header('Content-Length',str(len(raw)))
            self.send_header('Content-Disposition',"attachment; filename=training-material"+Path(document['filename']).suffix+"; filename*=UTF-8''"+quote(document['filename'],safe=''))
            self.send_header('Cache-Control','no-store')
            self.send_header('X-Content-Type-Options','nosniff')
            self.end_headers();self.wfile.write(raw);return
        if path=='/api/qualification-requirements':
            self.require()
            return self.send(json.loads((ROOT / 'qualification-requirements.json').read_text()))
        if path=='/api/me':
            return self.send(self.account_view(self.session()))
        if path=='/api/questionnaire-status':
            s=self.require()
            with db() as c:required=not json.loads(s['profile']).get('guest') and recent_questionnaire(c,s['employee'],user_id=s['user_id']) is None
            return self.send({'required':required})
        if path=='/api/consent-template':
            self.require()
            return self.send(dict(version=CONSENT_VERSION,text=template_text()))
        if path=='/api/questionnaire-fields':
            self.require()
            return self.send([dict(key=k,label=l,type=t) for k,l,t in QUESTIONNAIRE_FIELDS])
        if path=='/api/current':
            s=self.require()
            with db() as c: a=c.execute('SELECT a.* FROM attempts a LEFT JOIN test_question_assignments ca ON ca.attempt_id=a.id WHERE a.user_id=? ORDER BY (a.finished IS NULL) DESC,a.started DESC,coalesce(ca.id,0) DESC,a.id DESC LIMIT 1',(s['user_id'],)).fetchone()
            return self.send(self.attempt_view(a) if a else None)
        if path=='/api/admin/analytics':
            self.require(True)
            with db() as c: rows=c.execute('SELECT * FROM attempts').fetchall()
            return self.send(analytics(rows))
        if path=='/api/admin/attempts':
            self.require(True)
            with db() as c: rows=c.execute('SELECT * FROM attempts ORDER BY started DESC LIMIT 1000').fetchall()
            return self.send([dict(id=a['id'],employee=a['employee'],attraction=a['attraction'],attraction_name=test_module_name(a['attraction']),started=a['started'],finished=a['finished'],version=a['version'],**timing(a),**(summary(a) if a['finished'] else {})) for a in rows])
        if path.startswith('/api/admin/protocol/'):
            self.require(True);aid=path.rsplit('/',1)[1]
            with db() as c:
                a=c.execute('SELECT * FROM attempts WHERE id=?',(aid,)).fetchone()
                if not a:raise KeyError()
                user=c.execute('SELECT profile FROM account_users WHERE id=?',(a['user_id'],)).fetchone() if a['user_id'] else None
            if not a['finished']:return self.send({'error':'Протокол доступен после завершения тестирования'},400)
            from protocols import build_protocol
            profile=json.loads(user['profile']) if user else {}
            data=build_protocol(a,test_module_name(a['attraction']),summary(a),profile.get('dept',''),POSITIONS.get(a['position'],a['position']))
            return self.send(data,content_type=CONSENT_MIME,download='Протокол тестирования '+a['employee']+'.docx')
        if path.startswith('/api/admin/attempt/'):
            self.require(True); aid=path.rsplit('/',1)[1]
            with db() as c: a=c.execute('SELECT * FROM attempts WHERE id=?',(aid,)).fetchone()
            if not a: raise KeyError()
            return self.send(dict(id=a['id'],employee=a['employee'],attraction_name=test_module_name(a['attraction']),finished=a['finished'],version=a['version'],questionnaire=json.loads(a['questionnaire']),questions=json.loads(a['questions']),answers=json.loads(a['answers']),reviews=json.loads(a['reviews']),**timing(a),**summary(a)))
        if path=='/api/admin/export':
            self.require(True)
            with db() as c: rows=c.execute('SELECT * FROM attempts ORDER BY started DESC').fetchall()
            out=io.StringIO(); w=csv.writer(out,delimiter=';');w.writerow(['Попытка','Сотрудник','Аттракцион','Начало UTC','Завершена UTC','Версия','Правильно','Оценено','Ручная проверка','Процент оценённых','Должность','Время, сек','Лимит истёк'])
            def safe(v):
                s=str(v or '');return "'"+s if s.lstrip().startswith(('=','+','-','@')) else s
            for a in rows:
                z=summary(a) if a['finished'] else {}
                w.writerow([safe(a['id']),safe(a['employee']),safe(test_module_name(a['attraction'])),time.strftime('%Y-%m-%d %H:%M',time.gmtime(a['started'])),time.strftime('%Y-%m-%d %H:%M',time.gmtime(a['finished'])) if a['finished'] else '',a['version'],z.get('correct',''),z.get('evaluated',''),z.get('pending',''),z.get('percent',''),safe(POSITIONS.get(a['position'],a['position'])),timing(a)['duration'],'Да' if a['timed_out'] else 'Нет'])
            return self.send(('\ufeff'+out.getvalue()).encode(),content_type='text/csv; charset=utf-8')
        self.send({'error':'Не найдено'},404)

    def attempt_view(self,a):
        qs=json.loads(a['questions']); answers=json.loads(a['answers'])
        result=dict(id=a['id'],employee=a['employee'],attraction=a['attraction'],attraction_name=test_module_name(a['attraction']),version=a['version'],finished=bool(a['finished']),answered=len(answers),total=len(qs),**timing(a))
        if a['finished']:
            result.update(summary(a))
            result['errors']=error_review(a)
            with db() as c:
                rows=c.execute('SELECT question_id,id,status,reply FROM test_appeals WHERE attempt_id=? AND user_id=?',(a['id'],a['user_id'])).fetchall()
            result['appeals']={r['question_id']:dict(id=r['id'],status=r['status'],reply=r['reply']) for r in rows}
        else:
            result['question']=public_question(qs[len(answers)])
            result['question']['test_source']=qs[len(answers)].get('section') or test_module_name(a['attraction'])
        return result

    def do_POST(self):
        try:
            if self.headers.get('Origin'):
                if urlsplit(self.headers['Origin']).netloc!=self.headers.get('Host'): raise PermissionError('Запрос отклонён')
            n=int(self.headers.get('Content-Length','0'))
            training_upload=urlsplit(self.path).path in ('/api/admin/training-materials/upload','/api/admin/training-materials/replace','/api/admin/test-banks/upload')
            if training_upload:self.require_document_admin(mutation=True)
            if n<0 or n>(TRAINING_MAX_BYTES*4//3+10000 if training_upload else 30000):raise ValueError('Слишком большой запрос')
            payload=json.loads(self.rfile.read(n) or b'{}')
            if not isinstance(payload,dict): raise ValueError('Некорректный запрос')
            self.post(payload)
        except PermissionError as e: self.send({'error':str(e)},403)
        except (ValueError,KeyError,TypeError,IndexError) as e: self.send({'error':str(e) or 'Некорректный запрос'},400)
        except Exception: self.send({'error':'Не удалось сохранить. Повторите запрос.'},500)

    def post(self,p):
        path=urlsplit(self.path).path
        if path.startswith('/api/'):
            with db() as c:expire(c)
        if self.account_post(path,p):return
        if self.messaging_post(path,p):return
        if path in ('/api/test-appeals','/api/admin/test-appeals/reply') and self.appeals_post(path,p):return
        s=self.require(mutation=True)
        if path=='/api/admin/test-banks/upload':
            session=self.require_document_admin(mutation=True)
            department=p.get('department');filename=p.get('filename');name=p.get('name','');encoded=p.get('data')
            if department not in TEST_SERVICES:raise ValueError('Выберите службу из списка')
            if not isinstance(filename,str) or not filename.lower().endswith('.docx') or len(filename)>200 or '/' in filename or chr(92) in filename:raise ValueError('Загрузите тест в формате DOCX')
            if not isinstance(name,str) or len(name)>200 or not isinstance(encoded,str):raise ValueError('Укажите название теста и файл')
            try:raw=base64.b64decode(encoded,validate=True)
            except (ValueError,TypeError):raise ValueError('Не удалось прочитать файл')
            if not raw or len(raw)>TRAINING_MAX_BYTES:raise ValueError('Размер файла: до 20 МБ')
            bank=configure_department_bank(parse_docx(raw,filename),department)
            if department=='Служба эксплуатации':
                bank['selection']={'gost':5,'all_sections':True,'count':70}
                select_questions(bank)
            if department=='Служба энергетики':
                bank['selection']={'electrical':5,'all_sections':True,'count':70}
                select_questions(bank)
            key='uploaded-'+secrets.token_hex(12)
            with db() as c:
                c.execute('BEGIN IMMEDIATE')
                for old in c.execute('SELECT id,name FROM uploaded_test_banks WHERE department=?',(department,)).fetchall():remove_bank(c,old)
                for old in c.execute('SELECT a.id,a.position,u.profile FROM attempts a JOIN account_users u ON u.id=a.user_id WHERE a.finished IS NULL').fetchall():
                    if old['position']==TEST_SERVICES[department] and json.loads(old['profile']).get('dept')==department:discard_attempt(c,old['id'])
                c.execute('INSERT INTO uploaded_test_banks(id,department,name,version,bank,filename,data,size,created,created_by) VALUES(?,?,?,?,?,?,?,?,?,?)',(key,department,name.strip() or 'Тестирование · '+department,bank['version'],json.dumps(bank,ensure_ascii=False),filename,raw,len(raw),int(time.time()),session['user_id']))
            return self.send(dict(id=key,questions=len(bank['questions']),ticket_count=question_count(bank)),201)
        if path in ('/api/admin/training-materials/upload','/api/admin/training-materials/replace'):
            self.require_document_admin(mutation=True)
            replacing=path.endswith('/replace');old=None
            if replacing:
                with db() as c:old=c.execute('SELECT * FROM training_materials WHERE id=?',(p.get('id'),)).fetchone()
                if not old:raise ValueError('Документ уже изменён или удалён')
                p={**p,'topic':old['topic'],'attraction':old['attraction'],'audience':old['audience']}
            topic=p.get('topic');attraction=p.get('attraction');filename=p.get('filename');title=p.get('title','');encoded=p.get('data')
            if topic not in TRAINING_TOPICS or not (attraction=='cashiers' if topic=='cashier-training' else attraction=='organization' if topic=='organizational' else attraction in TRAINING_ATTRACTIONS):raise ValueError('Выберите направление и аттракцион')
            if not isinstance(filename,str) or not filename.strip() or len(filename)>200 or any(ord(ch)<32 for ch in filename) or '/' in filename or chr(92) in filename:raise ValueError('Некорректное имя файла')
            if Path(filename).suffix.lower() not in TRAINING_EXTENSIONS:raise ValueError('Поддерживаются PDF, Word, PowerPoint, Excel, JPG, PNG и TXT')
            if not isinstance(title,str) or len(title)>200:raise ValueError('Название материала — до 200 символов')
            if not isinstance(encoded,str):raise ValueError('Выберите файл')
            try:raw=base64.b64decode(encoded,validate=True)
            except (ValueError,TypeError):raise ValueError('Не удалось прочитать файл')
            if not raw or len(raw)>TRAINING_MAX_BYTES:raise ValueError('Размер файла: от 1 байта до 20 МБ')
            audience=p.get('audience','general')
            if audience not in ('general','technical','mechanics','electricians','operators','cashiers') or (topic=='cashier-training' and audience!='cashiers'):raise ValueError('Выберите подраздел обучения')
            key=secrets.token_hex(16)
            with db() as c:
                c.execute('BEGIN IMMEDIATE')
                if replacing and not c.execute('DELETE FROM training_materials WHERE id=?',(old['id'],)).rowcount:raise ValueError('Документ уже изменён или удалён')
                c.execute('INSERT INTO training_materials(id,topic,attraction,filename,title,size,created,data,audience) VALUES(?,?,?,?,?,?,?,?,?)',(key,topic,attraction,filename.strip(),title.strip() or filename.strip(),len(raw),int(time.time()),raw,audience))
            return self.send({'id':key})
        if path=='/api/admin/training-materials/delete':
            self.require_document_admin(mutation=True)
            key=p.get('id')
            if not isinstance(key,str) or p.get('confirmation')!=key:raise ValueError('Подтвердите удаление файла')
            with db() as c:
                deleted=c.execute('DELETE FROM training_materials WHERE id=?',(key,)).rowcount
            if not deleted:raise ValueError('Файл уже удалён')
            return self.send({'ok':True})
        if path=='/api/logout':
            with db() as c: c.execute('DELETE FROM sessions WHERE token=?',(s['token'],))
            return self.send({'ok':True},cookie='session=; Path=/; HttpOnly; SameSite=Strict; Max-Age=0')
        if path=='/api/consent-document':
            if not s.get('user_id'):raise PermissionError('Войдите как сотрудник')
            with db() as c:saved=recent_questionnaire(c,s['employee'],user_id=s['user_id'])
            document=build_document(s['employee'],saved or p.get('questionnaire',{}))
            return self.send(document,content_type=CONSENT_MIME,download='personal-data-consent.docx')
        if path=='/api/questionnaire':
            if not s.get('user_id'):raise PermissionError('Войдите как сотрудник')
            value=validate_questionnaire(p.get('questionnaire'),s)
            with db() as c:
                c.execute('INSERT OR IGNORE INTO account_questionnaires(user_id,questionnaire) VALUES(?,?)',(s['user_id'],json.dumps(value,ensure_ascii=False)))
            return self.send({'ok':True})
        if path=='/api/start':
            if not s.get('user_id'):raise PermissionError('Войдите как сотрудник')
            with db() as c:
                c.execute('BEGIN IMMEDIATE');expire(c)
                existing=c.execute('SELECT * FROM attempts WHERE user_id=? AND finished IS NULL',(s['user_id'],)).fetchone()
                if existing:return self.send(self.attempt_view(existing))
                questionnaire=recent_questionnaire(c,s['employee'],user_id=s['user_id'])
                if questionnaire is None and json.loads(s['profile']).get('guest'):questionnaire={}
                if questionnaire is None:raise ValueError('Заполните анкету при регистрации в личном кабинете')
                loaded=active_bank(c,json.loads(s['profile']).get('dept',''))
                technical=False;cycle=None
                if loaded:attraction=loaded['id']
                elif s['position']=='mechanic':attraction='mechanic-combined'
                elif s['position']=='electrician':attraction='electrician-combined'
                elif technical:
                    available=[key for key in MODULES if s['position'] in available_positions(key) and key!='cleaner-basics']
                    last=c.execute('SELECT * FROM technical_assignments WHERE user_id=? AND position=? ORDER BY id DESC LIMIT 1',(s['user_id'],s['position'])).fetchone();cycle=last['cycle'] if last else 1
                    used={r['attraction'] for r in c.execute('SELECT attraction FROM technical_assignments WHERE user_id=? AND position=? AND cycle=?',(s['user_id'],s['position'],cycle))}
                    candidates=[key for key in available if key not in used]
                    if not candidates:
                        cycle+=1;candidates=[key for key in available if len(available)==1 or key!=last['attraction']]
                    if not candidates:raise ValueError('Тесты для этой должности пока недоступны')
                    attraction=secrets.choice(candidates)
                else:
                    attraction=p.get('attraction','seventh-heaven')
                    if not isinstance(attraction,str) or attraction not in MODULES or attraction=='cleaner-basics':raise ValueError('Выберите аттракцион из списка')
                bank=loaded['bank'] if loaded else bank_for(attraction,s['position']);questions={q['id']:q for q in bank['questions']}
                history=question_history(c,s['user_id'],bank) if is_question_bank_test(attraction) else []
                qs=[questions[i] for i in (select_questions(bank,history) if loaded else ticket(attraction,s['position'],history))];aid=secrets.token_urlsafe(16);now=int(time.time())
                c.execute('INSERT INTO attempts(id,session,employee,started,version,questions,answers,attraction,position,deadline,questionnaire,user_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',(aid,s['token'],s['employee'],now,bank['version'],json.dumps(qs,ensure_ascii=False),'{}',attraction,s['position'],now+test_duration(bank,s['position']),json.dumps(questionnaire,ensure_ascii=False),s['user_id']))
                if is_question_bank_test(attraction):c.execute('INSERT INTO test_question_assignments(user_id,attempt_id,version) VALUES(?,?,?)',(s['user_id'],aid,bank['version']))
                if technical:c.execute('INSERT INTO technical_assignments(user_id,position,cycle,attraction,attempt_id) VALUES(?,?,?,?,?)',(s['user_id'],s['position'],cycle,attraction,aid))
                a=c.execute('SELECT * FROM attempts WHERE id=?',(aid,)).fetchone()
            return self.send(self.attempt_view(a))
        if path=='/api/finish':
            with db() as c:
                c.execute('BEGIN IMMEDIATE');expire(c)
                a=c.execute('SELECT * FROM attempts WHERE id=? AND user_id=?',(p.get('attempt'),s['user_id'])).fetchone()
                if not a or not is_question_bank_test(a['attraction']):raise PermissionError('Попытка недоступна')
                if a['finished'] is None:c.execute('UPDATE attempts SET finished=? WHERE id=?',(int(time.time()),a['id']))
                a=c.execute('SELECT * FROM attempts WHERE id=?',(a['id'],)).fetchone()
            return self.send(self.attempt_view(a))
        if path=='/api/answer':
            with db() as c:
                c.execute('BEGIN IMMEDIATE')
                a=c.execute('SELECT * FROM attempts WHERE id=? AND user_id=?',(p.get('attempt'),s['user_id'])).fetchone()
                if not a:raise PermissionError('Попытка недоступна')
                expire(c)
                a=c.execute('SELECT * FROM attempts WHERE id=?',(a['id'],)).fetchone()
                if a['timed_out']:return self.send(self.attempt_view(a))
                if a['finished']:raise ValueError('Попытка уже завершена')
                qs=json.loads(a['questions']);ans=json.loads(a['answers']);q=qs[len(ans)]
                if p.get('question')!=q['id']: raise ValueError('Вопрос уже обработан. Обновите страницу.')
                answer=validate_answer(q,p.get('answer'))
                ans[str(q['id'])]=answer;finished=int(time.time()) if len(ans)==len(qs) else None
                c.execute('UPDATE attempts SET answers=?,finished=? WHERE id=?',(json.dumps(ans,ensure_ascii=False),finished,a['id']))
                a=c.execute('SELECT * FROM attempts WHERE id=?',(a['id'],)).fetchone()
            return self.send(self.attempt_view(a))
        if path=='/api/admin/delete-attempt':
            if s['role']!='admin':raise PermissionError('Нет доступа')
            aid=p.get('attempt')
            if not isinstance(aid,str) or not aid or p.get('confirmation')!=aid:
                raise ValueError('Подтвердите удаление выбранного результата')
            with db() as c:
                c.execute('BEGIN IMMEDIATE')
                a=c.execute('SELECT * FROM attempts WHERE id=?',(aid,)).fetchone()
                if not a:raise ValueError('Результат уже удалён или не найден')
                if a['finished'] is None:raise ValueError('Нельзя удалить незавершённую попытку')
                c.execute('DELETE FROM audit WHERE attempt=?',(aid,))
                c.execute('DELETE FROM attempts WHERE id=?',(aid,))
            return self.send({'ok':True})
        if path=='/api/admin/review':
            if s['role']!='admin':raise PermissionError('Нет доступа')
            if type(p.get('score')) is not int or p['score'] not in (0,1):raise ValueError('Балл должен быть 0 или 1')
            note=p.get('note','')
            if not isinstance(note,str) or not note.strip() or len(note)>2000:raise ValueError('Добавьте обоснование оценки до 2000 символов')
            with db() as c:
                c.execute('BEGIN IMMEDIATE')
                a=c.execute('SELECT * FROM attempts WHERE id=?',(p.get('attempt'),)).fetchone()
                if not a or not a['finished']:raise ValueError('Попытка не завершена')
                q=next((q for q in json.loads(a['questions']) if q['id']==p.get('question')),None)
                if not q or q['options']:raise ValueError('Оцениваются только ситуационные вопросы')
                if str(q['id']) not in json.loads(a['answers']):raise ValueError('Ответ не был отправлен: 0 баллов')
                reviews=json.loads(a['reviews']);reviews[str(q['id'])]=dict(score=p['score'],note=note.strip(),at=int(time.time()))
                c.execute('UPDATE attempts SET reviews=? WHERE id=?',(json.dumps(reviews,ensure_ascii=False),a['id']))
                c.execute('INSERT INTO audit VALUES(?,?,?,?,?)',(int(time.time()),a['id'],q['id'],p['score'],note.strip()))
            return self.send({'ok':True})
        self.send({'error':'Не найдено'},404)

if __name__=='__main__':
    if not os.environ.get('ADMIN_PASSWORD'):
        raise SystemExit('Задайте ADMIN_PASSWORD в окружении сервиса')
    initialize()
    start_mail_worker(db)
    ThreadingHTTPServer(('0.0.0.0',int(os.environ.get('PORT','8000'))),Handler).serve_forever()

