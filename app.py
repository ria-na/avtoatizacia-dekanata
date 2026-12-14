import io, json, sqlite3, time, webbrowser, threading
from pathlib import Path
from datetime import date, datetime
from contextlib import closing
from flask import Flask, request, send_file, abort
from docx import Document
from copy import deepcopy
from docx.table import _Row
from werkzeug.serving import make_server

app = Flask(__name__)
app.config.update(TRUSTED_HOSTS=['127.0.0.1','localhost'], MAX_CONTENT_LENGTH=2000000)
root = Path(__file__).parent
db = root/'data'/'dean.sqlite'
month = 30*86400
titles = ['Протокол','Проект приказа','Итоговый приказ']
states = ['Не передан','Передан','Подписан']
default = dict(stages='Юристы, ФЭУ, УМУ, Моб.отдел, Договорной отдел, Бухгалтерия, Ректор, Проректор', basic=2400, high=3600,
               programs=['01.03.02 Прикладная математика и информатика',
                         '09.03.03 Прикладная математика',
                         '09.04.03 Программная инженерия'])

def setup():
    db.parent.mkdir(exist_ok=True)
    with closing(sqlite3.connect(db)) as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS records(id INTEGER PRIMARY KEY, kind TEXT, data TEXT);
        CREATE TABLE IF NOT EXISTS files(id INTEGER PRIMARY KEY AUTOINCREMENT, created REAL, label TEXT, body BLOB);
        """)
        if 'group_id' not in {row[1] for row in c.execute('PRAGMA table_info(files)')}:
            c.execute('ALTER TABLE files ADD COLUMN group_id INTEGER')
        if 'semester' not in {row[1] for row in c.execute('PRAGMA table_info(files)')}:
            c.execute('ALTER TABLE files ADD COLUMN semester INTEGER')
        c.execute('DELETE FROM files WHERE created<=?',(time.time()-month,))
        c.commit()
        # Back up orders and saved lists without retaining expired Word files.
        backup = db.with_name('backup-'+date.today().isoformat()+'.sqlite')
        if not backup.exists():
            with closing(sqlite3.connect(backup)) as b:
                b.execute('CREATE TABLE records(id INTEGER PRIMARY KEY, kind TEXT, data TEXT)')
                b.executemany('INSERT INTO records VALUES(?,?,?)',c.execute('SELECT * FROM records'))
                b.commit()
        for old in sorted(db.parent.glob('backup-????-??-??.sqlite'))[:-7]:
            old.unlink()

def word(g, k):
    name = ['protocol', 'draft', 'order'][k]
    d = Document(root/'templates'/(name+'.docx'))
    values = dict(group=g['group'], program=g.get('program') or '____________',
                  course=g.get('course') or '____', start=fmt(g['start']), end=fmt(g['end']))
    for paragraph in d.paragraphs:
        for run in paragraph.runs:
            if any('{'+key+'}' in run.text for key in values):
                run.text = run.text.format(**values)
    table = d.tables[0]
    sample = table.rows[-1]._tr
    table._tbl.remove(sample)
    rows = sorted(g['rows'], key=lambda row: row[0].casefold())
    if k:
        rows = [row for row in rows if row[-1]]
    for i, (student, five, four, three, two, amount) in enumerate(rows, 1):
        tr = deepcopy(sample)
        table._tbl.append(tr)
        cells = _Row(tr, table).cells
        entries = [i, student, amount] if k else [
            i, student, five, four, three, two, '', '', '', '',
            f'{amount} руб.' if amount else 'не назначать', '',
        ]
        for cell, value in zip(cells, entries):
            cell.paragraphs[0].add_run(str(value))
    buf=io.BytesIO()
    d.save(buf)
    return buf.getvalue()

def fmt(s):
    return date.fromisoformat(s).strftime('%d.%m.%Y')

def clean(x):
    if not isinstance(x,str) or not x.strip() or len(x)>400 or not x.isprintable():
        raise ValueError
    return x.strip()

@app.get('/')
def home():
    return send_file(root/'index.html')

@app.get('/word/<int:i>')
def download(i):
    with closing(sqlite3.connect(db)) as c:
        row=c.execute('SELECT body,label FROM files WHERE id=? AND created>?',(i,time.time()-month)).fetchone()
    if not row:
        abort(404)
    return send_file(io.BytesIO(row[0]),as_attachment=True,download_name=row[1]+'.docx')

@app.post('/api')
def api():
    p=request.get_json()
    try:
        with closing(sqlite3.connect(db)) as c, c:
            c.execute('BEGIN IMMEDIATE')
            now=time.time()
            c.execute('DELETE FROM files WHERE created<=?',(now-month,))
            data={i:dict(json.loads(s),id=i,kind=k) for i,k,s in c.execute('SELECT * FROM records ORDER BY id DESC')}
            cfg={**default, **next((x for x in data.values() if x['kind']=='config'),{})}
            action=p['action']
            if action=='list':
                files=c.execute('SELECT id,created,label,group_id,semester FROM files ORDER BY id DESC').fetchall()
                return dict(items=list(data.values()),files=files,cfg=cfg,now=now)
            i=p.get('id')
            r=data[i] if i else {}
            if r and r['version']!=p.get('version'):
                return {'error':'Карточка изменилась. Обновите страницу.'},409
            msg='Сохранено'
            if action=='config':
                names=[clean(n) for n in p['stages'].split(',')]
                if len(names)!=len(set(names)) or not 0<int(p['basic'])<int(p['high'])<=1000000:
                    raise ValueError
                i=cfg.get('id')
                r=dict(kind='config',stages=', '.join(names),basic=int(p['basic']),high=int(p['high']),programs=cfg['programs'])
            elif action == 'add_program':
                program=clean(p['program'])
                if program.casefold() in {value.casefold() for value in cfg['programs']}:
                    return {'error':'Это направление уже есть в списке.'},409
                i=cfg.get('id')
                r=dict(cfg,kind='config',programs=[*cfg['programs'],program])
            elif action == 'create_group':
                group = clean(p['group'])
                if any(x['kind']=='group' and x['group'].casefold()==group.casefold() for x in data.values()):
                    return {'error':'Группа с таким названием уже есть.'},409
                course = int(p['course'])
                if not 1 <= course <= 99 or i is not None:
                    raise ValueError
                r=dict(kind='group',group=group,course=str(course),start='',end='',
                       program=clean(p['program']) if p.get('program') else '',
                       rows=[],journal=dict(subjects=[],kinds=[],students=[]))
                msg='Группа добавлена'
            elif action == 'start_journal':
                if r.get('kind')!='group' or 'journal' in r:
                    raise ValueError
                if any(x['kind']=='group' and x['group'].casefold()==r['group'].casefold()
                       and 'journal' in x for x in data.values()):
                    return {'error':'У группы уже есть журнал по дисциплинам.'},409
                students=[[row[0],[],[]] for row in r['rows']]
                r=dict(r,rows=[],journal=dict(subjects=[],kinds=[],students=students))
                i=None
                msg='Журнал открыт. Студенты перенесены из ведомости.'
            elif action in ('save','generate','promote','semester'):
                if r and r['kind']!='group': raise ValueError
                g=dict(kind='group',group=clean(p['group']),start=p['start'],end=p['end'],rows=[],rates=[cfg['basic'],cfg['high']])
                g['semester']=r.get('semester',1)
                g['semester_in_course']=r.get('semester_in_course', (g['semester']-1)%2+1)
                g['past_semesters']=r.get('past_semesters',[])
                for value in (g['start'],g['end']):
                    if value:
                        date.fromisoformat(value)
                if g['start'] and g['end'] and g['start']>g['end']:
                    raise ValueError
                if action=='generate' and (not g['start'] or not g['end']):
                    return {'error':'Укажите начало и конец периода стипендии.'},400
                if g['group'].casefold()!=r.get('group','').casefold() and any(
                    x['kind']=='group' and x['group'].casefold()==g['group'].casefold() for x in data.values()
                ):
                    return {'error':'Группа с таким названием уже есть.'},409
                g['program'] = clean(p['program']) if p.get('program') else ''
                g['course'] = clean(p['course']) if p.get('course') else ''
                if g['course'] and not 1 <= int(g['course']) <= 99:
                    raise ValueError
                if action=='promote':
                    if not r.get('course') or not 1 <= int(r['course']) < 99:
                        return {'error':'Сначала сохраните текущий курс группы.'},400
                    g['course'] = str(int(r['course'])+1)
                    msg = f"Группа переведена на {g['course']}-й курс"
                if p.get('journal') is not None:
                    journal = p['journal']
                    subjects = [clean(subject) for subject in journal['subjects']]
                    if len(subjects) > 100:
                        raise ValueError
                    kinds = journal.get('kinds', ['exam'] * len(subjects))
                    if len(kinds) != len(subjects) or any(kind not in ('exam', 'credit', 'graded') for kind in kinds):
                        raise ValueError
                    g['journal'] = dict(subjects=subjects, kinds=kinds, students=[])
                    p['rows'] = []
                    numeric = ('', '2', '3', '4', '5')
                    for name, grades, *extra in journal['students']:
                        retakes = extra[0] if extra else [''] * len(subjects)
                        if len(grades) != len(subjects) or len(retakes) != len(subjects):
                            raise ValueError
                        for kind, grade, retake in zip(kinds, grades, retakes):
                            if grade not in (('', 'pass', 'fail') if kind == 'credit' else numeric):
                                raise ValueError
                            if retake not in numeric or (retake and kind != 'exam'):
                                raise ValueError
                        counts = [grades.count(str(n)) for n in (5, 4, 3, 2)]
                        if action == 'generate' and not any(counts):
                            return {'error': f'Укажите оценки для {clean(name)}.'}, 400
                        g['journal']['students'].append([clean(name), grades, retakes])
                        p['rows'].append([name, *counts])
                for name,*counts in p['rows']:
                    a,b,h,f=map(int,counts)
                    if min(a,b,h,f)<0 or a+b+h+f>999 or (not a+b+h+f and 'journal' not in g):
                        return {'error':'Укажите от 1 до 999 оценок для каждого студента.'},400
                    g['rows'].append([clean(name),a,b,h,f,0 if h+f or not a+b else cfg['basic'] if b else cfg['high']])
                g['rows'].sort(key=lambda row:row[0].casefold())
                r=g
                if action=='semester':
                    if not i or 'journal' not in g:
                        raise ValueError
                    if not g['course']:
                        return {'error':'Укажите курс группы перед открытием нового семестра.'},400
                    next_course=g['semester_in_course']==2
                    if next_course and int(g['course'])>=99:
                        return {'error':'Достигнут максимальный номер курса.'},400
                    snapshot={key:g[key] for key in ('semester','semester_in_course','course','group','program','start','end','journal','rows','rates')}
                    g['past_semesters']=[*g['past_semesters'],snapshot]
                    c.execute('UPDATE files SET semester=? WHERE group_id=? AND semester IS NULL',(g['semester'],i))
                    g['semester']+=1
                    if next_course:
                        g['course']=str(int(g['course'])+1)
                        g['semester_in_course']=1
                    else:
                        g['semester_in_course']=2
                    g.update(start='',end='',rows=[],journal=dict(subjects=[],kinds=[],students=[
                        [name,[],[]] for name,_,_ in snapshot['journal']['students']
                    ]))
                    msg=f"Открыт {g['semester_in_course']}-й семестр {g['course']}-го курса"
                if action=='generate':
                    if not g['rows']:
                        return {'error':'Добавьте хотя бы одного студента.'},400
                    if i is None:
                        i = c.execute('INSERT INTO records(kind,data) VALUES(?,?)',('group','{}')).lastrowid
                    count=3 if any(x[-1] for x in g['rows']) else 1
                    for k in reversed(range(count)):
                        label=titles[k]+' — '+g['group'].replace('/','-').replace('\\','-')
                        c.execute('INSERT INTO files(created,label,body,group_id,semester) VALUES(?,?,?,?,?)',(now,label,word(g,k),i,g['semester']))
                    msg='Готовы три документа' if count==3 else 'Получателей нет. Готов только протокол'
            else:
                if not r:
                    if action!='order': raise ValueError
                    r=dict(kind='order',history=[],archive=0,steps=[[n,0,now] for n in cfg['stages'].split(', ')])
                if r['kind']!='order' or bool(r['archive'])!=(action=='restore'): raise ValueError
                if action=='order':
                    if p['date']: fmt(p['date'])
                    r.update(title=clean(p['title']),type=clean(p['type']),number=p['number'].strip(),date=p['date'])
                    event=('Изменён' if i else 'Создан')+' приказ «'+r['title']+'» № '+(r['number'] or '—')
                elif action=='step':
                    step=r['steps'][p['index']]
                    state=0 if p.get('reset') else (step[1]+1)%3
                    step[1:]=[state,now]
                    event=step[0]+' · '+states[state]
                elif action=='restore':
                    r['archive']=0
                    event=msg='Приказ восстановлен'
                elif action=='archive' and i:
                    event='Ручное архивирование'
                else: raise ValueError
                r['history'].append([now,event])
                if action=='archive' or (action!='restore' and r['number'] and all(s[1]==2 for s in r['steps'])):
                    r['archive']=now
                    msg='Приказ '+(r['number'] or r['title'])+' перенесён в архив'
                    r['history'].append([now,msg])
            r['version']=now
            cur=c.execute('INSERT OR REPLACE INTO records VALUES(?,?,?)',(i,r['kind'],json.dumps(r,ensure_ascii=False)))
            return dict(id=cur.lastrowid,msg=msg)
    except (ValueError,TypeError,KeyError,IndexError,OverflowError):
        return {'error':'Проверьте заполнение полей, даты и числовые значения.'},400

if __name__=='__main__':
    setup()
    print('http://127.0.0.1:5089/  |  Ctrl+C - stop')
    server=make_server('127.0.0.1',5089,app)
    threading.Timer(.6,webbrowser.open,args=['http://127.0.0.1:5089/']).start()
    server.serve_forever()
