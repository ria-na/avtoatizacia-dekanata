import app, tempfile, threading, io, time
from pathlib import Path
from playwright.sync_api import sync_playwright
from docx import Document
with tempfile.TemporaryDirectory() as tmp:
    app.db=Path(tmp)/'test.sqlite'
    app.setup()
    client=app.app.test_client()
    def call(action,**p):
        res=client.post('/api',json=dict(action=action,**p))
        assert res.status_code==200,res.data
        return res.json
    def order():
        return call('list')['items'][0]
    def update(action,**p):
        r=order()
        call(action,id=r['id'],version=r['version'],**p)
    call('order',title='Тест',type='Приказ',number='17',date='2026-03-01')
    for i in range(8):
        update('step',index=i)
        update('step',index=i)
    assert order()['archive']
    update('restore')
    assert not order()['archive']
    app.setup()
    assert len(order()['history'])==19
    p=dict(group='101',start='2026-01-01',end='2026-06-30',rows=[['А',0,1,1,0]])
    first=call('generate',**p)
    assert len(call('list')['files'])==1
    p['journal'] = dict(subjects=['Математика','Информатика','Практикум'],
                        kinds=['exam','graded','credit'],
                        students=[['А',['3','4','pass'],['5','','']],
                                  ['В',['5','5','pass'],['','','']],
                                  ['Б',['4','5','fail'],['','','']]])
    call('generate',**p,id=first['id'],version=order()['version'])
    assert [r[-1] for r in order()['rows']]==[0,2400,3600]
    assert order()['journal']==p['journal']
    assert len(call('list')['files'])==4
    for i in range(1,5):
        d=Document(io.BytesIO(client.get('/word/'+str(i)).data))
        assert len(d.tables[0].rows)==[5,3,3,7][i-1]
        assert all('КЗ11' not in p.text and 'ИТ15' not in p.text for p in d.paragraphs)
    old=call('save',group='Старая группа',start='',end='',rows=[['Учащийся',1,0,0,0]])
    new=call('start_journal',id=old['id'],version=order()['version'])
    assert new['id']!=old['id']
    assert order()['journal']['students']==[['Учащийся',[],[]]]
    assert any(g['id']==old['id'] and g['rows'][0][-1]==3600 for g in call('list')['items'])
    print('API OK',flush=True)
    server=app.make_server('127.0.0.1',0,app.app)
    threading.Thread(target=server.serve_forever,daemon=True).start()
    with sync_playwright() as pw:
        browser=pw.chromium.launch(channel='msedge',headless=True)
        page=browser.new_page()
        page.set_default_timeout(4000)
        page.on('pageerror',lambda err: print(err))
        page.goto('http://127.0.0.1:'+str(server.server_port))
        page.wait_for_selector('.steps')
        for w in [1280,375]:
            page.set_viewport_size(dict(width=w,height=810))
            for n in [0,1,2,3]:
                page.evaluate('n=>go(n)',n)
                assert page.evaluate('document.documentElement.scrollWidth<=innerWidth'),(w,n)
        page.evaluate('go(2)')
        page.get_by_role('button',name='Добавить группу').click()
        page.locator('dialog [name=group]').fill('102')
        page.locator('dialog [name=course]').fill('2')
        page.get_by_role('button',name='Добавить',exact=True).click()
        page.wait_for_selector('#group-form')
        page.get_by_role('button',name='Студент',exact=False).click()
        page.get_by_role('button',name='Дисциплина',exact=False).click()
        page.get_by_role('button',name='Дисциплина',exact=False).filter(has_text='Дисциплина').click()
        for k,v in dict(start='2026-09-01',end='2027-01-01').items():
            page.fill('[name='+k+']',v)
        page.get_by_label('ФИО студента 1').fill('Иванов')
        page.locator('.grade').first.fill('3')
        page.get_by_label('Пересдача, строка 1, дисциплина 1',exact=True).fill('5')
        page.get_by_label('Вид аттестации 2',exact=True).select_option('credit')
        page.get_by_label('Зачёт, строка 1, дисциплина 2',exact=True).select_option('pass')
        page.click('text=Итоги успеваемости')
        assert page.locator('.summary-table tbody tr').count()==2
        page.click('[value=generate]')
        page.wait_for_selector('text=Протокол — 102')
        assert page.get_by_label('Пересдача, строка 1, дисциплина 1',exact=True).input_value()=='5'
        assert page.get_by_label('Зачёт, строка 1, дисциплина 2',exact=True).input_value()=='pass'
        page.on('dialog',lambda dialog:dialog.accept())
        assert page.get_by_label('ФИО студента 1').input_value()=='Иванов'
        page.get_by_role('button',name='Студент',exact=False).filter(has_text='Студент').click()
        page.get_by_label('ФИО студента 2').fill('Петров')
        page.get_by_title('Убрать студента').last.click()
        page.get_by_role('button',name='Сохранить журнал').click()
        page.wait_for_function('!journalDirty')
        page.get_by_role('button',name='Все группы').click()
        page.get_by_role('heading',name='2-й курс').wait_for()
        page.get_by_role('button',name='102',exact=False).click()
        assert page.get_by_label('ФИО студента 1').input_value()=='Иванов'
        assert page.get_by_label('ФИО студента 2').count()==0
        page.get_by_role('button',name='Начать новый семестр').click()
        page.wait_for_function("document.querySelector('#semester-select').value==='2'")
        assert page.locator('#group-form [name=course]').input_value()=='2'
        assert page.get_by_label('ФИО студента 1').input_value()=='Иванов'
        assert page.locator('.subject').count()==0
        assert page.get_by_text('Протокол — 102',exact=True).count()==0
        page.locator('#semester-select').select_option('1')
        assert page.get_by_label('Пересдача, строка 1, дисциплина 1',exact=True).input_value()=='5'
        assert page.get_by_label('ФИО студента 1').is_disabled()
        assert page.get_by_text('Протокол — 102',exact=True).is_visible()
        page.locator('#semester-select').select_option('2')
        page.get_by_role('button',name='Настройки',exact=True).click()
        page.locator('#program-form [name=program]').fill('00.00.00 Тестовое направление')
        page.get_by_role('button',name='Добавить направление').click()
        page.get_by_text('00.00.00 Тестовое направление',exact=True).wait_for()
        page.get_by_role('button',name='Журнал',exact=True).click()
        page.get_by_role('button',name='102',exact=False).click()
        assert page.locator('#semester-select').input_value()=='2'
        page.locator('#group-form [name=program]').select_option('00.00.00 Тестовое направление')
        page.get_by_role('button',name='Сохранить журнал').click()
        page.wait_for_function('!journalDirty')
        assert page.locator('#group-form [name=program]').input_value()=='00.00.00 Тестовое направление'
        page.get_by_role('button',name='Начать новый семестр').click()
        page.wait_for_function("document.querySelector('#semester-select').value==='3'")
        assert page.locator('#group-form [name=course]').input_value()=='3'
        assert page.get_by_label('ФИО студента 1').input_value()=='Иванов'
        page.locator('#semester-select').select_option('1')
        assert page.locator('#group-form [name=course]').input_value()=='2'
        assert page.get_by_label('Пересдача, строка 1, дисциплина 1',exact=True).input_value()=='5'
        page.locator('#semester-select').select_option('2')
        assert page.locator('#group-form [name=course]').input_value()=='2'
        page.get_by_role('button',name='Все группы').click()
        page.get_by_role('heading',name='3-й курс').wait_for()
        browser.close()
    server.shutdown()
    print('UI OK')
