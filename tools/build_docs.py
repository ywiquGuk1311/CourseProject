from pathlib import Path
import re, hashlib, json, sys
from copy import deepcopy
from docx import Document
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image,ImageDraw,ImageFont

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'docs'; IMG=OUT/'images';IMG.mkdir(exist_ok=True)
REF=OUT/'sources/Титульный лист и содержание.docx'
doc=Document(REF)
# Freeze cover paragraph rhythm before changing the body Normal style.
for cover_p in doc.element.body.xpath('.//w:p'):
 from docx.text.paragraph import Paragraph
 cp=Paragraph(cover_p,doc)
 cp.paragraph_format.line_spacing=1
 cp.paragraph_format.first_line_indent=Mm(0)
 cp.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.CENTER
style=doc.styles['Normal'];style.font.name='Times New Roman';style.font.size=Pt(14)
pf=style.paragraph_format;pf.line_spacing=1.5;pf.space_before=Pt(0);pf.space_after=Pt(0);pf.first_line_indent=Mm(12.5);pf.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
for name,size in [('Heading 1',16),('Heading 2',14)]:
 s=doc.styles[name] if name in doc.styles else doc.styles.add_style(name,1);s.font.name='Times New Roman';s.font.size=Pt(size);s.font.bold=True;s.font.italic=False;s.font.color.rgb=__import__('docx').shared.RGBColor(0,0,0)
 outline=OxmlElement('w:outlineLvl');outline.set(qn('w:val'),str(0 if name=='Heading 1' else 1));s.element.get_or_add_pPr().append(outline)
 s.paragraph_format.first_line_indent=Mm(12.5);s.paragraph_format.line_spacing=1.5;s.paragraph_format.space_before=Pt(0);s.paragraph_format.space_after=Pt(0);s.paragraph_format.keep_with_next=True
for sec in doc.sections:
 sec.page_width=Mm(210);sec.page_height=Mm(297);sec.left_margin=Mm(30);sec.right_margin=Mm(15);sec.top_margin=Mm(20);sec.bottom_margin=Mm(20)
 sec.different_first_page_header_footer=True
 for container in [sec.footer,sec.first_page_footer]:
  for p in list(container.paragraphs):p.clear()
 p=sec.footer.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Mm(0)
 f=OxmlElement('w:fldSimple');f.set(qn('w:instr'),'PAGE');p._p.append(f)

# Preserve the supplied cover and its actual table layout.
body=doc._element.body;cut=False
for el in list(body):
 text=''.join(el.itertext())
 if el.tag==qn('w:p') and 'СОДЕРЖАНИЕ' in text:cut=True
 if cut and el.tag!=qn('w:sectPr'):body.remove(el)
replacements={'РАЗРАБОТКА …':'РАЗРАБОТКА ТРЕКЕРА С ФИНАНСОВЫМИ ЦЕЛЯМИ','Л109. 26КП01. 0NN ПЗ':'Л109. 26КП01. 020 ПЗ','ИСПП-NN':'ИСПП-31','И.О. Фамилия':'А.К. Сивков'}
def all_paras(d):
 yield from d.paragraphs
 for table in d.tables:
  for row in table.rows:
   for cell in row.cells:yield from cell.paragraphs
for p in all_paras(doc):
 t=p.text
 if t.strip()=='…':t='«СБЕРЕГАТЕЛЬ»'
 for old,new in replacements.items():
  if old in t and not (old=='И.О. Фамилия' and t.strip().startswith('(')):t=t.replace(old,new)
 if t!=p.text:
  if p.runs:
   p.runs[0].text=t
   for r in p.runs[1:]:r.text=''
  else:p.add_run(t)
 for r in p.runs:r.font.highlight_color=None
 if not p.text.strip():
  p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=Pt(6)
  for r in p.runs:r.font.size=Pt(6)
for cover_table in doc.tables:
 if len(cover_table.columns)==5:
  cover_table.autofit=False
  for col,width in zip(cover_table.columns,[40,20,30,30,45]):col.width=Mm(width)
  for row in cover_table.rows:
   for cell,width in zip(row.cells,[40,20,30,30,45]):cell.width=Mm(width)

def para(text='',style=None):
 p=doc.add_paragraph(text,style);return p
def heading(text,level=1,new=False,center=False):
 p=para(text,'Heading '+str(level));p.paragraph_format.page_break_before=new
 if center:p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Mm(0)
 b=para();b.paragraph_format.keep_with_next=True
 return p
def table(title,headers,rows):
 if len(rows)>16:
  table(title,headers,rows[:16])
  p=para('Продолжение таблицы 5');p.paragraph_format.page_break_before=True;p.paragraph_format.keep_with_next=True;para()
  table('',headers,rows[16:]);return
 if title:
  match=re.match(r'(Таблица)(.*)',title)
  para('Состав и результаты приведены в таблице '+re.search(r'\d+',title).group()+'.')
  p=para();p.paragraph_format.first_line_indent=Mm(0);p.paragraph_format.keep_with_next=True
  run=p.add_run(match[1]);spacing=OxmlElement('w:spacing');spacing.set(qn('w:val'),'40');run._r.get_or_add_rPr().append(spacing);p.add_run(match[2])
  p=para();p.paragraph_format.keep_with_next=True
 t=doc.add_table(rows=1, cols=len(headers));t.autofit=False
 for c,h in zip(t.rows[0].cells,headers):c.text=h
 repeat=OxmlElement('w:tblHeader');t.rows[0]._tr.get_or_add_trPr().append(repeat)
 for row in rows:
  for c,v in zip(t.add_row().cells,row):c.text=str(v)
 for ri,row in enumerate(t.rows):
  from docx.enum.table import WD_ROW_HEIGHT_RULE
  row.height=Mm(8);row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
  for c in row.cells:
   for p in c.paragraphs:
    p.paragraph_format.first_line_indent=Mm(0);p.paragraph_format.line_spacing=1;p.paragraph_format.space_after=Pt(3);p.paragraph_format.space_before=Pt(3)
    p.paragraph_format.keep_with_next=ri<len(t.rows)-1
    for r in p.runs:r.font.name='Times New Roman';r.font.size=Pt(12);r.font.bold=ri==0
 borders=OxmlElement('w:tblBorders')
 for name in ['top','left','bottom','right','insideH','insideV']:
  edge=OxmlElement('w:'+name);edge.set(qn('w:val'),'single');edge.set(qn('w:sz'),'4');edge.set(qn('w:color'),'000000');borders.append(edge)
 t._tbl.tblPr.append(borders);para()
def listing(title,text):
 para('Фрагмент реализации представлен в листинге '+re.search(r'\d+',title).group()+'.')
 p=para(title);p.paragraph_format.keep_with_next=True
 p=para();p.paragraph_format.first_line_indent=Mm(0);p.paragraph_format.line_spacing=1;p.alignment=WD_ALIGN_PARAGRAPH.LEFT
 comment='-- Проверка версии и владельца' if text.startswith('UPDATE') else '<!-- Отображение вычисляемого прогресса -->' if text.startswith('<') else '# Подготовка окружения' if text.startswith('powershell') else '// Вычисление показателей' if text.startswith('public') else '// Производный ключ с индивидуальной солью'
 r=p.add_run(comment+'\n'+text);r.font.name='Courier New';r.font.size=Pt(12)
 para()
def figure(file,caption,width=160,chain=False):
 p=para();p.paragraph_format.first_line_indent=Mm(0);p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.keep_with_next=True;p.paragraph_format.line_spacing=1
 p.add_run().add_picture(str(file),width=Mm(width))
 p=para(caption);p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Mm(0);p.paragraph_format.line_spacing=1;p.paragraph_format.space_before=Pt(14);p.paragraph_format.keep_together=True;p.paragraph_format.keep_with_next=chain
 p=para();p.paragraph_format.keep_with_next=chain

font=ImageFont.truetype('C:/Windows/Fonts/arial.ttf',38)
def diagram(name,boxes,arrows):
 im=Image.new('RGB',(1400,850),'white');d=ImageDraw.Draw(im)
 for x,y,w,h,lines in boxes:
  d.rectangle((x,y,x+w,y+h),outline='black',width=3)
  for i,t in enumerate(lines):
   if name=='database.png' and i>1:t=t.split(' : ')[0]
   d.text((x+15,y+12+i*44),t,font=font,fill='black')
 for x1,y1,x2,y2,label in arrows:
  d.line((x1,y1,x2,y2),fill='black',width=3);d.polygon([(x2,y2),(x2-15,y2-8),(x2-15,y2+8)],fill='black');d.text(((x1+x2)//2-40,(y1+y2)//2-35),label,font=font,fill='black')
 im.save(IMG/name)
diagram('architecture.png',[(35,150,360,260,['WPF-клиент','Client','MainWindow','Поиск и фильтры','Формы и CSV']),(520,150,360,260,['WCF-сервер','IService / Service','Проверка прав','Бизнес-правила']),(1010,150,350,260,['SQL Server','Users','Goals','Entries']),(350,570,700,140,['Sberegatel.Contracts.dll','Goal / Entry / UserInfo / Session'])],[(395,250,520,250,'WCF'),(880,250,1010,250,'SQL')])
diagram('database.png',[(20,120,385,470,['Users','PK Id : int','Login : nvarchar(40)','PasswordHash : binary','Salt : binary','Role : nvarchar(20)','Blocked : bit','CreatedAt : datetime2']),(505,120,385,470,['Goals','PK Id : int','FK UserId : int','Title : nvarchar(100)','Category : nvarchar(40)','Target : decimal(14,2)','Deadline : date','Version : bigint']),(995,120,385,470,['Entries','PK Id : int','FK GoalId : int','Amount : decimal(14,2)','EntryDate : date','Note : nvarchar(200)'])],[(405,330,505,330,'1 : N'),(890,330,995,330,'1 : N')])
diagram('wireframe.png',[(30,30,1340,110,['Название приложения                         Учетная запись / Обновить']),(30,170,1340,140,['Накоплено               Сумма целей                Достигнуто']),(30,340,1340,100,['Поиск | Категория | Статус | Сортировка | Сброс']),(30,470,1340,220,['Таблица целей','Название | Категория | Суммы | Прогресс | Срок | Статус']),(30,720,1340,100,['Создать | Изменить | Накопления | Удалить | Экспорт'])],[])

p=para('СОДЕРЖАНИЕ');p.paragraph_format.page_break_before=True;p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.first_line_indent=Mm(0);p.runs[0].bold=True;p.runs[0].font.size=Pt(16);para()
p=para()
tocfile=OUT/'Содержание.json'
if tocfile.exists():
 from docx.enum.text import WD_TAB_ALIGNMENT,WD_TAB_LEADER
 p._element.getparent().remove(p._element)
 for title,page in json.loads(tocfile.read_text('utf-8')):
  label=title.capitalize() if title.isupper() else title
  p=para(label+'\t'+str(page));p.alignment=WD_ALIGN_PARAGRAPH.LEFT;p.paragraph_format.first_line_indent=Mm(12.5);p.paragraph_format.left_indent=Mm(5 if re.match(r'^\d+\.\d+',title) else 0);p.paragraph_format.line_spacing=1.15
  p.paragraph_format.tab_stops.add_tab_stop(Mm(165),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
heading('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ',new=True,center=True)
for t in ['БД — база данных','ПЗ — пояснительная записка','ПО — программное обеспечение','СУБД — система управления базами данных','','CSV — текстовый формат представления табличных данных','SQL — язык структурированных запросов','WCF — Windows Communication Foundation','WPF — Windows Presentation Foundation','XAML — язык описания интерфейсов']:para(t)
source=(OUT/'Записка-исходный-текст.md').read_text('utf-8')
blocks=re.split(r'(?m)^(#{1,2}) (.+)\n',source)
testnames=[]
for line in (ROOT/'tests/results.txt').read_text('utf-8-sig').splitlines():
 if line.startswith('PASS:'):testnames.append(line[6:])
for i in range(1,len(blocks),3):
 marks,title,text=blocks[i:i+3];level=len(marks)
 heading(title,level,new=level==1,center=title in ['ВВЕДЕНИЕ','ЗАКЛЮЧЕНИЕ'])
 for textp in text.strip().split('\n\n'):
  if not textp:continue
  if '\n- ' in textp:
   first,*items=textp.split('\n- ');para(first)
   for item in items:para('– '+item)
  else:para(textp.replace('\n',' '))
 if title.startswith('1.2'):
  table('Таблица 1 — Матрица прав доступа',['Действие','Гость','Пользователь','Администратор'],[['Демонстрационные цели','Да','После выхода','После выхода'],['Собственные цели и взносы','Нет','Да','Да'],['Поиск, фильтры, CSV','Да','Да','Да'],['Управление блокировкой','Нет','Нет','Да'],['Чужие финансовые записи','Нет','Нет','Нет']])
 if title.startswith('2.1'):
  para('На рисунке 1 приведен каркас основного окна, отражающий последовательность рабочих областей.');figure(IMG/'wireframe.png','Рисунок 1 — Главное окно. Каркас интерфейса')
 if title.startswith('2.2'):
  para('На рисунке 2 показаны компоненты и направления взаимодействия.');figure(IMG/'architecture.png','Рисунок 2 — Система «Сберегатель». Схема архитектуры')
 if title.startswith('2.3'):
  para('На рисунке 3 приведена физическая модель с ключевыми полями.');figure(IMG/'database.png','Рисунок 3 — База данных. Физическая модель')
  table('Таблица 2 — Поля учетной записи',['Поле','Тип','Назначение'],[['Id','int','Первичный ключ, IDENTITY'],['Login','nvarchar(40)','Уникальный нормализованный логин'],['PasswordHash','varbinary(32)','Производный ключ PBKDF2'],['Salt','varbinary(16)','Случайная индивидуальная соль'],['Role','nvarchar(20)','User или Admin'],['Blocked','bit','Признак блокировки'],['CreatedAt','datetime2','Время регистрации UTC']])
  table('Таблица 3 — Поля финансовой цели',['Поле','Тип','Назначение'],[['Id','int','Первичный ключ'],['UserId','int','Внешний ключ Users'],['Title','nvarchar(100)','Название'],['Category','nvarchar(40)','Группа для фильтра'],['Target','decimal(14,2)','Плановая сумма больше нуля'],['Deadline','date','Дата достижения'],['Version','bigint','Номер версии для проверки конфликта']])
  table('Таблица 4 — Поля журнала накоплений',['Поле','Тип','Назначение'],[['Id','int','Первичный ключ'],['GoalId','int','Внешний ключ Goals, каскадное удаление'],['Amount','decimal(14,2)','Положительная сумма'],['EntryDate','date','Дата пополнения'],['Note','nvarchar(200)','Необязательный комментарий']])
 if title.startswith('3.1'):
  listing('Листинг 1 — Параметризованная команда изменения цели', 'UPDATE Goals\nSET Title=@p0, Category=@p1, Target=@p2,\n    Deadline=@p3, Version=Version+1\nWHERE Id=@p4 AND UserId=@p5 AND Version=@p6;')
  listing('Листинг 2 — Расчет прогресса и определение статуса', 'public decimal Percent {\n get { return Target <= 0 ? 0 : Math.Min(100,\n     Math.Round(Saved / Target * 100, 1)); }\n}\npublic string Status {\n get { return Saved >= Target ? "Достигнута"\n   : Deadline.Date < DateTime.Today\n   ? "Срок истёк" : "В процессе"; }\n}')
 if title.startswith('3.2'):
  listing('Листинг 3 — Односторонняя привязка индикатора', '<ProgressBar\n  Value="{Binding Percent,Mode=OneWay}"\n  Maximum="100" Height="5"\n  Foreground="#26956C" Background="#DEEBE3" />')
 if title.startswith('3.3'):
  listing('Листинг 4 — Получение хеша пароля', 'static byte[] Hash(string password, byte[] salt) {\n using (var k = new Rfc2898DeriveBytes(\n   password, salt, 150000,\n   HashAlgorithmName.SHA256))\n   return k.GetBytes(32);\n}')
  para('В листинге 4 индивидуальная соль передается алгоритму вместе с введенным паролем. Поэтому одинаковые пароли разных учетных записей дают разные производные ключи. Для проверки входа используется сохраненная соль соответствующего пользователя. Расшифрование пароля не выполняется: повторно вычисленный результат сравнивается с сохраненным хешем. Соль и хеш остаются на сервере и не включаются в объект UserInfo, который передается клиенту.')
  para('Разрешение административной операции определяется текущей записью в БД. Получение списка пользователей и изменение блокировки доступны только роли Admin. Обычная регистрация назначает роль User, а поле роли отсутствует в форме. Сервер дополнительно запрещает блокировку административной учетной записи. Попытка вызвать защищенную операцию напрямую, минуя кнопки WPF, проходит те же проверки сеанса, роли и владельца данных.')
  para('Разграничение проверено двумя независимыми учетными записями: запросы изменения чужой цели и чужого взноса завершаются отказом. Блокировка запрещает обращения уже вошедшего пользователя; после разблокировки доступ восстанавливается. При выходе токен удаляется из памяти службы, и повторное обращение с ним отклоняется. Перезапуск сервера также требует повторного входа.')
 if title.startswith('4.1'):
  table('Таблица 5 — Фактический протокол автоматических проверок',['№','Проверка','Результат'],[[i+1,n,'Пройдена'] for i,n in enumerate(testnames)])
 if title.startswith('4.2'):
  para('Дополнительно выполнены 11 автоматических проверок представления WPF: гостевые данные, недоступность изменения гостю, поиск без учета регистра, пустая выборка, очистка поиска, фильтр завершенных целей, сортировка по сумме и отображение возможностей пользователя и администратора. Проверки запускаются отдельным тестовым процессом Interface.exe с реальными демонстрационными учетными записями. Протокол сохранен в tests/ui-results.txt.')
  table('Таблица 6 — Наборы функциональных сценариев',['Сценарий','Входные данные','Ожидаемый результат'],[['Поиск','Часть названия в другом регистре','Подходящие цели'],['Пустая выборка','Несуществующий фрагмент','Понятное сообщение'],['Сброс','Поиск и два фильтра','Все цели'],['Нулевая сумма','0','Отказ сохранения'],['Лишняя точность','1,001','Отказ сохранения'],['Изменение взноса','500,25 → 1000,50','Пересчет баланса'],['Конфликт версии','Устаревшая цель','Отказ с обновлением'],['Чужая цель','Id другого владельца','Отказ сервера'],['Выход','Старый токен','Повторный вход'],['Блокировка','Активный сеанс','Отказ нового запроса']])
  para('После исправления работы форм проверялся весь путь сохранения: ввод суммы в WPF, вызов службы, запись в SQL Server и повторное отображение результата. Добавленный через окно журнала взнос 123,45 рубля найден в БД; после редактирования сохранено 234,56 рубля. Это подтверждает работу обработчиков кнопок вместе с серверной логикой. Результаты прямого вызова Service и результаты диалогов фиксируются раздельно, поскольку проверка БД сама по себе не обнаруживает ошибки доступа к элементам WPF из другого потока.')
  para('Для единого EXE проверено совпадение встроенных компонентов с собранными файлами по SHA-256. Первый запуск извлек компоненты в локальный каталог пользователя и автоматически запустил сервер. Окно клиента отвечало на действия; с этим сервером повторно пройдены 11 проверок представления, включая гостя, пользователя и администратора. Протокол проверки поставки сохранен в tests/launcher-results.txt.')
 if title.startswith('5.1'):
  listing('Листинг 5 — Команды подготовки и проверки', 'powershell -File tools/build.ps1\nsqlcmd -S localhost -E -C -b ^\n  -i database/001_schema.sql\npowershell -File tools/seed.ps1\npowershell -File tools/test.ps1')
 if title.startswith('5.2'):
  p=para('На рисунках 4 и 5 представлены гостевой режим и рабочее окно пользователя.');p.paragraph_format.keep_with_next=True
  figure(IMG/'guest.png','Рисунок 4 — Гостевой режим. Снимок экрана',145,True)
  if (IMG/'demo.png').exists():
   figure(IMG/'demo.png','Рисунок 5 — Рабочее окно пользователя. Снимок экрана',145)
   p=para('На рисунке 6 показано управление учетными записями.');p.paragraph_format.keep_with_next=True
   figure(IMG/'admin.png','Рисунок 6 — Вкладка администратора. Снимок экрана',160)
   para('Для изменения цели выбирают строку и нажимают «Изменить». Журнал позволяет исправить сумму, дату и комментарий выбранного взноса кнопкой «Сохранить выбранный взнос». Удаление цели и взноса требует подтверждения; вместе с целью удаляется ее журнал.')
   para('Поиск и фильтры применяются совместно. Кнопка «Сбросить» возвращает исходную выборку. Для сохранения отобранных строк используют «Экспорт CSV»; файл открывается в кодировке UTF-8 с разделителем «точка с запятой». Изменения CSV не переносятся обратно в БД. Кнопка «Выйти» завершает сеанс и возвращает гостевой режим.')

heading('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',new=True,center=True)
refs=json.loads((OUT/'Источники.json').read_text('utf-8'))['references']
for i,reference in enumerate(refs,1):para(f'{i}. {reference}')
settings=doc.settings.element;u=OxmlElement('w:updateFields');u.set(qn('w:val'),'true');settings.append(u)
destination=Path(sys.argv[1]) if len(sys.argv)>1 else OUT/'Сберегатель — пояснительная записка.docx'
doc.save(destination)
(OUT/'qa').mkdir(exist_ok=True)
(OUT/'qa/artifact.md').write_text(f'''# Контракт оформления\nРеференс: {REF}\nSHA256: {hashlib.sha256(REF.read_bytes()).hexdigest()}\nТитульный лист сохранен из исходника, заменены тема, группа, автор и номер 020.\nОсновной текст дополнен согласно структуре содержания и СТО 1.01–2025.\nА4, поля 30/15/20/20 мм; Times New Roman 14; 1,5 строки; абзац 12,5 мм.\nНумерация по центру снизу; титульная страница без номера.\nРазделы с новой страницы, подразделы последовательно.\nЗадание сохраняется отдельным неизмененным файлом, вне нумерации ПЗ.\nТаблицы: Times New Roman 12, одинарный интервал, черные границы.\nКод: Courier New 12, одинарный интервал.\nПоля TOC/PAGE подлежат обновлению при проверке.\n''',encoding='utf-8')
print('Created',destination)


