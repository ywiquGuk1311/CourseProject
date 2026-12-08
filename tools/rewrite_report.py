from pathlib import Path
from copy import deepcopy
import json,re,sys
from docx import Document
from docx.shared import Mm,Pt,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH,WD_BREAK,WD_TAB_ALIGNMENT,WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[1]
QA=ROOT/'docs/qa/rewrite-2026-12-07'
REF=ROOT/'tools/templates/report-reference.docx'
OUT=Path(sys.argv[1]) if len(sys.argv)>1 else ROOT/'docs/Сберегатель — пояснительная записка.docx'
doc=Document(REF)
body=doc.element.body
remove=False
for el in list(body):
 if el.tag==qn('w:p') and ''.join(el.itertext()).strip().lower()=='содержание':remove=True
 if remove and el.tag!=qn('w:sectPr'):body.remove(el)
# The heading may contain repeated XML text in itertext; use paragraph index as fallback.
for p in list(doc.paragraphs):
 if p.text.strip().lower()=='содержание':
  el=p._p
  while el is not None and el.tag!=qn('w:sectPr'):
   nxt=el.getnext();body.remove(el);el=nxt
  break
for rid,rel in list(doc.part.rels.items()):
 if rel.reltype.endswith('/image'):doc.part.drop_rel(rid)
for p in list(doc.paragraphs)+[p for t in doc.tables for row in t.rows for c in row.cells for p in c.paragraphs]:
 t=p.text
 for a,b in [('РАЗРАБОТКА ПРИЛОЖЕНИЯ ДЛЯ','РАЗРАБОТКА ТРЕКЕРА'),('ПОСТРОЕНИЯ ЛИЧНОЙ БАЗЫ ЗНАНИЙ','С ФИНАНСОВЫМИ ЦЕЛЯМИ'),('«АНДЕЗИТ»','«СБЕРЕГАТЕЛЬ»'),('005 ПЗ','020 ПЗ'),('В.В. Власов','А.К. Сивков'),('08.12.2026',''),('09.12.2026','')]:t=t.replace(a,b)
 if p.text!=t:
  if p.runs:
   p.runs[0].text=t
   for r in p.runs[1:]:r.text=''
  else:p.add_run(t)
 if not t.strip():
  p.paragraph_format.line_spacing=Pt(5);p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0)
  for r in p.runs:r.font.size=Pt(5)
 for r in p.runs:r.font.highlight_color=None
for table in doc.tables:
 if len(table.columns)==5:
  table.autofit=False
  for col,w in zip(table.columns,[45,22,28,30,40]):col.width=Mm(w)
  for row in table.rows:
   for c,w in zip(row.cells,[45,22,28,30,40]):
    c.width=Mm(w)
    for q in c.paragraphs:
     q.alignment=WD_ALIGN_PARAGRAPH.CENTER
     for r in q.runs:r.font.size=Pt(14)
doc.core_properties.author='Сивков Александр Кириллович'
doc.core_properties.last_modified_by='Сивков А. К.'
doc.core_properties.title='Разработка трекера с финансовыми целями «Сберегатель»'
doc.core_properties.subject='Курсовой проект по МДК.02.01'

for name,size in [('Основной',14),('Title',16),('Heading 1',16),('Heading 2',14),('Подпись рисунка',14),('Подпись элемента',14),('Листинг',12)]:
 st=doc.styles[name];st.font.name='Courier New' if name=='Листинг' else 'Times New Roman';st.font.size=Pt(size);st.font.color.rgb=RGBColor(0,0,0)
 fonts=st.element.get_or_add_rPr().get_or_add_rFonts()
 for key in list(fonts.attrib):
  if 'theme' in key.lower():del fonts.attrib[key]
 for key in ['ascii','hAnsi','eastAsia','cs']:fonts.set(qn('w:'+key),st.font.name)
 if name.startswith('Heading'):
  st.paragraph_format.space_after=Pt(0);st.paragraph_format.space_before=Pt(0)
 if name=='Title':st.paragraph_format.space_after=Pt(0)
 if name=='Листинг':
  st.paragraph_format.line_spacing=1;st.paragraph_format.space_before=Pt(0);st.paragraph_format.space_after=Pt(0);st.paragraph_format.first_line_indent=Mm(0);st.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.LEFT

def normalize_text(t):
 t=t.replace('\u2014','\u2013')
 return re.sub(r'(\d) (ГБ|МБ|ГГц|байта|байт|рубля|рублей|процентов|%)(?!\w)',lambda m:m[1]+'\u00a0'+m[2],t)

def p(t='',style='Основной'):
 return doc.add_paragraph(normalize_text(t),style)
def blank(keep=False):
 q=p();q.paragraph_format.line_spacing=Pt(14);q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.space_before=Pt(0);q.paragraph_format.space_after=Pt(0);q.paragraph_format.keep_with_next=keep
 q.add_run().font.size=Pt(14)
 return q
def suppress_numbering(p):
 n=OxmlElement('w:numPr');i=OxmlElement('w:numId');i.set(qn('w:val'),'0');n.append(i);p._p.get_or_add_pPr().append(n)
def heading(t,level=1):
 if level==2 and doc.paragraphs[-1].text.strip():blank(True)
 q=p(t,'Heading '+str(level));suppress_numbering(q);q.paragraph_format.first_line_indent=Mm(12.5);q.paragraph_format.keep_with_next=True;blank(True);return q
def title(t):
 q=p(t,'Title');q.paragraph_format.keep_with_next=True;q.paragraph_format.first_line_indent=Mm(0);blank(True);return q
def picture(name,caption,width):
 q=p();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.line_spacing=1;q.paragraph_format.keep_with_next=True
 shape=q.add_run().add_picture(str(ROOT/'docs/images'/name),width=Mm(max(160,float(width))))
 # Trim only unused white canvas in diagrams, retaining the physical text size.
 trims={'architecture.png':(120,110),'database.png':(90,230)}
 if name in trims:
  top,bottom=trims[name]
  fill=shape._inline.xpath('.//pic:blipFill')[0]
  crop=OxmlElement('a:srcRect');crop.set('t',str(round(top/850*100000)));crop.set('b',str(round(bottom/850*100000)))
  fill.insert(1,crop)
  shape.height=round(shape.height*(850-top-bottom)/850)
 views={'guest.png':(800,20,450,260),'demo.png':(42,410,450,281),'admin.png':(40,350,450,340)}
 if name=='database-workbench.png':
  fill=shape._inline.xpath('.//pic:blipFill')[0]
  crop=OxmlElement('a:srcRect')
  for k,v in [('l',405/1920),('r',(1920-405-760)/1920),('t',255/1020),('b',(1020-255-390)/1020)]:crop.set(k,str(round(v*100000)))
  fill.insert(1,crop);shape.width=Mm(165);shape.height=round(shape.width*390/760)
 if name in views:
  x,y,w,h=views[name]
  fill=shape._inline.xpath('.//pic:blipFill')[0]
  crop=OxmlElement('a:srcRect')
  for k,v in [('l',x/1280),('r',(1280-x-w)/1280),('t',y/800),('b',(800-y-h)/800)]:crop.set(k,str(round(v*100000)))
  fill.insert(1,crop);shape.height=round(shape.width*h/w)
 # Grayscale is a native drawing effect; the original app and image files are unchanged.
 blip=shape._inline.xpath('.//a:blip')[0];blip.append(OxmlElement('a:grayscl'))
 q=p(caption,'Подпись рисунка');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.line_spacing=1;q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.space_before=Pt(14);q.paragraph_format.space_after=Pt(14);q.paragraph_format.keep_together=True

codes={
'percent':'''public decimal Percent
{
    get
    {
        return Target <= 0 ? 0 : Math.Min(100,
            Math.Round(Saved / Target * 100, 1));
    }
}
public string Status
{
    get
    {
        return Saved >= Target ? "Достигнута" :
            Deadline.Date < DateTime.Today
            ? "Срок истёк" : "В процессе";
    }
}''',
'query':'''SELECT g.Id, g.Title, g.Category, g.Target,
       g.Deadline, g.Version,
       COALESCE((SELECT SUM(e.Amount)
                 FROM Entries e
                 WHERE e.GoalId = g.Id), 0)
FROM Goals g
WHERE g.UserId = @p0''',
'validate':'''public static void ValidateGoal(Goal g)
{
    Require(g != null, "Не указана цель.");
    g.Title = Clean(g.Title, 1, 100, "Название");
    g.Category = Clean(g.Category, 1, 40,
        "Категория");
    Money(g.Target);
    Require(g.Deadline.Date >=
        new DateTime(2000, 1, 1)
        && g.Deadline.Date <=
        new DateTime(2100, 12, 31),
        "Дата должна быть в диапазоне 2000–2100 годов.");
    if (g.Id == 0)
        Require(g.Deadline.Date >= DateTime.Today,
            "Для новой цели выберите сегодняшний " +
            "или будущий день.");
}''',
'xaml':'''<DataGridTemplateColumn Header="Прогресс" Width="110">
  <DataGridTemplateColumn.CellTemplate>
    <DataTemplate>
      <StackPanel Margin="8,3">
        <TextBlock Text="{Binding Percent,
            StringFormat={}{0}%}"/>
        <ProgressBar Value="{Binding Percent,
            Mode=OneWay}"
            Maximum="100" Height="5"
            Foreground="#26956C" Background="#DEEBE3"/>
      </StackPanel>
    </DataTemplate>
  </DataGridTemplateColumn.CellTemplate>
</DataGridTemplateColumn>''',
'login':'''b.IsEnabled = false;
try
{
    var loginValue = login.Text;
    var passwordValue = visiblePassword.Visibility
        == Visibility.Visible
        ? visiblePassword.Text : password.Password;
    var createAccount = register.IsChecked == true;
    session = await Call(api => createAccount
        ? api.Register(loginValue, passwordValue)
        : api.Login(loginValue, passwordValue));
    d.DialogResult = true;
}
finally
{
    b.IsEnabled = true;
}''',
'hash':'''static byte[] Hash(string password, byte[] salt)
{
    using (var k = new Rfc2898DeriveBytes(
        password, salt, 150000,
        HashAlgorithmName.SHA256))
    {
        return k.GetBytes(32);
    }
}''',
'auth':'''Ticket t;
Require(token != null
    && sessions.TryGetValue(token, out t),
    "Войдите в учетную запись.");
t = sessions[token];
Require(t.Expires > DateTime.UtcNow,
    "Сеанс завершён. Войдите снова.");

// Далее выполняется запрос к Users по t.UserId.
Require(r.Read() && !r.GetBoolean(3),
    "Учетная запись недоступна.");
var u = new UserInfo
{
    Id = r.GetInt32(0), Login = r.GetString(1),
    Role = r.GetString(2), Blocked = r.GetBoolean(3)
};
Require(!admin || u.Role == "Admin",
    "Недостаточно прав.");
return u;''',
'test':'''s.SaveEntry(a.Token, new Entry
{
    GoalId = g.Id,
    Amount = 500.25m,
    Date = DateTime.Today,
    Note = "Первый"
});
var fresh = s.Goals(a.Token).Single();
Check(fresh.Saved == 500.25m
    && fresh.Percent == 50,
    "Exact decimal progress");
Denied(() => s.SaveGoal(a.Token, g),
    "Stale goal version rejected");''',
'setup':'''powershell -File tools/build.ps1
sqlcmd -S localhost -E -C -b ^
    -i database/001_schema.sql
powershell -File tools/seed.ps1'''
}
comments={
 'percent':'// Прогресс и статус финансовой цели',
 'query':'-- Сумма взносов и цели текущего владельца',
 'validate':'// Проверка обязательных полей, суммы и срока',
 'xaml':'<!-- Вывод вычисляемого прогресса цели -->',
 'login':'// Чтение полей перед фоновым вызовом службы',
 'hash':'// Производный ключ с индивидуальной солью',
 'auth':'// Проверка токена и действующей учётной записи',
 'test':'// Проверка точности суммы и конфликта версии',
 'setup':'REM Команды выполняются из каталога проекта'
}
for key in codes:codes[key]=comments[key]+'\n'+codes[key]

def listing(key,caption):
 q=p(caption,'Подпись элемента');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.space_before=Pt(14);q.paragraph_format.space_after=Pt(14);q.paragraph_format.keep_with_next=True
 lines=codes[key].splitlines()
 for i,line in enumerate(lines):
  q=p(line,'Листинг');q.paragraph_format.keep_with_next=i==0 or len(lines)-3<=i<len(lines)-1;q.paragraph_format.keep_together=True
 q=p();q.paragraph_format.line_spacing=Pt(7);q.paragraph_format.space_after=Pt(0)

tests=[
('1. Создание финансовой цели.\nИсходное состояние: подготовлена обычная учётная запись, список целей пуст. Открыть форму новой цели. Указать название «Отпуск», категорию «Путешествия», сумму 1000,50 рубля и срок через десять дней. Сохранить цель и просмотреть её в списке.','Появляется новая цель с заданными названием, категорией, суммой и сроком. Начальные накопления равны нулю; цель принадлежит текущему пользователю.','Цель «Отпуск» сохранена. Плановая сумма равна 1000,50 рубля, накопления – 0 рублей. У другого пользователя эта цель не отображается.'),
('2. Взнос и расчёт прогресса.\nИсходное состояние: у цели плановая сумма 1000,50 рубля, взносов нет. Выбрать цель, открыть журнал накоплений. Добавить взнос 500,25 рубля на текущую дату с комментарием «Первый». Сохранить запись и просмотреть обновлённые показатели цели.','В журнале сохраняется взнос с указанной суммой и датой. Накопления составляют 500,25 рубля. Прогресс рассчитывается как 500,25 / 1000,50 × 100 = 50 %.','Взнос сохранён. Сервер вернул накопления 500,25 рубля и прогресс 50 %. Расчёт с десятичными суммами соответствует ожидаемому результату.'),
('3. Отклонение неверной суммы.\nИсходное состояние: существует цель и открыт её журнал. Ввести новый взнос с суммой минус 1 рубль и текущей датой. Попытаться сохранить запись. Проверить, принял ли сервер недопустимую сумму.','Сервер отклоняет отрицательную сумму и возвращает сообщение об ошибке. Недопустимый взнос не сохраняется.','Операция завершилась отказом с FaultException. Отрицательный взнос не принят сервером.'),
('4. Защита чужой цели.\nИсходное состояние: подготовлены две обычные учётные записи, цель создана первым пользователем. Вызвать метод удаления цели, передав её идентификатор и версию, но токен второго пользователя. Проверить реакцию серверной службы на обращение к чужому объекту.','Сервер определяет владельца цели и отклоняет удаление от имени другого пользователя. Изменение чужой записи не допускается независимо от переданного идентификатора.','Получен отказ в доступе. Проверка Cross-user goal delete подтвердила, что второй пользователь не может удалить цель первого.'),
('5. Удаление цели со взносами.\nИсходное состояние: у пользователя существует цель, в её журнале есть взнос. Получить актуальную версию цели. Выбрать удаление и подтвердить действие. После выполнения операции просмотреть список целей; проверить удаление связанных записей из таблицы Entries.','Цель исчезает из списка. Связанные с ней взносы удаляются каскадно. В базе не остаются записи журнала, ссылающиеся на удалённую цель.','Цель удалена, список целей пользователя пуст. Связанные взносы удалены ограничением внешнего ключа с ON DELETE CASCADE.')]
def test_table():
 for chunk,limit in [(0,3),(3,5)]:
  cap='Таблица 1 – Набор функциональных тестов приложения' if chunk==0 else 'Продолжение таблицы 1'
  q=p('','Подпись элемента');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.keep_with_next=True;q.paragraph_format.space_after=Pt(14)
  if chunk==0:
   run=q.add_run('Таблица');spacing=OxmlElement('w:spacing');spacing.set(qn('w:val'),'40');run._r.get_or_add_rPr().append(spacing);q.add_run(cap[len('Таблица'):])
  else:q.add_run(cap)
  if chunk:q.paragraph_format.page_break_before=True
  t=doc.add_table(rows=1,cols=3);t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
  for col,width in zip(t.columns,[67,55,43]):col.width=Mm(width)
  for c,v in zip(t.rows[0].cells,['Действие','Ожидаемый результат','Полученный результат']):c.text=v
  for row in tests[chunk:limit]:
   for c,v in zip(t.add_row().cells,row):c.text=normalize_text(v)
  for i,row in enumerate(t.rows):
   row.height=Mm(8);row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
   if i==0:row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
   row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
   for c,width in zip(row.cells,[67,55,43]):
    c.width=Mm(width);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for q in c.paragraphs:
     q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.space_before=Pt(4);q.paragraph_format.space_after=Pt(4);q.paragraph_format.line_spacing=1
     q.alignment=WD_ALIGN_PARAGRAPH.CENTER if i==0 else WD_ALIGN_PARAGRAPH.LEFT
     for r in q.runs:r.font.name='Times New Roman';r.font.size=Pt(14);r.font.bold=i==0
  borders=OxmlElement('w:tblBorders')
  for side in ['top','left','bottom','right','insideH','insideV']:
   edge=OxmlElement('w:'+side);edge.set(qn('w:val'),'single');edge.set(qn('w:sz'),'4');edge.set(qn('w:color'),'000000');borders.append(edge)
  t._tbl.tblPr.append(borders)
 p()

source=(ROOT/'docs/Записка-исходный-текст.md').read_text(encoding='utf-8')
heads=[re.sub(r'^#+ ','',line) for line in source.splitlines() if line.startswith('#')]
items=[('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ',3)]+[(s,4) for s in heads]+[('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',30)]
tocfile=ROOT/'docs/Содержание.json'
if tocfile.exists():items=json.loads(tocfile.read_text(encoding='utf-8'))
title('СОДЕРЖАНИЕ')
for text,page in items:
 q=p();q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.line_spacing=1.5;q.paragraph_format.space_after=Pt(0);q.alignment=WD_ALIGN_PARAGRAPH.LEFT
 q.paragraph_format.tab_stops.add_tab_stop(Mm(165),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
 q.paragraph_format.left_indent=Mm(17.5 if re.match(r'^\d\.\d',text) else 12.5)
 q.add_run(text.capitalize() if text.isupper() else text);q.add_run('\t'+str(page))
title('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
p('В настоящем техническом отчёте применяются следующие сокращения и обозначения:')
for text in ['БД – база данных','ОС – операционная система','ПО – программное обеспечение','СУБД – система управления базами данных','ADO.NET – набор средств .NET для работы с данными','CSV – текстовый формат представления табличных данных','EXE – исполняемый файл Windows','PBKDF2 – функция формирования ключа на основе пароля','SQL – язык структурированных запросов','WCF – технология взаимодействия программных служб','WPF – технология создания оконного интерфейса','XAML – язык описания интерфейса приложения']:
 if text.startswith('ADO.NET'):blank()
 p(text)
block=[]
def flush():
 if block:p(' '.join(block));block.clear()
for line in source.splitlines():
 if not line.strip():flush();continue
 if line.startswith('# '):flush();t=line[2:];title(t) if not t[0].isdigit() else heading(t)
 elif line.startswith('## '):flush();heading(line[3:],2)
 elif line.startswith('- '):flush();p(line[2:],'Список маркированный')
 elif line.startswith('@figure '):flush();picture(*line[8:].split('|'))
 elif line.startswith('@listing '):flush();listing(*line[9:].split('|'))
 elif line=='@tests':flush();test_table()
 else:block.append(line)
flush()
title('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
refs=json.loads((ROOT/'docs/Источники.json').read_text(encoding='utf-8'))['references']
for i,ref in enumerate(refs,1):p(f'{i}. {ref}')
doc.save(OUT)
print('Saved',OUT)
