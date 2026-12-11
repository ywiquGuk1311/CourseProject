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
# Load the actual supplied DOTX, retaining its native style and numbering parts.
from io import BytesIO
from zipfile import ZipFile
buf=BytesIO()
with ZipFile(ROOT/'tools/templates/Template.dotx') as source, ZipFile(buf,'w') as target:
 for name in source.namelist():
  data=source.read(name)
  if name=='[Content_Types].xml':data=data.replace(b'wordprocessingml.template.main+xml',b'wordprocessingml.document.main+xml')
  target.writestr(name,data)
buf.seek(0);doc=Document(buf);body=doc.element.body
for el in list(body):
 if el.tag!=qn('w:sectPr'):body.remove(el)
cover=Document(ROOT/'docs/sources/Титульный лист и содержание.docx')
for el in cover.element.body:
 if el.tag==qn('w:sectPr'):break
 if el.tag==qn('w:p') and ''.join(el.xpath('.//w:t/text()')).strip()=='СОДЕРЖАНИЕ':break
 copied=deepcopy(el)
 for st in copied.xpath('.//w:pStyle'):
  old=st.get(qn('w:val'));name=cover.styles[old].name
  st.set(qn('w:val'),doc.styles[name].style_id if name in doc.styles else doc.styles['Normal'].style_id)
 body.insert(len(body)-1,copied)
# Cover formatting follows the original college form and STO Appendix A.
from docx.text.paragraph import Paragraph
for el in body.xpath('.//w:p'):
 q=Paragraph(el,doc);q.style=doc.styles['Normal']
 pr=q._p.get_or_add_pPr()
 for n in list(pr):
  if n.tag in [qn('w:numPr'),qn('w:spacing'),qn('w:ind')]:pr.remove(n)
 q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.line_spacing=1
 if not q.text.strip():q.paragraph_format.line_spacing=Pt(12)
 for r in q.runs:
  oldsize=r.font.size
  for n in list(r._r.get_or_add_rPr()):
   if n.tag in [qn('w:rStyle'),qn('w:highlight')]:r._r.rPr.remove(n)
  r.font.name='Times New Roman';r.font.size=oldsize or Pt(12);r.font.italic=False;r.font.color.rgb=RGBColor(0,0,0)
# Mark only the institution and document type as bold.
for i,q in enumerate(doc.paragraphs):
 for r in q.runs:r.bold=i<8 or q.text=='КУРСОВОЙ ПРОЕКТ'
values=['РАЗРАБОТКА ТРЕКЕРА С ФИНАНСОВЫМИ','ЦЕЛЯМИ «СБЕРЕГАТЕЛЬ»','Л109. 26КП01. 020 ПЗ']
for i,t in enumerate(doc.tables):
 seen=set()
 for row in t.rows:
  for c in row.cells:
   if c._tc in seen:continue
   seen.add(c._tc)
   for q in c.paragraphs:
    text=q.text.replace('ИСПП-NN','ИСПП-31').replace('08.12.2026','').replace('09.12.2026','')
    if text.strip()=='И.О. Фамилия':text='А.К. Сивков'
    if q.runs:
     q.runs[0].text=text
     for r in q.runs[1:]:r.text=''
    for r in q.runs:r.font.size=Pt(14 if i==2 else 20);r.bold=False;r.italic=False
for row,text in zip(doc.tables[0].rows,values):
 q=row.cells[0].paragraphs[0];q.runs[0].text=text
 for r in q.runs[1:]:r.text=''
old=doc.tables[2];t=doc.add_table(rows=4,cols=5);t.autofit=False
old._tbl.addprevious(t._tbl);old._tbl.getparent().remove(old._tbl)
widths=[40,28,30,30,37]
for col,w in zip(t.columns,widths):col.width=Mm(w)
values=[['Студент','ИСПП-31','','08.12.2026','А.К. Сивков'],['','(Группа)','(Подпись)','(Дата)','(И.О. Фамилия)'],['Преподаватель','','','09.12.2026','Ю.С. Маломан'],['','','(Подпись)','(Дата)','(И.О. Фамилия)']]
for i,row in enumerate(t.rows):
 for j,(c,w,text) in enumerate(zip(row.cells,widths,values[i])):
  c.width=Mm(w);q=c.paragraphs[0];q.style='Normal';q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.line_spacing=1
  run=q.add_run(text);run.font.name='Times New Roman';run.font.size=Pt(12 if i in [1,3] else 14);run.bold=False
  if i in [0,2] and j>0:
   borders=OxmlElement('w:tcBorders');edge=OxmlElement('w:bottom');edge.set(qn('w:val'),'single');edge.set(qn('w:sz'),'8');borders.append(edge);c._tc.get_or_add_tcPr().append(borders)
for rid,rel in list(doc.part.rels.items()):
 if rel.reltype.endswith(('/image','/header','/footer')):doc.part.drop_rel(rid)
sec=doc.sections[0]
for el in list(sec._sectPr):
 if el.tag in [qn('w:headerReference'),qn('w:footerReference')]:sec._sectPr.remove(el)
sec.different_first_page_header_footer=True
doc.settings.odd_and_even_pages_header_footer=False
# Manual bibliographic line breaks must not stretch short metadata across the page.
compat=doc.settings.element.find(qn('w:compat'))
if compat is None:
 compat=OxmlElement('w:compat');doc.settings.element.append(compat)
if compat.find(qn('w:doNotExpandShiftReturn')) is None:compat.append(OxmlElement('w:doNotExpandShiftReturn'))
q=sec.footer.paragraphs[0];q.alignment=WD_ALIGN_PARAGRAPH.CENTER
field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');q._p.append(field)
doc.core_properties.author='Сивков Александр Кириллович'
doc.core_properties.title='Разработка трекера с финансовыми целями «Сберегатель»'

def normalize_text(t):
 t=t.replace('\u2014','\u2013')
 return re.sub(r'(\d) (ГБ|МБ|ГГц|байта|байт|рубль|рубля|рублей|процентов|%)(?!\w)',lambda m:m[1]+'\u00a0'+m[2],t)

def p(t='',style='Основной'):
 return doc.add_paragraph(normalize_text(t),style)
def blank(keep=False):
 q=p();q.paragraph_format.line_spacing=Pt(14);q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.space_before=Pt(0);q.paragraph_format.space_after=Pt(0);q.paragraph_format.keep_with_next=keep
 q.add_run().font.size=Pt(14)
 return q
def suppress_numbering(p):
 n=OxmlElement('w:numPr');i=OxmlElement('w:numId');i.set(qn('w:val'),'0');n.append(i);p._p.get_or_add_pPr().append(n)
def heading(t,level=1):
 # Spacing is inherited from the supplied heading style.
 q=p(t,'Heading '+str(level));suppress_numbering(q);q.paragraph_format.first_line_indent=Mm(12.5);q.paragraph_format.keep_with_next=True;return q
def title(t):
 q=p(t,'Заголовок Содержание' if t=='СОДЕРЖАНИЕ' else 'Title');q.paragraph_format.keep_with_next=True;q.paragraph_format.first_line_indent=Mm(0);blank(True);return q
def picture(name,caption,width):
 # Keep each figure with the complete paragraph introducing it.
 if doc.paragraphs and doc.paragraphs[-1].text.strip():doc.paragraphs[-1].paragraph_format.keep_with_next=True
 q=p(style='Рисунок');q.paragraph_format.keep_with_next=True
 display_width=float(width) if name in ['account.png','goal-form.png'] else max(160,float(width))
 shape=q.add_run().add_picture(str(ROOT/'docs/images'/name),width=Mm(display_width))
 # Trim only unused white canvas in diagrams, retaining the physical text size.
 trims={'architecture.png':(120,110),'database.png':(90,230)}
 if name in trims:
  top,bottom=trims[name]
  fill=shape._inline.xpath('.//pic:blipFill')[0]
  crop=OxmlElement('a:srcRect');crop.set('t',str(round(top/850*100000)));crop.set('b',str(round(bottom/850*100000)))
  fill.insert(1,crop)
  shape.height=round(shape.height*(850-top-bottom)/850)
 views={}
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
 q=p(caption,'Подпись рисунка');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.line_spacing=1;q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.keep_together=True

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
'login':'''void Filter()
{
    if (w == null) return;
    IEnumerable<Goal> q = goals;
    string text = UI<TextBox>("Search").Text.Trim();
    q = q.Where(g => g.Title.IndexOf(text,
        StringComparison.CurrentCultureIgnoreCase) >= 0
        || g.Category.IndexOf(text,
        StringComparison.CurrentCultureIgnoreCase) >= 0);
    var category = UI<ComboBox>("Category");
    if (category.SelectedIndex > 0)
        q = q.Where(g => g.Category ==
            (string)category.SelectedItem);
    var status = UI<ComboBox>("StatusFilter");
    if (status.SelectedIndex > 0)
    {
        var selected = (ComboBoxItem)status.SelectedItem;
        q = q.Where(g => g.Status == (string)selected.Content);
    }
    switch (UI<ComboBox>("Sort").SelectedIndex)
    {
        case 1:
            q = q.OrderByDescending(g => g.Deadline);
            break;
        case 2:
            q = q.OrderBy(g => g.Target);
            break;
        case 3:
            q = q.OrderByDescending(g => g.Target);
            break;
        case 4:
            q = q.OrderBy(g => g.Title);
            break;
        default:
            q = q.OrderBy(g => g.Deadline);
            break;
    }
    var result = q.ToList();
    UI<DataGrid>("GoalsGrid").ItemsSource = result;
    UI<TextBlock>("Count").Text = result.Count == 0
        ? "Целей не найдено. Создайте цель " +
          "или измените условия поиска."
        : "Показано целей: " + result.Count;
}''',
'hash':'''public Session Register(string login, string password)
{
    login = Clean(login, 3, 40, "Логин").ToLowerInvariant();
    Require(Regex.IsMatch(login, "^[a-z0-9_.-]+$"),
        "Логин: латинские буквы, цифры, точка, " +
        "дефис и подчёркивание.");
    Require(password != null && password.Length >= 8
        && password.Length <= 128,
        "Пароль: от 8 до 128 символов.");
    var salt = new byte[16];
    using (var rng = RandomNumberGenerator.Create())
        rng.GetBytes(salt);
    using (var c = Open())
    try
    {
        int id = Convert.ToInt32(Cmd(c,
            "INSERT Users(Login,PasswordHash,Salt,Role) " +
            "OUTPUT INSERTED.Id " +
            "VALUES(@p0,@p1,@p2,'User')",
            login, Hash(password, salt), salt).ExecuteScalar());
        return Issue(new UserInfo
        {
            Id = id, Login = login, Role = "User"
        });
    }
    catch (SqlException e)
    {
        if (e.Number == 2601 || e.Number == 2627)
            throw new FaultException("Этот логин уже занят.");
        throw;
    }
}
public Session Login(string login, string password)
{
    login = (login ?? "").Trim().ToLowerInvariant();
    Require(login.Length <= 40 && password != null
        && password.Length <= 128,
        "Неверный логин или пароль.");
    Tuple<int, DateTime> a;
    if (attempts.TryGetValue(login, out a))
        Require(a.Item1 < 5
            || a.Item2 < DateTime.UtcNow.AddMinutes(-1),
            "Слишком много попыток. Повторите через минуту.");
    using (var c = Open())
    using (var r = Cmd(c,
        "SELECT Id,Login,Role,Blocked,Salt,PasswordHash " +
        "FROM Users WHERE Login=@p0", login).ExecuteReader())
    {
        bool found = r.Read();
        bool ok = found
            && Equal(Hash(password, (byte[])r[4]),
                (byte[])r[5]);
        if (!ok)
        {
            attempts.AddOrUpdate(login,
                Tuple.Create(1, DateTime.UtcNow),
                (k, v) => Tuple.Create(
                    v.Item2 < DateTime.UtcNow.AddMinutes(-1)
                    ? 1 : v.Item1 + 1, DateTime.UtcNow));
            throw new FaultException(
                "Неверный логин или пароль.");
        }
        Require(!r.GetBoolean(3),
            "Учетная запись заблокирована.");
        Tuple<int, DateTime> gone;
        attempts.TryRemove(login, out gone);
        return Issue(new UserInfo
        {
            Id = r.GetInt32(0), Login = r.GetString(1),
            Role = r.GetString(2)
        });
    }
}''',
'auth':'''UserInfo Auth(string token, bool admin = false)
{
    Ticket t;
    Require(token != null
        && sessions.TryGetValue(token, out t),
        "Войдите в учетную запись.");
    t = sessions[token];
    Require(t.Expires > DateTime.UtcNow,
        "Сеанс завершён. Войдите снова.");
    using (var c = Open())
    using (var r = Cmd(c,
        "SELECT Id,Login,Role,Blocked FROM Users " +
        "WHERE Id=@p0", t.UserId).ExecuteReader())
    {
        Require(r.Read() && !r.GetBoolean(3),
            "Учетная запись недоступна.");
        var u = new UserInfo
        {
            Id = r.GetInt32(0),
            Login = r.GetString(1),
            Role = r.GetString(2),
            Blocked = r.GetBoolean(3)
        };
        Require(!admin || u.Role == "Admin",
            "Недостаточно прав.");
        return u;
    }
}''',
'delete':'''public void DeleteGoal(string token, int id, long version)
{
    var u = Auth(token);
    using (var c = Open()) Require(Cmd(c,
        "DELETE Goals WHERE Id=@p0 AND UserId=@p1 " +
        "AND Version=@p2", id, u.Id, version)
        .ExecuteNonQuery() == 1,
        "Цель изменена или недоступна. Обновите список.");
}''',
'test':(ROOT/'tests/GoalCalculationTests.cs').read_text(encoding='utf-8').strip(),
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
 'login':'// Изменение условий поиска вызывает метод Filter.\n// Результат отбора назначается таблице GoalsGrid.',
 'hash':'// Создание учётной записи и проверка пароля',
 'auth':'// Проверка токена и действующей учётной записи',
 'delete':'// Удаление только собственной и актуальной записи',
 'test':'// Отдельный запуск тестов свойств Goal.Percent и Goal.Status',
 'setup':'REM Команды выполняются из каталога проекта'
}
for key in codes:codes[key]=comments[key]+'\n'+codes[key]

def listing(key,caption):
 q=p(caption,'Подпись элемента');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.keep_with_next=True
 q=p(codes[key],'Листинг');q.paragraph_format.keep_together=False

tests=[
('1. Создание цели.\nИсходное состояние: подготовлена обычная учётная запись, список целей пуст.\n1) Нажать «Новая цель».\n2) Ввести «Отпуск» в поле названия.\n3) Указать категорию «Путешествия».\n4) Ввести сумму 1000,50 рубля.\n5) Выбрать срок через десять дней.\n6) Нажать кнопку сохранения.\n7) Найти созданную цель в списке и проверить её значения.', 'Цель «Отпуск» появляется в списке текущего пользователя. Категория, сумма и срок совпадают с введёнными. Начальные накопления равны 0 рублей, прогресс – 0 %.','Соответствует ожидаемому'),
('2. Взнос и прогресс.\nИсходное состояние: цель на 1000,50 рубля без взносов.\n1) Выделить цель в списке.\n2) Нажать «Накопления».\n3) Ввести сумму 500,25 рубля.\n4) Выбрать текущую дату.\n5) Ввести комментарий «Первый».\n6) Сохранить взнос.\n7) Проверить запись в журнале.\n8) Вернуться к списку целей и проверить сумму и процент.', 'В журнале появляется взнос 500,25 рубля с выбранной датой и комментарием. Накопления цели равны 500,25 рубля; прогресс составляет 50 %.','Соответствует ожидаемому'),
('3. Неверная сумма.\nИсходное состояние: существует цель, открыт журнал накоплений.\n1) Запомнить текущую сумму накоплений.\n2) Ввести сумму нового взноса минус 1 рубль.\n3) Выбрать текущую дату.\n4) Нажать кнопку сохранения.\n5) Прочитать сообщение об ошибке.\n6) Проверить журнал и сумму цели.', 'Сохранение отрицательного взноса отклоняется. Отображается сообщение об ошибке; новая запись не появляется, сумма накоплений не изменяется.','Соответствует ожидаемому'),
('4. Поиск, фильтрация и сортировка.\nИсходное состояние: гостевой режим, три демонстрационные цели.\n1) Ввести «НОУТБУК» в поле поиска.\n2) Проверить, что осталась одна цель «Новый ноутбук».\n3) Очистить поле поиска.\n4) Проверить возврат трёх строк.\n5) Выбрать статус «Достигнута».\n6) Проверить, что осталась одна строка.\n7) Проверить её статус и прогресс 100 %.\n8) Нажать «Сбросить».\n9) Проверить возврат трёх целей и значения «Все статусы».\n10) Выбрать «По сумме ↓».\n11) Проверить первую сумму 150000 рублей.\n12) Проверить следующие суммы: 90000 и 80000 рублей.\n13) Нажать «Сбросить».\n14) Проверить сортировку «По сроку ↑».', 'Поиск находит «Новый ноутбук» независимо от регистра. Фильтр оставляет одну достигнутую цель. После сброса видны все три цели. При сортировке по убыванию суммы расположены в порядке 150000, 90000, 80000 рублей. Повторный сброс восстанавливает сортировку по сроку.', 'Соответствует ожидаемому'),
('5. Удаление цели.\nИсходное состояние: одна цель «Отпуск» на 1000,50 рубля со взносом 500,25 рубля.\n1) Выделить цель «Отпуск».\n2) Нажать «Накопления».\n3) Проверить запись на 500,25 рубля в журнале.\n4) Закрыть журнал.\n5) Нажать «Удалить».\n6) Прочитать запрос подтверждения удаления.\n7) Подтвердить действие кнопкой «Да».\n8) Проверить отсутствие цели в списке.\n9) Проверить сумму целей и накоплений: 0 рублей.\n10) Нажать «Обновить».\n11) Проверить, что список остался пуст.\n12) Нажать «Сбросить».\n13) Проверить пустой список и число достигнутых целей: 0 из 0.', 'Удалённая цель не появляется после обновления и сброса условий. Список целей пуст. Общая сумма целей и накопления равны 0 рублей; число достигнутых целей равно 0 из 0.', 'Соответствует ожидаемому')]


def test_table():
 for chunk,limit in [(0,3),(3,5)]:
  cap='Таблица 1 – Набор функциональных тестов приложения' if chunk==0 else 'Продолжение таблицы 1'
  q=p('','Подпись элемента');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.keep_with_next=True;q.paragraph_format.space_after=Pt(14)
  if chunk==0:
   run=q.add_run('Таблица');spacing=OxmlElement('w:spacing');spacing.set(qn('w:val'),'40');run._r.get_or_add_rPr().append(spacing);q.add_run(cap[len('Таблица'):])
  else:q.add_run(cap).italic=True
  if chunk:q.paragraph_format.page_break_before=True
  t=doc.add_table(rows=1,cols=3);t.style='Table Grid';t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
  for col,width in zip(t.columns,[78,49,38]):col.width=Mm(width)
  for c,v in zip(t.rows[0].cells,['Действие','Ожидаемый результат','Фактический результат']):c.text=v
  for row in tests[chunk:limit]:
   for c,v in zip(t.add_row().cells,row):c.text=normalize_text(v)
  for i,row in enumerate(t.rows):
   row.height=Mm(8);row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
   if i==0:row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
   row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
   for c,width in zip(row.cells,[78,49,38]):
    c.width=Mm(width);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for q in c.paragraphs:
     q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.space_before=Pt(4);q.paragraph_format.space_after=Pt(4);q.paragraph_format.line_spacing=1
     q.alignment=WD_ALIGN_PARAGRAPH.CENTER if i==0 else WD_ALIGN_PARAGRAPH.LEFT
     for r in q.runs:r.font.name='Times New Roman';r.font.size=Pt(12);r.font.bold=i==0
  borders=OxmlElement('w:tblBorders')
  for side in ['top','left','bottom','right','insideH','insideV']:
   edge=OxmlElement('w:'+side);edge.set(qn('w:val'),'nil' if side=='bottom' and chunk==0 else 'single');edge.set(qn('w:sz'),'4');edge.set(qn('w:color'),'000000');borders.append(edge)
  t._tbl.tblPr.append(borders)
  if chunk==0:
   for c in t.rows[-1].cells:
    borders=OxmlElement('w:tcBorders');edge=OxmlElement('w:bottom');edge.set(qn('w:val'),'nil');borders.append(edge);c._tc.get_or_add_tcPr().append(borders)
 p()

source=(ROOT/'docs/Записка-исходный-текст.md').read_text(encoding='utf-8')
heads=[re.sub(r'^#+ ','',line) for line in source.splitlines() if line.startswith('#')]
items=[('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ',3)]+[(s,4) for s in heads]+[('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',30)]
tocfile=ROOT/'docs/Содержание.json'
if tocfile.exists():items=json.loads(tocfile.read_text(encoding='utf-8'))
title('СОДЕРЖАНИЕ')
for text,page in items:
 q=p(style='toc 2' if re.match(r'^\d\.\d',text) else 'toc 1');q.paragraph_format.first_line_indent=Mm(0);q.paragraph_format.line_spacing=1.5;q.paragraph_format.space_after=Pt(0);q.alignment=WD_ALIGN_PARAGRAPH.LEFT
 q.paragraph_format.tab_stops.add_tab_stop(Mm(165),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
 q.paragraph_format.left_indent=Mm(17.5 if re.match(r'^\d\.\d',text) else 12.5)
 q.add_run(text.capitalize() if text.isupper() else text);q.add_run('\t'+str(page))
title('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
p('В курсовом проекте применяются следующие сокращения и обозначения:')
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
 elif line.startswith('- '):
  flush()
  if doc.paragraphs and doc.paragraphs[-1].text.rstrip().endswith(':'):doc.paragraphs[-1].paragraph_format.keep_with_next=True
  p(line[2:],'Список маркированный')
 elif line.startswith('@figure '):flush();picture(*line[8:].split('|'))
 elif line.startswith('@listing '):flush();listing(*line[9:].split('|'))
 elif line=='@tests':flush();test_table()
 else:block.append(line)
flush()
title('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
refs=json.loads((ROOT/'docs/Источники.json').read_text(encoding='utf-8'))['references']
for i,ref in enumerate(refs,1):
 # Keep bibliographic initials and page units together; put long URLs on a new line.
 ref=re.sub(r'([А-ЯЁ]\.) ([А-ЯЁ]\.)',lambda m:m[1]+'\u00a0'+m[2],ref)
 ref=re.sub(r'(\d) с\.',lambda m:m[1]+'\u00a0с.',ref)
 ref=ref.replace('зарегистрир. пользователей','зарегистрированных пользователей')
 ref=ref.replace('Текст : электронный.','Текст\u00a0:\u00a0электронный.')
 ref=ref.replace('КУРС : ИНФРА-М','КУРС\u00a0:\u00a0ИНФРА-М')
 if i!=len(refs):ref=ref.replace('URL: ','URL:\n')
 p(f'{i}. {ref}')
doc.save(OUT)
print('Saved',OUT)
