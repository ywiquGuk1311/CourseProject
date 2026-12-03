import fs from 'node:fs/promises';
import path from 'node:path';
import {pathToFileURL} from 'node:url';

const root=process.cwd();
const runtime='C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies';
const skill='C:/Users/1311/.codex/plugins/cache/openai-primary-runtime/presentations/26.1123.11515/skills/presentations';
const {Presentation,PresentationFile}=await import(pathToFileURL(runtime+'/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs'));
const {finalizePresentation}=await import(pathToFileURL(skill+'/container_tools/artifact_tool_utils.mjs'));
const qa=path.join(root,'docs/qa/presentation');
await fs.mkdir(qa,{recursive:true});
await fs.mkdir(path.join(root,'docs/Защита'),{recursive:true});
const p=Presentation.create({slideSize:{width:1280,height:720}});
const green='#145C48', ink='#193A31', muted='#557067', bg='#F3F8F5';
function text(s,str,x,y,w,h,size=30,bold=false,color=ink,align='left'){
 const sh=s.shapes.add({geometry:'textbox',position:{left:x,top:y,width:w,height:h},fill:'none',line:{fill:'none',width:0}});
 sh.text=str;sh.text.style={fontFamily:'Arial',fontSize:size,bold,color,alignment:align,verticalAlignment:'top',insets:0,autoFit:'none',wrap:'square'};
 return sh;
}
function slide(title,num){const s=p.slides.add();s.background.fill=bg;text(s,title,64,46,1152,80,44,true,green);text(s,`${num} / 9`,1116,668,100,26,20,false,muted,'right');return s;}
function note(s,body){s.speakerNotes.text=body+'\n\nИсточник: пояснительная записка проекта «Сберегатель», исходный код src, протоколы tests. Структура: 0202 ЛР №12.pdf, п. 5.';}
async function img(s,name,x,y,w,h){const b=await fs.readFile(path.join(root,'docs/images',name));s.images.add({blob:b.buffer.slice(b.byteOffset,b.byteOffset+b.byteLength),contentType:'image/png',alt:'Снимок реального приложения «Сберегатель»',fit:'contain',position:{left:x,top:y,width:w,height:h}});}
function cover(){const s=p.slides.add();s.background.fill=bg;
text(s,'ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ БЮДЖЕТНОЕ ОБРАЗОВАТЕЛЬНОЕ\nУЧРЕЖДЕНИЕ ВЫСШЕГО ОБРАЗОВАНИЯ\n«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ\nТЕЛЕКОММУНИКАЦИЙ ИМ. ПРОФ. М.А. БОНЧ-БРУЕВИЧА»\n(СПбГУТ)',90,26,1100,145,22,false,ink,'center');
text(s,'АРХАНГЕЛЬСКИЙ КОЛЛЕДЖ ТЕЛЕКОММУНИКАЦИЙ\nИМ. Б.Л. РОЗИНГА (ФИЛИАЛ) СПбГУТ\n(АКТ (ф) СПбГУТ)',90,182,1100,96,23,true,green,'center');
text(s,'Курсовой проект',90,302,1100,50,32,false,muted,'center');
text(s,'Разработка трекера с финансовыми\nцелями «Сберегатель»',64,363,1152,125,48,true,green,'center');
text(s,'Студент группы ИСПП-31: Сивков Александр Кириллович\nРуководитель: Маломан Юлия Сергеевна',160,548,1000,76,26,false,ink,'left');
text(s,'Архангельск, 2026',90,661,1100,32,24,false,muted,'center');return s;}
let s=cover();note(s,'Здравствуйте! Представляю курсовой проект «Разработка трекера с финансовыми целями “Сберегатель”». Группа и год взяты из индивидуального задания 2026 года. ИСПП-11 и 2024 в ЛР являются образцом оформления.');
s=slide('Актуальность',2);
text(s,'Учёт накоплений\nпо отдельным целям',64,158,500,110,38,true);
text(s,'При ручном учёте приходится\nсамостоятельно пересчитывать\nостаток и прогресс.',64,310,485,140,31);
text(s,'Трекер связывает цель, срок\nи историю взносов в одном месте.',64,501,485,95,31,false,green);
await img(s,'guest.png',578,165,638,440);
note(s,'Проект автоматизирует постановку личных финансовых целей и учёт накоплений. Пользователь видит сумму, срок и прогресс, а история взносов помогает проверить расчёт. На экране показан гостевой режим с демонстрационными данными.');
s=slide('Целевая аудитория',3);
text(s,'Частные пользователи',64,163,1080,62,38,true);
text(s,'Люди, которые копят на покупки, поездки\nили финансовый резерв.',64,248,1120,100,34);
text(s,'Пользователь ведёт свои цели и взносы.\nГость знакомится с приложением на примерах.',64,400,1120,100,32);
text(s,'Администратор управляет доступом к системе,\nличные накопления доступны их владельцу.',64,550,1120,90,30,false,green);
note(s,'Система рассчитана на частных пользователей, которым нужен учёт накоплений по нескольким целям. Она не привязана к профессии или месту работы. Для знакомства предусмотрен гость, а для управления доступом отдельная роль администратора.');
s=slide('Цель',4);
text(s,'Разработать клиент-серверную\nмногопользовательскую систему\n«Сберегатель»',64,164,1152,180,48,true,green);
text(s,'Постановка финансовых целей со сроками\nи плановыми суммами, учёт накоплений\nи отслеживание прогресса достижения.',64,418,1120,165,35);
note(s,'Цель соответствует индивидуальному заданию: создать клиент-серверную многопользовательскую информационную систему. Пользователь задаёт финансовую цель, плановую сумму и срок, записывает взносы и отслеживает результат.');
s=slide('Задачи',5);
const tasks=['Проанализировать требования и роли доступа','Спроектировать интерфейс, архитектуру и базу данных','Разработать WPF-клиент и серверную логику','Проверить расчёты, формы и разграничение доступа','Подготовить EXE, документацию и инструкции'];
tasks.forEach((v,i)=>{text(s,String(i+1).padStart(2,'0'),64,158+i*91,62,55,32,true,green);text(s,v,154,158+i*91,1062,67,31);});
note(s,'Работа включает анализ требований, проектирование трёх связанных таблиц и разделения компонентов. После реализации нужно проверить операции с целями и взносами, доступ по ролям и запуск готового EXE. Последний этап — документация и инструкции.');
s=slide('Средства разработки',6);
const tools=[['C# и XAML','Логика приложения и разметка интерфейса'],['WPF / .NET Framework 4.7.2','Настольный клиент Windows'],['WCF / ADO.NET','Обмен клиента с сервером и SQL-запросы'],['Microsoft SQL Server 2022','Хранение пользователей, целей и взносов'],['Visual Studio Build Tools / Roslyn','Компиляция C# и сборка EXE'],['PowerShell / Git / GitHub','Сценарии подготовки, тесты и история проекта']];
tools.forEach(([a,b],i)=>{text(s,a,64,151+i*80,558,47,29,true,green);text(s,b,652,151+i*80,564,62,27);});
note(s,'Клиент использует WPF и XAML, бизнес-логика написана на C#. WCF обеспечивает вызовы серверных методов, ADO.NET работает с SQL Server. Сборку выполняют Visual Studio Build Tools и Roslyn, служебные сценарии написаны на PowerShell. Исходники и тесты хранятся в GitHub. Дополнительные NuGet-пакеты не используются.');
s=slide('Архитектура системы',7);
text(s,'UML: диаграмма компонентов',64,133,1152,50,28,false,muted);
function component(x,name,detail){const q=s.shapes.add({geometry:'rect',position:{left:x,top:263,width:320,height:190},fill:'#FFFFFF',line:{fill:green,width:2}});text(s,'«component»',x+16,278,288,30,22,false,muted,'center');text(s,name,x+16,324,288,52,32,true,green,'center');text(s,detail,x+16,388,288,54,23,false,ink,'center');return q;}
const a=component(64,'WPF-клиент','Интерфейс и ввод данных');
const b=component(480,'WCF-сервер','Права и бизнес-логика');
const c=component(896,'SQL Server','Users, Goals, Entries');
s.shapes.connect(a,b,{kind:'straight',fromSide:'right',toSide:'left',line:{fill:green,width:2},tail:{type:'arrow'}});
s.shapes.connect(b,c,{kind:'straight',fromSide:'right',toSide:'left',line:{fill:green,width:2},tail:{type:'arrow'}});
text(s,'net.tcp',375,219,120,34,22,false,muted,'center');text(s,'ADO.NET',788,219,120,34,22,false,muted,'center');
text(s,'Клиент обращается к серверу. Сервер проверяет права\nи выполняет операции с базой данных.',64,521,1152,100,32);
note(s,'Диаграмма показывает три компонента и зависимости между ними. WPF-клиент вызывает WCF-сервер по net.tcp. Сервер использует ADO.NET для SQL Server. Клиент не содержит строку подключения к базе. Сервер проверяет роль и принадлежность записей при каждой операции. Компоненты могут работать на одном подготовленном компьютере.');
s=slide('Преимущества и особенности разработки',8);
text(s,'Прогресс пересчитывается\nпо сохранённым взносам',64,160,490,100,34,true,green);
text(s,'История накоплений\nс исправлением записей',64,306,490,95,31);
text(s,'Совместные фильтры\nи выгрузка в CSV',64,441,490,95,31);
text(s,'Проверка прав на сервере',64,577,510,50,29,true,green);
await img(s,'demo.png',576,163,640,440);
note(s,'Особенности проекта — расчёт прогресса по журналу взносов, фильтры и экспорт текущей выборки. Проверка доступа выполняется сервером. В процессе разработки решена задача асинхронных обращений: значения полей WPF считываются в UI-потоке до фонового запроса. Для запуска подготовлен единый EXE, который извлекает компоненты и запускает сервер. SQL Server и база устанавливаются отдельно.');
s=slide('Заключение',9);
text(s,'Цель курсового проекта достигнута',64,158,1152,70,43,true,green);
text(s,'Приложение позволяет вести финансовые цели,\nзаписывать накопления и отслеживать прогресс.',64,278,1152,108,34);
text(s,'31',64,438,275,80,64,true,green);text(s,'интеграционная\nпроверка',64,525,320,85,27);
text(s,'11',475,438,275,80,64,true,green);text(s,'проверок\nпредставления',475,525,320,85,27);
text(s,'17',886,438,275,80,64,true,green);text(s,'проверок\nдиалогов',886,525,320,85,27);
note(s,'Основные сценарии работают в проверенной локальной конфигурации с SQL Server. Протоколы фиксируют 31 интеграционную проверку, 11 проверок представления и 17 проверок диалогов. Подготовлены EXE, исходный код, SQL-схема и пояснительная записка. Далее демонстрация работы приложения.');
s=cover();note(s,'Спасибо за внимание! Готов ответить на ваши вопросы. Этот слайд повторяет титульный и по заданию не входит в общее число при нумерации.');
for(let i=0;i<p.slides.items.length;i++){
 const blob=await p.export({slide:p.slides.items[i],format:'png',scale:1});
 await fs.writeFile(path.join(qa,`slide-${i+1}.png`),new Uint8Array(await blob.arrayBuffer()));
}
const candidate=path.join(qa,'candidate.pptx');
await (await PresentationFile.exportPptx(p)).save(candidate);
// Transitions are added to OOXML by finish_presentation.py before finalization.
console.log('Rendered 10 slides and exported '+candidate);
