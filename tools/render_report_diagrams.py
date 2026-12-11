"""Render editable report diagrams and matching PNG files."""
from pathlib import Path
from html import escape
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
W, H = 1500, 1319
im = Image.new('RGB', (W, H), 'white')
draw = ImageDraw.Draw(im)
svg = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">', '<rect width="100%" height="100%" fill="white"/>']

def rect(x, y, w, h, fill='white'):
    draw.rectangle((x, y, x+w, y+h), fill=fill, outline='black', width=3)
    svg.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{fill}" stroke="black" stroke-width="3"/>')

def line(points, dashed=False):
    if dashed:
        for (x1,y1),(x2,y2) in zip(points, points[1:]):
            length = abs(x2-x1)+abs(y2-y1)
            for pos in range(0, int(length), 15):
                end=min(pos+8,length)
                draw.line((x1+(x2-x1)*pos/length, y1+(y2-y1)*pos/length,
                           x1+(x2-x1)*end/length, y1+(y2-y1)*end/length), fill='black', width=3)
    else:
        draw.line(points, fill='black', width=3)
    dash=' stroke-dasharray="8 7"' if dashed else ''
    svg.append('<polyline points="'+' '.join(f'{x},{y}' for x,y in points)+f'" fill="none" stroke="black" stroke-width="3"{dash}/>')

def arrow(points):
    line(points, True)
    x,y=points[-1];px,py=points[-2]
    if x>px: head=[(x-15,y-8),(x,y),(x-15,y+8)]
    elif x<px: head=[(x+15,y-8),(x,y),(x+15,y+8)]
    elif y>py: head=[(x-8,y-15),(x,y),(x+8,y-15)]
    else: head=[(x-8,y+15),(x,y),(x+8,y+15)]
    line(head)

def text(x, y, value, size=32, bold=False, italic=False):
    file='timesbi.ttf' if bold and italic else 'timesbd.ttf' if bold else 'timesi.ttf' if italic else 'times.ttf'
    font=ImageFont.truetype('C:/Windows/Fonts/'+file,size)
    draw.text((x,y),value,font=font,fill='black',anchor='mm')
    svg.append(f'<text x="{x}" y="{y}" font-family="Times New Roman" font-size="{size}" font-weight="{"bold" if bold else "normal"}" font-style="{"italic" if italic else "normal"}" text-anchor="middle" dominant-baseline="central">{escape(value)}</text>')

def node(x,y,w,h):
    rect(x,y,w,h)
    line([(x,y),(x+18,y-18),(x+w+18,y-18),(x+w,y)])
    line([(x+w,y),(x+w+18,y-18),(x+w+18,y+h-18),(x+w,y+h)])

def component(x,y,w,h,filename,role=None):
    rect(x,y,w,h,'#f7f7f7')
    rect(x-14,y+38,28,22)
    rect(x-14,y+78,28,22)
    text(x+w/2,y+32,'«Компонент»',30,italic=True)
    text(x+w/2,y+76,filename,31)
    if role:text(x+w/2,y+121,role,32)

node(35,55,1410,1229)
text(750,105,'«Устройство»',35,italic=True)
text(750,160,'Рабочая станция: Windows 11 Pro',39,bold=True)
node(100,240,1290,620)
text(745,289,'«Среда выполнения»',33,italic=True)
text(745,345,'.NET Framework 4.7.2',37,bold=True)
component(150,430,430,170,'Sberegatel.exe','WPF-клиент')
component(900,430,430,170,'Sberegatel.Server.exe','WCF-служба')
component(500,700,500,120,'Sberegatel.Contracts.dll')
arrow([(580,515),(886,515)])
text(742,395,'TCP/IP (net.tcp)',31)
arrow([(365,600),(365,760),(486,760)])
arrow([(1115,600),(1115,760),(1000,760)])
text(745,659,'Общий контракт операций',31)
node(790,1010,600,230)
text(1090,1050,'«Среда выполнения»',31,italic=True)
text(1090,1092,'SQL Server 2022 Developer',34,bold=True)
component(850,1120,480,100,'Реляционная БД')
arrow([(1330,550),(1420,550),(1420,1170),(1330,1170)])
text(1185,918,'SQL-запросы',32)
text(1100,963,'Аутентификация Windows',30)
svg.append('</svg>')
(ROOT/'docs/diagrams/deployment.svg').write_text('\n'.join(svg),encoding='utf-8')
im.save(ROOT/'docs/images/deployment.png')

# Physical SQL Server model. Each field is required by 001_schema.sql.
W, H = 1500, 1350
im = Image.new('RGB', (W, H), 'white')
draw = ImageDraw.Draw(im)
svg = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">', '<rect width="100%" height="100%" fill="white"/>']

def entity(x,y,w,title,fields):
    row=76; head=78
    rect(x,y,w,head+row*len(fields))
    text(x+w/2,y+38,title,40,bold=True)
    line([(x,y+head),(x+w,y+head)])
    line([(x+72,y+head),(x+72,y+head+row*len(fields))])
    for i,(key,name,kind) in enumerate(fields):
        yy=y+head+i*row
        if i:line([(x,yy),(x+w,yy)])
        text(x+36,yy+38,key,26)
        text(x+72+(w-72)/2,yy+22,name,29,bold=True)
        text(x+72+(w-72)/2,yy+53,kind+' NOT NULL',28)

entity(35,45,650,'Users',[
    ('PK','Id','int'),('UQ','Login','nvarchar(40)'),
    ('','PasswordHash','varbinary(32)'),('','Salt','varbinary(16)'),
    ('','Role','nvarchar(20)'),('','Blocked','bit'),
    ('','CreatedAt','datetime2')])
entity(815,45,650,'Goals',[
    ('PK','Id','int'),('FK','UserId','int'),
    ('','Title','nvarchar(100)'),('','Category','nvarchar(40)'),
    ('','Target','decimal(14,2)'),('','Deadline','date'),
    ('','Version','bigint')])
entity(815,850,650,'Entries',[
    ('PK','Id','int'),('FK','GoalId','int'),
    ('','Amount','decimal(14,2)'),('','EntryDate','date'),
    ('','Note','nvarchar(200)')])
# Dashed non-identifying relationships, with one-to-zero-or-many ends.
line([(685,160),(750,160),(750,240),(815,240)],True)
line([(700,145),(700,175)]);line([(710,145),(710,175)])
draw.ellipse((765,230,785,250),fill='white',outline='black',width=3)
svg.append('<circle cx="775" cy="240" r="10" fill="white" stroke="black" stroke-width="3"/>')
line([(790,240),(815,224)]);line([(790,240),(815,256)])
line([(1140,655),(1140,850)],True)
line([(1125,675),(1155,675)]);line([(1125,685),(1155,685)])
draw.ellipse((1130,795,1150,815),fill='white',outline='black',width=3)
svg.append('<circle cx="1140" cy="805" r="10" fill="white" stroke="black" stroke-width="3"/>')
line([(1140,825),(1123,850)]);line([(1140,825),(1157,850)])
svg.append('</svg>')
(ROOT/'docs/diagrams/physical-db.svg').write_text('\n'.join(svg),encoding='utf-8')
im.save(ROOT/'docs/images/physical-db.png')
