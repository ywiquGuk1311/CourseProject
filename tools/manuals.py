from pathlib import Path
import html,base64,re
root=Path(__file__).resolve().parents[1];docs=root/'docs'
source=(docs/'Записка-исходный-текст.md').read_text('utf-8-sig')
style='body{max-width:980px;margin:40px auto;padding:0 24px;font:18px/1.6 Segoe UI,Arial;color:#193e2f}h1,h2{line-height:1.2}img{width:100%;border:1px solid #ccc;margin:20px 0}code{background:#edf4ef;padding:2px 6px}p{margin:1em 0}@media print{body{font-size:12pt}img{max-height:180mm;object-fit:contain}}'
for name,title,start,end in [('Руководство пользователя','Сберегатель — руководство пользователя','## 5.2','\n# ЗАКЛЮЧЕНИЕ'),('Инструкция по развертыванию','Сберегатель — установка и развертывание','## 5.1','\n## 5.2')]:
 text=source.split(start,1)[1].split(end,1)[0].split('\n',1)[1]
 body=''.join('<p>'+html.escape(p.strip())+'</p>' for p in text.strip().split('\n\n'))
 if start=='## 5.1':body+='<pre>powershell -File tools/build.ps1\nsqlcmd -S localhost -E -C -b -i database/001_schema.sql\npowershell -File tools/seed.ps1\npowershell -File Запустить.ps1</pre>'
 else:
  for file,label in [('guest.png','Гостевой режим'),('demo.png','Пользователь'),('admin.png','Администратор')]:
   data=base64.b64encode((docs/'images'/file).read_bytes()).decode();body+=f'<h2>{label}</h2><img alt="{label}" src="data:image/png;base64,{data}">'
 (docs/(name+'.html')).write_text(f'<!doctype html><html lang="ru"><meta charset="utf-8"><title>{title}</title><style>{style}</style><h1>{title}</h1>{body}</html>',encoding='utf-8')
print('Manuals created')
