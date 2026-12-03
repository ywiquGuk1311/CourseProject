from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import hashlib,json
root=Path(__file__).resolve().parents[1];out=root/'output';out.mkdir(exist_ok=True)
build=['build/Sberegatel.exe','build/Sberegatel.Server.exe','build/Sberegatel.Contracts.dll','build/MainWindow.xaml']
base=[name for name in ['Start.cmd','Start.ps1','README.md','НАЧНИ ЗДЕСЬ.txt','Сберегатель.exe'] if (root/name).exists()]
with ZipFile(out/'Сберегатель — приложение.zip','w',ZIP_DEFLATED) as z:
 for name in ['Сберегатель.exe','README.md']:z.write(root/name,name)
files=[]
for name in ['src','database','tests','tools','docs']:
 for p in (root/name).rglob('*'):
  if p.is_file() and not any(part in ['obj','bin','qa','__pycache__'] for part in p.relative_to(root).parts) and p.name!='dotnet-install.ps1' and not p.name.startswith('~$'):files.append(p)
for name in build+base+['Prepare.ps1','Запустить.ps1','CourseProject.sln','.gitignore']:
 p=root/name
 if p not in files:files.append(p)
bundle=out/'CourseProject.bundle'
if bundle.exists():files.append(bundle)
with ZipFile(out/'Сберегатель — полный комплект.zip','w',ZIP_DEFLATED) as z:
 for p in files:
  rel='CourseProject.bundle' if p==bundle else p.relative_to(root).as_posix()
  z.write(p,'CourseProject/'+rel)
with ZipFile(out/'Сберегатель — полный комплект.zip') as z:
 assert z.testzip() is None
 for needed in ['docs/Сберегатель — пояснительная записка.docx','docs/Сберегатель — пояснительная записка.pdf','database/001_schema.sql','build/Sberegatel.exe']:
  assert 'CourseProject/'+needed in z.namelist(),needed
manifest={p.name:{'bytes':p.stat().st_size,'sha256':hashlib.sha256(p.read_bytes()).hexdigest()} for p in out.glob('*.zip')}
(out/'manifest.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(manifest,ensure_ascii=False,indent=2))
