"""Render one BK candidate locally. All persistent output goes to a new QA directory."""
import argparse
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from bk import rendered, Document

def inspect(pdf,output,word):
    import pdfplumber
    with pdfplumber.open(pdf) as doc:
        count=len(doc.pages)
        if count<2:raise ValueError('预览应包含封面和正文')
        missing=[]
        for n,p in enumerate(doc.pages,1):
            p.to_image(resolution=125).save(output/f'page-{n:03d}.png')
            if not any(c['text'].strip() for c in p.chars):missing.append(n)
    print('临时预览目录',output)
    print(f'物理页 {count}，应有正文 {count-1} 页，末页应为第 {count-1} 页 共 {count-1} 页')
    if word.suffix.lower()=='.docx':
        d=Document(word)
        cache=d.sections[-1].footer._element.xpath('.//w:t/text()')
        if len(cache)>=2 and cache[-2]!=str(count-1):
            print(f'请核对总页数缓存，必要时用 --pages {count-1} 重建并重新预览')
    if missing:
        raise SystemExit(f'物理页 {missing} 无可提取文字。已输出逐页图片，页码待人工复核。请逐页查看 PNG，不能据此认定空白或通过。')
    rendered(pdf)

def run():
    parser=argparse.ArgumentParser()
    parser.add_argument('word',type=Path)
    parser.add_argument('scratch',type=Path)
    parser.add_argument('--soffice',help='full path to LibreOffice executable')
    parser.add_argument('--pdf',type=Path,help='同一候选文件在 WPS 或 Word 本地导出的整份 PDF，无需 LibreOffice')
    args=parser.parse_args()
    if not args.word.is_file() or args.word.suffix.lower() not in ['.docx','.dotx']:
        raise SystemExit('请指定存在的本地 DOCX 或 DOTX')
    output=args.scratch.resolve()
    if args.pdf:
        if not args.pdf.is_file() or args.pdf.suffix.lower()!='.pdf':
            raise SystemExit('请指定同一稿件的本地 PDF')
        output.mkdir(parents=True,exist_ok=False)
        return inspect(args.pdf,output,args.word)
    paths=[args.soffice,shutil.which('soffice'),shutil.which('libreoffice'),
           '/Applications/LibreOffice.app/Contents/MacOS/soffice']
    for key in ['ProgramFiles','ProgramFiles(x86)']:
        if os.environ.get(key):paths.append(Path(os.environ[key])/'LibreOffice/program/soffice.exe')
    app=next((str(p) for p in paths if p and Path(p).is_file()),None)
    if not app:raise SystemExit('请用 WPS 文字打开候选文件，打印预览或本地导出全部页面，再加 --pdf "本地预览.pdf" 运行。无需安装 Office 或 LibreOffice。')
    output.mkdir(parents=True,exist_ok=False)
    with tempfile.TemporaryDirectory() as tmp:
        profile=Path(tmp).resolve()/'office'
        fonts=profile/'user/fonts'
        fonts.mkdir(parents=True)
        for name in ['STHeiti Medium.ttc','STHeiti Light.ttc']:
            f=Path('/System/Library/Fonts')/name
            if f.is_file():shutil.copyfile(f,fonts/name)
        subprocess.run([app,'-env:UserInstallation='+profile.as_uri(),'--headless','--convert-to','pdf',
                        '--outdir',str(output),str(args.word.resolve())],check=True,timeout=120)
    pdf=output/(args.word.stem+'.pdf')
    if not pdf.is_file():raise SystemExit('未生成预览，检查本机办公软件或使用 Word/WPS。')
    inspect(pdf,output,args.word)

if __name__=='__main__':
    try:run()
    except (ValueError,OSError,ImportError,subprocess.SubprocessError) as e:
        raise SystemExit(str(e))
