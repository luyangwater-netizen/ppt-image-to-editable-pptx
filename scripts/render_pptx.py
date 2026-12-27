#!/usr/bin/env python3
"""Render an exported PDF or create a fresh LibreOffice preview. Does not assess fidelity."""
import argparse
import math
import shutil
import subprocess
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from PIL import Image

def parse_args():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('pptx',type=Path)
    p.add_argument('--from-pdf',type=Path,help='由目标演示软件从同一 PPTX 新导出的 PDF')
    p.add_argument('--out-dir',type=Path,default=Path('rendered'))
    p.add_argument('--contact-sheet',type=Path)
    p.add_argument('--dpi-scale',type=float,default=1.5)
    p.add_argument('--width',type=int,help='以原图像素宽度等比渲染')
    args=p.parse_args()
    if args.dpi_scale<=0 or (args.width is not None and args.width<=0):
        p.error('缩放系数和宽度须为正值')
    return args

def get_pdf(args,folder):
    if args.from_pdf:
        pdf=args.from_pdf.resolve()
        if not pdf.is_file() or pdf.stat().st_size==0:
            raise SystemExit('未找到目标应用导出的有效 PDF')
        if pdf.stat().st_mtime+2<args.pptx.stat().st_mtime:
            raise SystemExit('PDF 比 PPTX 旧，请从最终版本重新导出')
        return pdf
    program=shutil.which('soffice') or shutil.which('libreoffice')
    if not program:
        raise SystemExit('未发现 LibreOffice，可使用 --from-pdf 指定 PowerPoint 导出文件')
    profile=(folder/'profile').as_uri()
    run=subprocess.run([program,'-env:UserInstallation='+profile,'--headless','--convert-to','pdf',
                        '--outdir',str(folder),str(args.pptx.resolve())],capture_output=True,text=True,timeout=240)
    pdf=folder/(args.pptx.stem+'.pdf')
    if run.returncode!=0 or not pdf.is_file() or pdf.stat().st_size==0:
        raise SystemExit(f'LibreOffice 导出失败 {run.stdout} {run.stderr}')
    print('辅助预览由 LibreOffice 生成，请先核对字体与缺字。')
    return pdf

def pages(pdf,count,args):
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            fitz=None
    if fitz is not None:
        with fitz.open(pdf) as doc:
            if len(doc)!=count: raise SystemExit('PDF 与 PPTX 页数不同')
            for page in doc:
                scale=args.width/page.rect.width if args.width else args.dpi_scale
                pix=page.get_pixmap(matrix=fitz.Matrix(scale,scale),alpha=False,colorspace=fitz.csRGB)
                yield Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
    else:
        try: import pypdfium2 as pdfium
        except ImportError: raise SystemExit('需要 PyMuPDF 或 pypdfium2')
        doc=pdfium.PdfDocument(str(pdf))
        try:
            if len(doc)!=count: raise SystemExit('PDF 与 PPTX 页数不同')
            for page in doc:
                scale=args.width/page.get_width() if args.width else args.dpi_scale
                bitmap=page.render(scale=scale)
                image=bitmap.to_pil().convert('RGB').copy()
                bitmap.close()
                page.close()
                yield image
        finally:
            doc.close()

def main():
    args=parse_args()
    with ZipFile(args.pptx) as z:
        root=ET.fromstring(z.read('ppt/presentation.xml'))
        count=len(root.findall('./{*}sldIdLst/{*}sldId'))
        size=root.find('{*}sldSz')
        ratio=float(size.get('cx'))/float(size.get('cy')) if size is not None else None
    if not count: raise SystemExit('PPTX 中没有可渲染的页面')
    out=args.out_dir.resolve()
    out.mkdir(parents=True,exist_ok=True)
    contact=(args.contact_sheet or out/'contact_sheet.png').resolve()
    if contact.suffix.lower() not in ('.png','.jpg','.jpeg'):
        raise SystemExit('预览总图请使用 PNG 或 JPEG 格式')
    cols=min(count,2)
    sheet=Image.new('RGB',(820*cols,480*math.ceil(count/cols)),(238,242,248))
    with tempfile.TemporaryDirectory(dir=out) as temp:
        folder=Path(temp)
        pdf=get_pdf(args,folder)
        for i,img in enumerate(pages(pdf,count,args),1):
            if ratio and abs(img.width/img.height/ratio-1)>0.01:
                raise SystemExit('页面比例与 PPTX 不符，请核对所用 PDF')
            if args.width and img.width!=args.width:
                img=img.resize((args.width,round(img.height*args.width/img.width)),Image.Resampling.LANCZOS)
            img.save(folder/f'slide_{i:02d}.png')
            img.thumbnail((800,450),Image.Resampling.LANCZOS)
            sheet.paste(img,(((i-1)%cols)*820+(820-img.width)//2,((i-1)//cols)*480+(480-img.height)//2))
        if not args.from_pdf:
            dest=out/pdf.name
            if dest.exists():
                raise SystemExit('输出目录已有同名 PDF，请选择新的输出目录')
            shutil.copyfile(pdf,dest)
            pdf=dest
        for i in range(1,count+1):
            name=f'slide_{i:02d}.png'
            (folder/name).replace(out/name)
        contact.parent.mkdir(parents=True,exist_ok=True)
        sheet.save(contact)
        print(f'PDF  {pdf}\n页数  {count}\n预览  {contact}')
if __name__=='__main__':
    main()
