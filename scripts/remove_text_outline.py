#!/usr/bin/env python3
"""Create a comparison copy. Only remove explicit, opaque, matching RGB text strokes."""
import argparse
from collections import Counter
from pathlib import Path
import posixpath
import re
from xml.etree import ElementTree as ET
from xml.parsers import expat
from zipfile import ZipFile

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PROPS = {A + n for n in ('rPr', 'defRPr', 'endParaRPr')}

def parse(data):
    if b'<!DOCTYPE' in data.upper() or b'\x00' in data:
        raise ValueError('仅支持无 DTD 的 UTF-8 XML')
    return ET.fromstring(data)

def ordered_parts(z):
    rels = parse(z.read('ppt/_rels/presentation.xml.rels'))
    links = {r.get('Id'):r.get('Target') for r in rels
             if r.get('Type','').endswith('/slide') and r.get('TargetMode') != 'External'}
    pres = parse(z.read('ppt/presentation.xml'))
    names = [posixpath.normpath(posixpath.join('ppt',links[s.get(R+'id')])).lstrip('/')
             for s in pres.findall(P+'sldIdLst/'+P+'sldId')]
    if not names or len(names)!=len(set(names)) or any(not re.fullmatch(r'ppt/slides/[^/]+\.xml', n) for n in names):
        raise ValueError('无法确认幻灯片顺序')
    return names

def rgb(node):
    fill = node.find(A+'solidFill')
    if fill is None or len(fill)!=1 or fill[0].tag!=A+'srgbClr' or len(fill[0]):
        return None
    value=fill[0].get('val','')
    return value.upper() if re.fullmatch(r'[A-Fa-f0-9]{6}',value) else None

def change_xml(data):
    tree = parse(data)
    # Build byte offsets using an XML parser, so all other bytes survive unchanged.
    parser = expat.ParserCreate(namespace_separator='|')
    indexes = []
    def opened(tag, attrs):
        indexes.append(parser.CurrentByteIndex)
    parser.StartElementHandler=opened
    parser.Parse(data,True)
    nodes=list(tree.iter())
    if len(indexes)!=len(nodes):
        raise ValueError('无法对齐 XML 位置')
    offsets=dict(zip(nodes,indexes))
    changes=[]
    counts=Counter()
    for props in nodes:
        if props.tag not in PROPS:
            continue
        line=props.find(A+'ln')
        if line is None or int(line.get('w','0'))<=0 or line.find(A+'noFill') is not None:
            continue
        if not rgb(line) or rgb(line)!=rgb(props):
            continue
        start=offsets[line]
        tag=re.match(br'<([\w.:-]+)(?=[\s>])',data[start:]).group(1)
        finish=re.search(br'</'+re.escape(tag)+br'\s*>',data[start:])
        if not finish: raise ValueError('无法定位文字轮廓')
        end=start+finish.end()
        prefix=tag[:-2]
        replacement=b'<'+tag+b' w="0"><'+prefix+b'noFill/></'+tag+b'>'
        changes.append((start,end,replacement))
        counts['run' if props.tag==A+'rPr' else 'default']+=1
        tail=line.tail
        line.clear()
        line.tail=tail
        line.set('w','0')
        ET.SubElement(line,A+'noFill')
    for start,end,replacement in reversed(changes):
        data=data[:start]+replacement+data[end:]
    # Compare every parsed node to a tree with only the permitted edit.
    if ET.tostring(tree)!=ET.tostring(parse(data)):
        raise ValueError('发现预期以外的 XML 变更，已停止')
    return data,counts

def process(source, output, pages):
    if source.suffix.lower()!='.pptx' or output.suffix.lower()!='.pptx':
        raise ValueError('输入和输出均需为 .pptx')
    if source.resolve()==output.resolve() or output.exists():
        raise ValueError('请提供新的输出路径，原文件和已有副本均不会被覆盖')
    with ZipFile(source) as z:
        if len(z.namelist())!=len(set(z.namelist())) or any(n.lower().startswith('_xmlsignatures/') for n in z.namelist()):
            raise ValueError('不处理有重复条目或带数字签名的文件')
        names=ordered_parts(z)
        if any(p<1 or p>len(names) for p in pages):
            raise ValueError('页码超出范围')
        changed={}
        for number in sorted(pages):
            name=names[number-1]
            result,counts=change_xml(z.read(name))
            print(f"第 {number} 页　文字 {counts['run']} 段　默认或段末样式 {counts['default']} 处")
            if counts: changed[name]=result
        if not changed:
            print('未发现可安全移除的同色文字描边，未生成新文件。')
            return
        with ZipFile(output,'x') as out:
            out.comment=z.comment
            for info in z.infolist():
                part=info.filename
                out.writestr(info, changed[part] if part in changed else z.read(part))
    with ZipFile(source) as orig, ZipFile(output) as new:
        if new.testzip() or new.namelist()!=orig.namelist():
            raise ValueError('压缩包完整性校验失败')
        for n in new.namelist():
            if new.read(n)!=(changed[n] if n in changed else orig.read(n)):
                raise ValueError('组件校验失败 '+n)
    print('已生成对照副本',output)

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    p.add_argument('output',type=Path)
    p.add_argument('--slides',required=True,help='确认需去除同色文字轮廓的页码，从 1 开始，逗号分隔')
    opt=p.parse_args()
    process(opt.source,opt.output,{int(v) for v in opt.slides.split(',')})
if __name__=='__main__':
    try: main()
    except Exception as exc: raise SystemExit(str(exc))
