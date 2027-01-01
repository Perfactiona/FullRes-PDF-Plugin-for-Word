"""FullRes PDF Plugin for Word. Restore verified original RGB rasters after Word pagination."""
import os, base64, hashlib, io, json, sys, zipfile, zlib
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as xml
from PIL import Image, ImageStat, ImageChops, ImageCms
from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject as N, NumberObject as Num

P = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
work = Path.cwd()
MAX_PIXELS = 85000000

def tr(en, zh):
    return zh if os.environ.get('FULLRES_LANG') == 'zh-CN' else en

def require(ok, message):
    if not ok:
        raise ValueError(message)

def status(pct, msg):
    print(str(pct) + "|" + msg, flush=True)

def digest(data):
    return hashlib.sha256(data).digest()

def original_parts():
    if (work/'snapshot.docx').exists():
        with zipfile.ZipFile(work/'snapshot.docx') as doc:
            for name in doc.namelist():
                if name.startswith('word/media/') and name.lower().endswith(('.png','.jpg','.jpeg','.bmp','.tiff','.tif')):
                    yield doc.read(name)
    else:
        with (work/'active.xml').open('rb') as stream:
            for _,element in xml.iterparse(stream, events=('end',)):
                if element.tag == P+'part':
                    name = element.get(P+'name','')
                    if name.startswith('/word/media/') and name.lower().endswith(('.png','.jpg','.jpeg','.bmp','.tiff','.tif')):
                        raw = element.findtext(P+'binaryData')
                        if raw:
                            yield base64.b64decode(raw)
                    element.clear()

def thumb(im):
    return im.resize((160,160),Image.Resampling.LANCZOS,reducing_gap=2.)

def ordinary_srgb(raw):
    if not raw:
        return True
    if len(raw) > 4 * 1024 * 1024:
        return False
    try:
        profile = ImageCms.ImageCmsProfile(io.BytesIO(raw))
        description = ImageCms.getProfileDescription(profile).lower().replace(' ', '')
        return profile.profile.xcolor_space.strip() == 'RGB' and description.startswith('srgb')
    except (OSError, ValueError, TypeError, ImageCms.PyCMSError):
        return False


def sample(original):
    with Image.open(io.BytesIO(original)) as im:
        require(im.width*im.height <= MAX_PIXELS, tr('Image exceeds the processing limit', '图片超过安全处理尺寸'))
        require(im.mode in ('L','RGB','RGBA','P') and ordinary_srgb(im.info.get('icc_profile'))
                and getattr(im,'n_frames',1)==1, tr('Unsupported colour profile or multiple frames', '特殊颜色配置或多帧图片'))
        if im.mode in ('P','RGBA') or 'transparency' in im.info:
            rgba=im.convert('RGBA')
            require(rgba.getchannel('A').getextrema()==(255,255), tr('Transparent image', '透明图'))
        if im.getexif().get(274,1) not in [1,None]:
            raise ValueError(tr('EXIF rotation', '旋转的 EXIF 图片'))
        return im.convert('RGB')

def originals():
    seen=set()
    out=[]
    for raw in original_parts():
        marker=digest(raw)
        if marker in seen: continue
        seen.add(marker)
        try:
            rgb=sample(raw)
            out.append((rgb.size,thumb(rgb),raw))
            rgb.close()
        except (OSError,ValueError,Image.DecompressionBombError,SyntaxError):
            continue
    return out

def objects(root):
    visited=set()
    def walk(res,p):
        objects=res.get('/XObject')
        if not objects:return
        for ref in objects.get_object().values():
            item=ref.get_object()
            if id(item) in visited: continue
            visited.add(id(item))
            if item.get('/Subtype')=='/Form' and '/Resources' in item:
                yield from walk(item['/Resources'],p)
            elif item.get('/Subtype')=='/Image':
                yield p,item
    for page_no,page in enumerate(root.pages,1):
        if '/Resources' in page:
            yield from walk(page['/Resources'],page_no)

def pdf_rgb_space(obj):
    """Accept Quartz ICC RGB streams without discarding their colour space."""
    if '/ColorSpace' not in obj:
        return False
    space = obj['/ColorSpace']
    if space == '/DeviceRGB':
        return True
    if not isinstance(space, (list, tuple)) or len(space) != 2 or space[0] != '/ICCBased':
        return False
    profile = space[1].get_object()
    if not hasattr(profile, 'get_data') or profile.get('/N') != 3:
        return False
    if '/Range' in profile and list(profile['/Range']) != [0, 1, 0, 1, 0, 1]:
        return False
    raw = profile.get_data()
    if not (128 <= len(raw) <= 4 * 1024 * 1024 and raw[16:20] == b'RGB ' and raw[36:40] == b'acsp'):
        return False
    try:
        parsed = ImageCms.ImageCmsProfile(io.BytesIO(raw))
        return parsed.profile.xcolor_space.strip() == 'RGB'
    except (OSError, ValueError, TypeError, ImageCms.PyCMSError):
        return False


def rgb_from_pdf(obj):
    sw,sh=int(obj['/Width']),int(obj['/Height'])
    if not (sw>0 and sh>0 and sw*sh<=MAX_PIXELS and pdf_rgb_space(obj)
            and obj.get('/BitsPerComponent')==8
            and not any(k in obj for k in ('/SMask','/Mask','/ImageMask','/Decode','/Alternates'))):
        return None
    encoding = obj.get('/Filter')
    if isinstance(encoding, list) and len(encoding) == 1:
        encoding = encoding[0]
    if encoding == '/DCTDecode':
        img=Image.open(io.BytesIO(obj.get_data()))
        return img.convert('RGB') if img.size==(sw,sh) else None
    if encoding == '/FlateDecode':
        data=obj.get_data()
        if len(data)==3*sw*sh:
            return Image.frombytes('RGB',(sw,sh),data)
    return None

def choose(obj,sources):
    try:
        pdfim=rgb_from_pdf(obj)
    except (OSError,ValueError,Image.DecompressionBombError,KeyError):
        pdfim=None
    if pdfim is None: return None,tr('Unsupported encoding or transparency', '特殊编码或透明图')
    w,h=pdfim.size
    target=thumb(pdfim)
    scores=[]
    for index,((iw,ih),token,raw) in enumerate(sources):
        if iw < w-1 or ih < h-1:continue
        if abs((w*ih)/(h*iw)-1)>max(.005,1.25/min(w,h)):continue
        diff=ImageStat.Stat(ImageChops.difference(token,target))
        if max(diff.mean) < 5.0 and max(diff.rms)<18.0:
            scores.append((sum(diff.rms)/3,index))
    scores.sort()
    if not scores: return None,tr('No reliable match', '无可靠匹配')
    if len(scores)>1 and scores[1][0] < scores[0][0]*1.5 + .70:
        return None,tr('Multiple similar candidates', '多个相似候选')
    selected=sample(sources[scores[0][1]][2])
    a=selected.resize((320,320),Image.Resampling.LANCZOS,reducing_gap=2.)
    b=pdfim.resize((320,320),Image.Resampling.LANCZOS,reducing_gap=2.)
    diff=ImageStat.Stat(ImageChops.difference(a,b))
    if max(diff.mean)>=6.0 or max(diff.rms)>=19.0: return None,tr('Image difference too large', '图像差异较大')
    return selected,''

def link_signature(pdf):
    pages={p.indirect_reference.idnum:k for k,p in enumerate(pdf.pages)}
    sig=[]
    for i,page in enumerate(pdf.pages):
        for a in page.get('/Annots',[]):
            a=a.get_object()
            if a.get('/Subtype')!='/Link': continue
            d=a.get('/Dest')
            if d is not None:
                d=d.get_object()
                v=(pages[d[0].idnum],str(d[1:])) if isinstance(d,list) and hasattr(d[0],'idnum') else str(d)
            else:
                ac=a.get('/A')
                if ac:
                    val=ac.get_object()
                    v=(str(val.get('/S')), str(val.get('/URI','')))
                else:v=''
            sig.append((i,tuple(a.get('/Rect',[])),v))
    return sig

def outline(reader):
    def visit(seq):
        for item in seq:
            if isinstance(item,list):yield from visit(item)
            else: yield (item.title,reader.get_destination_page_number(item))
    return list(visit(reader.outline))

def page_data(page):
    c=page.get_contents()
    return (tuple(page.mediabox),int(page.get('/Rotate',0)),digest(c.get_data() if c else b''))

def process():
    status(8,tr('Creating PDF', '正在生成 PDF'))
    raw=work/'word.pdf'
    r=PdfReader(raw)
    require(not r.is_encrypted and '/Perms' not in r.root_object, tr('Use Word to export protected PDFs.', '受保护的 PDF 请直接使用 Word 导出。'))
    w=PdfWriter(clone_from=r)
    w.pdf_header=r.pdf_header
    images=list(objects(w))
    sources=originals() if images else []
    checks=[]; restored=0
    for i,(p,obj) in enumerate(images,1):
        status(12+int(65*(i-1)/len(images)),tr('Creating PDF', '正在生成 PDF'))
        im,_=choose(obj,sources)
        if im is not None:
            after=im.size
            pixels=im.tobytes()
            im.close()
            checks.append((p,after,digest(pixels)))
            obj[N('/Width')]=Num(after[0]);obj[N('/Height')]=Num(after[1])
            obj[N('/Filter')]=N('/FlateDecode')
            obj.pop('/DecodeParms',None)
            obj._data=zlib.compress(pixels,6)
            obj.decoded_self=None
            restored+=1
            del pixels
        else:
            checks.append(None)
    status(78,tr('Writing PDF', '写入 PDF'))
    output=work/'output.pdf'
    if restored:
        with output.open('xb') as f:w.write(f)
    else:
        output.write_bytes(raw.read_bytes())
    status(81,tr('Saving PDF', '正在保存 PDF'))
    result=PdfReader(output)
    require(len(r.pages)==len(result.pages),tr('The page count changed.', '页数校验失败。'))
    require(all(page_data(a)==page_data(b) for a,b in zip(r.pages,result.pages)), tr('The page content changed.', '页面内容校验失败。'))
    links=link_signature(r)
    require(link_signature(result)==links and outline(r)==outline(result), tr('A link or bookmark changed.', '链接或书签校验失败。'))
    new=list(objects(result))
    require(len(new)==len(images),tr('The image count changed.', '图片数量校验失败。'))
    for i,((page,obj),expected) in enumerate(zip(new,checks),1):
        if expected is None:continue
        status(82+int(17*i/len(new)),tr('Saving PDF', '正在保存 PDF'))
        require((page,(int(obj['/Width']),int(obj['/Height'])),digest(obj.get_data()))==expected,
                tr(f'An image on page {page} failed verification.', f'第 {page} 页的图片未通过校验。'))
    return dict(Bytes=output.stat().st_size,Error='')

if __name__=='__main__':
    try:
        result=process()
    except Exception as exc:
        result=dict(Error=str(exc)[:300] or type(exc).__name__)
    (work/'result.json').write_text(json.dumps(result,ensure_ascii=False),encoding='utf-8')
    sys.exit(1 if result['Error'] else 0)
