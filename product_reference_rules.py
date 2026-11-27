"""LH1 exact SKU/color references. Native OOXML; no Office UI required."""
from pathlib import Path
import json,re,hashlib
from lxml import etree as E

ROOT=Path(__file__).resolve().parent
CAT=json.loads((ROOT/'product_reference/catalog.json').read_text(encoding='utf8'))
BY_SKU={e['sku']:e for e in CAT['entries']}
BY_NAME={e['chinese_name']:e for e in CAT['entries']}
NS={'a':'http://schemas.openxmlformats.org/drawingml/2006/main','p':'http://schemas.openxmlformats.org/presentationml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}

def resolve_product_reference(product_name,order_rows):
    """Exact mapping only; name verifies SKU, never guess another color."""
    name=product_name.strip().replace('橙色笔袋04','桔色笔袋04')
    wanted=BY_NAME.get(name)
    row_skus={str(r.get('SKU','')).strip() for r in order_rows}
    if wanted and wanted['sku'] in row_skus:return wanted,None
    if wanted:return None,'产品名称与同单SKU不一致，需核对产品参考图'
    if len(order_rows)==1 and next(iter(row_skus),'') in BY_SKU:return None,'SKU已有参考图，但页面产品名称不匹配，需核对'
    if re.search('书包|篮|手提包',name) or re.match(r'^(?:大号|中号|小号|XL|L|M|S)(?:\(|（|$)',name) or name=='卡其1':return None,None
    return None,None

def apply_product_reference(tree,rel,files,product_name,order_rows,newbox,pos,xywh):
    """Run after customer icons; return review messages for the daily audit."""
    move_product_information(tree,pos)
    for obj in list(tree):
        nv=obj.find('.//p:cNvPr',NS)
        label=nv.get('name','') if nv is not None else ''
        if 'product reference' in label or label in ['LH1 stocking name position','LH1 product reference label','LH1 product reference','LH1 missing product reference']:
            tree.remove(obj)
    entry,err=resolve_product_reference(product_name,order_rows)
    if err:
        message='待核查：'+err
        message='\n'.join(message[i:i+10] for i in range(0,len(message),10))
        box=newbox(tree,'LH1 missing product reference',message,.24,1.15,3.2,1.2,16,True,'SimSun')
        _label_style(box)
        return [err]
    if entry is None:return []
    path=ROOT/entry['image'];b=path.read_bytes()
    assert hashlib.sha256(b).hexdigest()==entry['sha256'],'Reference image changed'
    media='ppt/media/lh1_product_'+entry['sku']+'.png';files[media]=b
    rid='rId'+str(max([int(x.get('Id')[3:]) for x in rel if x.get('Id','').startswith('rId')]+[0])+1)
    E.SubElement(rel,'{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',Id=rid,Type=NS['r']+'/image',Target='../media/'+media.split('/')[-1])
    def tag(t):p,n=t.split(':');return '{'+NS[p]+'}'+n
    def el(t,attrs=None,parent=None):
        v=E.Element(tag(t),attrs or {})
        if parent is not None:parent.append(v)
        return v
    sid=max(map(int,tree.xpath('.//p:cNvPr/@id',namespaces=NS)))+1
    pic=el('p:pic');nv=el('p:nvPicPr',parent=pic);el('p:cNvPr',{'id':str(sid),'name':'LH1 product reference','descr':entry['sku']+' / '+entry['chinese_name']},nv);el('p:cNvPicPr',parent=nv);el('p:nvPr',parent=nv)
    bf=el('p:blipFill',parent=pic);el('a:blip',{tag('r:embed'):rid},bf);el('a:fillRect',parent=el('a:stretch',parent=bf))
    xf=el('a:xfrm',parent=el('p:spPr',parent=pic))
    w,h=entry['width_px'],entry['height_px'];scale=min(1.78/w,2.074/h);w*=scale;h*=scale;x=.235;y=1.15
    el('a:off',{'x':str(round(x*914400)),'y':str(round(y*914400))},xf);el('a:ext',{'cx':str(round(w*914400)),'cy':str(round(h*914400))},xf);tree.append(pic)
    geom=el('a:prstGeom',{'prst':'rect'},pic.find('p:spPr',NS));el('a:avLst',parent=geom)
    weight=entry.get('yarn_weight')
    if weight not in ['大毛线','小毛线']:raise ValueError('Missing verified yarn weight: '+entry['sku'])
    box=newbox(tree,'LH1 product reference label','【'+weight+'】\n产品长相和\n名字制作位置',2.089,2.14,1.85,.9,16,True,'SimSun')
    _label_style(box)
    frame=el('p:sp');nv=el('p:nvSpPr',parent=frame)
    el('p:cNvPr',{'id':str(max(map(int,tree.xpath('.//p:cNvPr/@id',namespaces=NS)))+1),'name':'LH1 product reference frame'},nv);el('p:cNvSpPr',parent=nv);el('p:nvPr',parent=nv)
    sp=el('p:spPr',parent=frame);xf=el('a:xfrm',parent=sp)
    el('a:off',{'x':'54610','y':'968375'},xf);el('a:ext',{'cx':str(round(3.95*914400)),'cy':str(round(2.256*914400))},xf)
    el('a:avLst',parent=el('a:prstGeom',{'prst':'roundRect'},sp));el('a:noFill',parent=sp)
    ln=el('a:ln',{'w':'6350'},sp);el('a:srgbClr',{'val':'A6A6A6'},el('a:solidFill',parent=ln))
    tree.insert(2,frame)
    # Keep customer icons out of the product reference panel.
    for obj in tree.findall('p:pic',NS):
        label=obj.find('p:nvPicPr/p:cNvPr',NS).get('name','')
        if not label.startswith('LH1 icon '):continue
        ox,oy,ow,oh=xywh(obj)
        if ox<4.01 and ox+ow>.06 and oy<3.315 and oy+oh>1.059:
            pos(obj,y=4.0)
    return []

def move_product_information(tree,pos):
    """All products, including reference-exempt pages: original details bottom-left, 16pt."""
    from PIL import ImageFont
    font=ImageFont.truetype('C:/Windows/Fonts/calibri.ttf',22)
    for obj in tree.findall('p:sp',NS):
        nv=obj.find('p:nvSpPr/p:cNvPr',NS)
        if nv is None or nv.get('name','').startswith('LH1 '):continue
        paragraphs=obj.findall('p:txBody/a:p',NS)
        text='\n'.join(''.join(p.xpath('.//a:t/text()',namespaces=NS)) for p in paragraphs)
        if not re.search(r'(?:Yarn|Name)\s*Color\s*:|Basket Size\s*:|Personalization\s*:',text,re.I):continue
        if re.match(r'^\d{10}\s+-',text):continue
        original=obj.xpath('.//a:t/text()',namespaces=NS)
        lines=0
        for line in text.split('\n'):
            used=0;lines+=1
            for ch in line:
                cw=font.getlength(ch)
                if used+cw>3.1*96:lines+=1;used=0
                used+=cw
        height=max(.75,.29*lines+.08)
        pos(obj,x=.06,y=max(5.6,7.9-height),w=3.3,h=height)
        for p in paragraphs:
            pp=p.find('a:pPr',NS)
            if pp is None:pp=E.Element('{'+NS['a']+'}pPr');p.insert(0,pp)
            pp.set('algn','l')
            default=pp.find('a:defRPr',NS)
            if default is None:default=E.SubElement(pp,'{'+NS['a']+'}defRPr')
            default.set('sz','1600')
        for pr in obj.findall('.//a:rPr',NS)+obj.findall('.//a:endParaRPr',NS):pr.set('sz','1600')
        bp=obj.find('p:txBody/a:bodyPr',NS)
        if bp is not None:
            bp.set('wrap','square')
            for c in list(bp):
                if E.QName(c).localname in ['spAutoFit','normAutofit','noAutofit']:bp.remove(c)
            E.SubElement(bp,'{'+NS['a']+'}noAutofit')
        assert original==obj.xpath('.//a:t/text()',namespaces=NS),'Original product text changed'

def _label_style(box):
    for i,p in enumerate(box.findall('.//a:p',NS)):
        pp=p.find('a:pPr',NS)
        if pp is not None:pp.set('algn','l')
        for pr in p.findall('.//a:rPr',NS)+p.findall('.//a:defRPr',NS):pr.set('b','1' if i==0 else '0')
    for pr in box.findall('.//a:rPr',NS)+box.findall('.//a:defRPr',NS):
        pr.set('sz','1600')
        for c in list(pr):
            if E.QName(c).localname in ['solidFill','gradFill','noFill']:pr.remove(c)
        fill=E.Element('{'+NS['a']+'}solidFill');E.SubElement(fill,'{'+NS['a']+'}srgbClr',val='FF0000');pr.insert(0,fill)
        for name in ['latin','ea']:
            f=pr.find('a:'+name,NS)
            if f is None:f=E.SubElement(pr,'{'+NS['a']+'}'+name)
            f.set('typeface','SimSun')

def ensure_yarn_parentheses(value):
    value=value.strip()
    if not value:return value
    if value[0] in '(（' and value[-1] in ')）':return value
    return '('+value+')'

def bracket_displayed_yarn_colors(tree):
    """Wrap explicit wool color notes; never alter raw source order details."""
    for box in tree.findall('p:sp',NS):
        nv=box.find('p:nvSpPr/p:cNvPr',NS)
        if nv is None or nv.get('name','')!='LH1 icon color':continue
        ts=box.findall('.//a:t',NS)
        if not ts:continue
        value=''.join(t.text or '' for t in ts);wrapped=ensure_yarn_parentheses(value)
        if wrapped!=value:ts[0].text=wrapped;[setattr(t,'text','') for t in ts[1:]]


def translate_confirmed_yarn_color(product_name,value):
    if "袜子01" in product_name and value.strip().strip("()（）").strip().lower()=="green":return "草绿"
    return value
