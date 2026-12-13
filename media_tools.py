"""Table, archive and image helpers. No Streamlit state or cloud credentials."""
from __future__ import annotations

import csv
import ipaddress
import posixpath
import re
import socket
import unicodedata
import zipfile
from dataclasses import dataclass
from io import BytesIO
from pathlib import PurePosixPath
from urllib.parse import urljoin, urlsplit
from xml.etree import ElementTree as ET

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

IMAGE_TYPES = ['jpg', 'jpeg', 'png', 'webp', 'bmp', 'tif', 'tiff', 'gif', 'avif']
MAX_IMAGE = 40 * 1024**2
MAX_PIXELS = 40_000_000
URL_RE = re.compile(r"""https?://[^\s"'<>]+""", re.I)


def image_url(value):
    text = str(value).strip()
    m = URL_RE.search(text)
    if not m:
        return ''
    link = m.group().rstrip(',;')
    if link.endswith(')') and link.count(')') > link.count('('):
        link = link[:-1]
    return link


def public_url(url, resolve=False):
    try:
        parsed = urlsplit(url)
        if parsed.scheme not in ('http', 'https') or not parsed.hostname or parsed.username is not None or parsed.password is not None:
            return False
        if parsed.port not in (None, 80, 443) or '\\' in url or len(url) > 8192:
            return False
        if resolve:
            infos = socket.getaddrinfo(parsed.hostname, parsed.port or 443, type=socket.SOCK_STREAM)
            return bool(infos) and all(ipaddress.ip_address(i[4][0]).is_global for i in infos)
        return True
    except (ValueError, OSError, UnicodeError):
        return False


class ItemError(Exception):
    """A plain-language row error safe to display."""


def fetch(url):
    for _ in range(6):
        if not public_url(url, resolve=True):
            raise ItemError('Use a reachable public image URL.')
        try:
            with requests.get(url, headers={'Accept':'image/*', 'User-Agent':'Mozilla/5.0'},
                              stream=True, allow_redirects=False, timeout=(6, 22)) as response:
                if response.is_redirect:
                    url = urljoin(url, response.headers['Location'])
                    continue
                if not response.ok:
                    raise ItemError(f'Image server returned HTTP {response.status_code}.')
                buf = BytesIO()
                for piece in response.iter_content(65536):
                    if buf.tell() + len(piece) > MAX_IMAGE:
                        raise ItemError('Image exceeds 40 MB.')
                    buf.write(piece)
                return buf.getvalue()
        except requests.RequestException:
            raise ItemError('The image server could not be reached.') from None
    raise ItemError('Too many redirects.')


def friendly_name(name):
    stem = unicodedata.normalize('NFKD', str(name))
    stem = re.sub(r'[^A-Za-z0-9._-]+', '_', stem.encode('ascii','ignore').decode()).strip('._-')
    stem = stem[:108] or 'image'
    if re.fullmatch(r'CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]', stem, re.I):
        stem = '_' + stem
    return stem


class Names:
    def __init__(self):
        self.used, self.counts = set(), {}

    def take(self, name, ext):
        # A product label can itself be an exported file name.
        stem = str(name).strip()
        while PurePosixPath(stem).suffix.lower()[1:] in IMAGE_TYPES:
            stem = stem.rsplit('.', 1)[0]
        base = friendly_name(stem)
        key = (base + ext).casefold()
        n = self.counts.get(key, 0)
        while True:
            n += 1
            out = base + (f'_{n}' if n > 1 else '') + ext
            if out.casefold() not in self.used:
                self.used.add(out.casefold())
                self.counts[key] = n
                return out


def read_csv(raw, encoding='Auto', delim='Auto', header=1):
    encodings = ['utf-8-sig', 'cp1252', 'latin1'] if encoding=='Auto' else [encoding]
    for enc in encodings:
        try:
            sample = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        sep = delim
        if delim == 'Auto':
            rows = sample.splitlines()[header-1:header+24]
            try:
                sep = csv.Sniffer().sniff('\n'.join(rows), delimiters=',;|\t').delimiter
            except csv.Error:
                first = rows[0] if rows else ''
                sep = max([',',';','|','\t'], key=first.count)
        return pd.read_csv(BytesIO(raw), encoding=enc, sep=sep, header=header-1, dtype=str,
                           keep_default_na=False, skip_blank_lines=False, index_col=None)
    raise ValueError('Try a different CSV encoding.')


def detect(df):
    def key(s):
        return ''.join(x for x in unicodedata.normalize('NFKD', str(s).casefold()) if x.isalnum())
    cols = [key(c) for c in df.columns]
    def score(c, names):
        if c in names:
            return 200 - names.index(c)
        return 60 if any(n in c for n in names if len(n)>2) else 0
    names = ['product','products','productname','productnameen','nameen','name','produit','produits','nomproduit',
             'nomduproduit','nom','title','libelle','item','اسم','اسمالمنتج','المنتج','sku']
    images = ['imageurl','imageurls','imagelink','serverimageurl','urlimage','image','images','photo','picture',
              'img','رابطالصورة','صورة','url','link']
    url_scores = [score(c,images) + 3 * sum(bool(image_url(x)) for x in df.iloc[:12,i]) for i,c in enumerate(cols)]
    image = max(range(len(cols)), key=lambda i:url_scores[i])
    other = [i for i in range(len(cols)) if i != image]
    name = max(other, key=lambda i:score(cols[i],names)) if other else None
    return name, image


def new_col(df, title):
    if title not in df.columns:
        return title
    n = 2
    while f'{title} {n}' in df.columns:
        n += 1
    return f'{title} {n}'


def encode_csv(df):
    return df.to_csv(index=False).encode('utf-8-sig')


def encode_excel(df, sheet='Links'):
    book = Workbook()
    ws = book.active
    ws.title = sheet[:31] or 'Links'
    ws.append([str(c) for c in df.columns])
    for values in df.itertuples(index=False, name=None):
        ws.append([ILLEGAL_CHARACTERS_RE.sub('', str(c)) if c is not None else '' for c in values])
    for row in ws:
        for cell in row:
            if cell.data_type == 'f':
                cell.data_type = 's'
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for i, name in enumerate(df.columns,1):
        ws.column_dimensions[get_column_letter(i)].width = min(75, max(16, len(str(name))+3, *[len(str(s))+2 for s in df.iloc[:50,i-1]]))
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def inspect_archive(z):
    entries = z.infolist()
    if len(entries)>25000 or sum(i.file_size for i in entries)>800*1024**2:
        raise ValueError("This archive is too large to expand. Split it into smaller files.")


def xlsx_sources(raw, sheet, start, end, column, match):
    """Use the workbook relationships, including absolute targets used by openpyxl."""
    embedded, links = {}, {}
    with zipfile.ZipFile(BytesIO(raw)) as z:
        inspect_archive(z)
        def read(path):
            if path not in members:
                return ET.Element('empty')
            return ET.fromstring(z.read(path))
        def relations(path):
            parent, name = posixpath.split(path)
            found = {}
            for el in read(posixpath.join(parent,'_rels',name+'.rels')):
                target = el.get('Target','')
                found[el.get('Id')] = target if el.get('TargetMode')=='External' else posixpath.normpath(posixpath.join(parent,target)).lstrip('/')
            return found
        def rid(node, name='id'):
            return next((v for k,v in node.attrib.items() if k.endswith('}'+name)), '')
        members = set(z.namelist())
        wb = 'xl/workbook.xml'
        rels = relations(wb)
        tab = next((rels.get(rid(el)) for el in read(wb).findall('{*}sheets/{*}sheet') if el.get('name')==sheet), None)
        if not tab:
            return embedded, links
        tree, tabrels = read(tab), relations(tab)
        letter = get_column_letter(column)
        for el in tree.findall('.//{*}hyperlink'):
            m = re.fullmatch(letter+r'(\d+)',el.get('ref','').replace('$',''))
            url = tabrels.get(rid(el),'')
            if m and public_url(url):
                links[int(m[1])] = url
        for cell in tree.iterfind('.//{*}c'):
            tag = cell.get('r','')
            if not tag.startswith(letter) or not tag[len(letter):].isdigit():
                continue
            formula = cell.findtext('{*}f') or ''
            if re.match(r'(?:_xlfn\.)?(?:IMAGE|HYPERLINK)\(',formula,re.I):
                link = image_url(formula)
                if link:
                    links[int(tag[len(letter):])] = link
        for drawing in tree.findall('{*}drawing'):
            path = tabrels.get(rid(drawing))
            if not path or path not in members:
                continue
            refs = relations(path)
            for anchor in read(path):
                src = anchor.find('{*}from')
                blip = anchor.find('.//{*}pic/{*}blipFill/{*}blip')
                if src is None or blip is None:
                    continue
                row = int(src.findtext('{*}row','0'))+1
                col = int(src.findtext('{*}col','0'))+1
                if match=='Selected column' and col!=column:
                    continue
                if match=='Smart match':
                    to = anchor.find('{*}to')
                    if to is not None:
                        bottom = int(to.findtext('{*}row','0')) + (int(to.findtext('{*}rowOff','0'))>0)
                        if bottom >= row:
                            row = (row+bottom)//2
                media = refs.get(rid(blip,'embed'))
                if not start <= row <= end or media not in members or not media.startswith('xl/media/'):
                    continue
                delta = abs(col-column)
                if row not in embedded or delta < embedded[row][0]:
                    embedded[row] = (delta, media)
    return {r:pair[1] for r,pair in embedded.items()}, links


def path_label(path, mode):
    p=PurePosixPath(path.replace('\\','/'))
    base = re.sub(r'[_\s-]+',' ',p.stem).strip() or 'image'
    if mode=='Folder and file' and p.parent.name:
        return f'{p.parent.name}/{base}'
    if mode=='Full path':
        return str(p).lstrip('./')
    return base


@dataclass
class Item:
    number: int
    label: str
    source: str = ''
    local: object = None
    entry: object = None

    def read(self):
        if self.entry is not None:
            try:
                if self.entry.file_size > MAX_IMAGE:
                    raise ItemError('Image exceeds 40 MB.')
                return self.local.read(self.entry)
            except ItemError:
                raise
            except Exception:
                raise ItemError('Cannot read the archived image.') from None
        if self.local is not None:
            if len(self.local)>MAX_IMAGE:
                raise ItemError('Image exceeds 40 MB.')
            return self.local
        if not self.source:
            raise ItemError('Missing image or invalid URL.')
        return fetch(self.source)


def prepare_image(raw, background, resize, width, height, remove=None, jpeg=False):
    if not raw or len(raw)>MAX_IMAGE:
        raise ItemError('Image is empty or exceeds 40 MB.')
    try:
        with Image.open(BytesIO(raw)) as src:
            if src.width*src.height > MAX_PIXELS:
                raise ItemError('Image is larger than 40 megapixels.')
            im = ImageOps.exif_transpose(src)
            alpha = 'A' in im.getbands() or 'transparency' in im.info
            im = im.convert('RGBA' if alpha else 'RGB')
    except ItemError:
        raise
    except Exception:
        raise ItemError('Unreadable image. Check the file or direct URL.') from None
    if background=='Transparent cutout':
        try:
            im=remove(im).convert('RGBA')
            alpha=True
        except Exception:
            raise ItemError('Background removal failed. Try the original image.') from None
    use_png = background=='Transparent cutout' or (background=='Keep original' and alpha and not jpeg)
    if not use_png and alpha:
        bg=Image.new('RGB',im.size,'white')
        bg.paste(im,mask=im.getchannel('A'))
        im=bg
    elif use_png:
        im=im.convert('RGBA')
    size=(width,height)
    if resize=='Fit with padding':
        smaller=ImageOps.contain(im,size,method=Image.Resampling.LANCZOS)
        canvas=Image.new(im.mode,size,(0,0,0,0) if use_png else 'white')
        canvas.paste(smaller,((width-smaller.width)//2,(height-smaller.height)//2))
        im=canvas
    elif resize=='Fill and crop':
        im=ImageOps.fit(im,size,method=Image.Resampling.LANCZOS)
    elif resize=='Enlarge to minimum':
        scale=max(1,width/im.width,height/im.height)
        size=tuple(max(1,round(v*scale)) for v in im.size)
        if size[0]*size[1]>64_000_000 or max(size)>40000:
            raise ItemError('Requested dimensions are too large. Use fit with padding.')
        if scale>1:
            im=im.resize(size,Image.Resampling.LANCZOS)
    out=BytesIO()
    if use_png:
        im.save(out,'PNG')
        return out.getvalue(), '.png'
    im.convert('RGB').save(out,'JPEG',quality=90 if jpeg else 95)
    return out.getvalue(), '.jpg'
