"""Shared interface for the two image tools. Each deployment supplies its own uploader."""
from __future__ import annotations

import base64
from contextlib import ExitStack
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path, PurePosixPath
from uuid import uuid4
from zipfile import ZipFile

from PIL import Image

import pandas as pd
import streamlit as st

from media_tools import (
    IMAGE_TYPES, Item, ItemError, Names, detect, encode_csv, encode_excel, image_url,
    inspect_archive, new_col, path_label, prepare_image, public_url, read_csv, xlsx_sources,
)

ROOT = Path(__file__).resolve().parent
EXCEL = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
MAX_ARCHIVE = 190 * 1024**2


def asset(filename):
    data = base64.b64encode((ROOT / filename).read_bytes()).decode('ascii')
    return f'data:image/svg+xml;base64,{data}'


def count_text(n, noun):
    return f"{n:,} {noun}" + ("" if n==1 else "s")


def heading(symbol, title):
    st.html(f'<div class="panel-head"><span>{symbol}</span><h2>{title}</h2></div>')


@st.dialog("Batch history")
def history():
    records = st.session_state.get('batch_log', [])
    if not records:
        st.write("Your completed batches will appear here for this browser session.")
        return
    st.caption("This session only · Times in UTC")
    for job in records:
        st.write(f"**{job['time']}**  ·  {job['mode']}  ·  {count_text(job['count'],'row')}  ·  {count_text(job['errors'],'issue')}")
    with st.expander("Latest run details"):
        st.code(st.session_state.get('run_details', ''), language='text')


@st.dialog("Quick guide")
def guide(links):
    if links:
        st.write("**1. Add your URLs**")
        st.write("Upload a CSV or Excel file, or paste one direct image URL per line. Check the product and image columns in the preview.")
        st.write("**2. Choose a destination**")
        st.write("Use ZIP only to get JPEGs without posting them. Enable public links to also upload copies to the company server.")
    else:
        st.write("**1. Choose a source**")
        st.write("Drop images or a ZIP, or upload a spreadsheet with URLs or pictures anchored in Excel. In a table, an existing URL takes priority over a picture in the same row.")
        st.write("**2. Choose an output**")
        st.write("New links point to public images on the company server. With default table settings, existing URLs pass through unchanged. Use Download ZIP to save pictures without publishing them.")
        st.write("White background fills transparent areas. Transparent cutout removes the background and can take longer on the first run.")
    st.write("**3. Check the results**")
    st.write("Duplicate names get numbered. A failed row stays in your table and appears in a separate issues report. Save downloads before refreshing or starting a new batch.")
    st.caption("40 MB and 40 megapixels per source image. Split large batches if the output ZIP approaches 190 MB. Animated images use the first frame.")


def chrome(app, links):
    companion = 'Img2Link' if links else 'Link2Img'
    tint, deep, rgb = ('#5de4cd','#082a26','93,228,205') if links else ('#bd9cff','#231436','189,156,255')
    style = f':root{{--accent:{tint};--deep:{deep};--color:{rgb};--cloud:url("{asset("upload.svg")}");}}'
    st.html('<style>'+style+(ROOT/'studio.css').read_text(encoding='utf-8')+'</style>')
    with st.container(key='topline', horizontal=True, vertical_alignment='center'):
        with st.container(width='stretch', key='wordmark'):
            st.html(f'<div class="brand"><img alt="" src="{asset("mark.svg")}"><div>{app[:-3]}<b>{app[-3:]}</b></div></div>')
        if st.button("History", icon=":material/history:", type='tertiary'):
            history()
        if st.button("Guide", icon=":material/help_outline:", type='tertiary'):
            guide(links)
        st.link_button(companion, f"https://{companion.lower()}.streamlit.app/", icon=":material/swap_horiz:")
    if st.session_state.get('result'):
        return
    title = 'Links to <em>images</em>' if links else 'Images to <em>links</em>'
    sub = ('Get named JPEGs and a matching table from image URLs.'
           if links else 'Create direct image URLs in bulk and export them to Excel or CSV.')
    st.html(f'<div class="hero"><div><h1>{title}</h1><p>{sub}</p></div><img alt="" src="{asset("scene.svg")}"></div>')


def prepare_table(file, stack, read_pictures):
    raw = file.getvalue()
    excel = file.name.lower().endswith('.xlsx')
    k = file.file_id
    header, sheet, enc, sep, match = 1, 'Links', 'Auto', 'Auto', 'Smart match'
    if excel:
        archive = stack.enter_context(ZipFile(BytesIO(raw)))
        inspect_archive(archive)
        workbook = stack.enter_context(pd.ExcelFile(BytesIO(raw), engine='openpyxl'))
        sheet = st.selectbox("Worksheet", workbook.sheet_names, key=k+'sheet')
    with st.expander("Import settings"):
        header = st.number_input('Header row', 1, 9999, 1, key=k+'header')
        if excel and read_pictures:
            match = st.selectbox('Embedded image position', ['Smart match','Any column','Selected column'], key=k+'match',
                                 help='Smart match uses the picture center. Other modes use the top row of each picture.')
        if not excel:
            enc = st.selectbox('Text encoding', ['Auto','utf-8-sig','utf-8','cp1252','latin1'], key=k+'enc')
            sep = st.selectbox('Separator', ['Auto',',',';','|','\t'], format_func=lambda x:'Tab' if x=='\t' else x, key=k+'sep')
    if excel:
        df = workbook.parse(sheet, header=header-1, dtype=str, keep_default_na=False)
    else:
        df = read_csv(raw,enc,sep,header)
    if not len(df.columns):
        raise ValueError("No columns found.")
    df.columns = [str(c) for c in df.columns]
    name_i, url_i = detect(df)
    col1,col2 = st.columns(2)
    with col1:
        name_i = st.selectbox('Product name', [*range(len(df.columns)),-1],
                              index=name_i if name_i is not None else len(df.columns),
                              format_func=lambda x:'Row number' if x==-1 else df.columns[x], key=k+'name'+sheet)
    with col2:
        url_i = st.selectbox('Image column', list(range(len(df.columns))), index=url_i,
                             format_func=lambda x:df.columns[x], key=k+'url'+sheet)
    embedded, urls = {}, {}
    if excel:
        embedded,urls = xlsx_sources(raw, sheet, header+1, 1048576, url_i+1, match)
        if not read_pictures:
            embedded = {}
        # Excel can omit trailing rows that contain only anchored pictures or formulas.
        last = max([len(df)+header, *embedded, *urls])
        if last-header-len(df) in range(1, 5001):
            df = df.reindex(range(last-header), fill_value='')
    items = []
    for i in range(len(df)):
        row = i+1+header
        label = (str(df.iat[i,name_i]).strip() if name_i!=-1 else '') or f'image_{i+1:04}'
        link = image_url(df.iat[i,url_i]) or urls.get(row,'')
        if not link and row in embedded:
            items.append(Item(row,label,local=archive,entry=archive.getinfo(embedded[row])))
        else:
            items.append(Item(row,label,source=link))
    return df, items, url_i+1, sheet


def prepare_files(files, stack):
    naming = st.selectbox("Product names", ["File name","Folder and file","Full path"])
    items, paths = [], []
    for f in files:
        if f.name.lower().endswith('.zip'):
            z = stack.enter_context(ZipFile(BytesIO(f.getvalue())))
            inspect_archive(z)
            for entry in z.infolist():
                path = PurePosixPath(entry.filename.replace('\\','/'))
                if (entry.is_dir() or any(p.startswith(('.', '__MACOSX')) for p in path.parts)
                        or path.suffix.lower()[1:] not in IMAGE_TYPES):
                    continue
                paths.append(str(path))
                items.append(Item(len(items)+1,path_label(str(path),naming),local=z,entry=entry))
        else:
            paths.append(f.name)
            items.append(Item(len(items)+1,path_label(f.name,naming),local=f.getvalue()))
    if not items:
        st.warning("No supported images found. Check the contents of your ZIP.")
    return pd.DataFrame({'File':paths, 'Product':[t.label for t in items]}),items,2,'Images'


def source(links,stack):
    heading('01', 'Image source')
    modes = ['Spreadsheet','Paste URLs'] if links else ['Images / ZIP','Spreadsheet','Download ZIP']
    mode = st.radio('Source', modes, width='stretch', horizontal=True, label_visibility='collapsed', key='source')
    batch = None
    if mode == 'Paste URLs':
        data = st.text_area('One URL per line', height=190, placeholder="https://example.com/product.jpg\nhttps://example.com/product-2.jpg")
        lines = [s.strip() for s in data.splitlines() if s.strip()]
        if lines:
            items = [Item(i,f'image_{i:04}',image_url(s)) for i,s in enumerate(lines,1)]
            batch = pd.DataFrame({'Image URL':lines}),items,1,'Images'
    else:
        files = mode == 'Images / ZIP'
        uploaded = st.file_uploader("Upload images or ZIP" if files else "Upload CSV or XLSX",
                     type=['zip',*IMAGE_TYPES] if files else ['csv','xlsx'], accept_multiple_files=files,
                     key='files_'+mode, label_visibility='collapsed')
        if uploaded:
            try:
                batch = prepare_files(uploaded,stack) if files else prepare_table(uploaded,stack,not links)
            except Exception:
                st.warning('Could not read this file. Check the format, header row and import settings, or try a smaller batch.')
        elif mode=='Download ZIP':
            st.caption("Supply a table of URLs or embedded Excel pictures. Images stay off the company server.")
        elif files:
            st.caption("Select several images together or drop a ZIP with folders.")
        elif links:
            st.caption("Include an image URL column. Product names are optional.")
        else:
            st.caption("Use direct URLs in CSV or Excel, or pictures embedded in Excel.")
    if batch:
        items = batch[1]
        present = sum(bool(item.local is not None or item.source) for item in items)
        if not present:
            st.warning('No images found. Check the image column or choose a different source.')
            batch = None
        else:
            st.caption(f"{count_text(len(items), 'row')}  ·  {present:,} with an image or URL  ·  {len(items)-present:,} missing")
            with st.expander("Preview rows"):
                preview = [{'Row':i.number,'Product':i.label,'Source':i.source or ('Image file' if i.local is not None else 'Missing')} for i in items[:30]]
                st.dataframe(pd.DataFrame(preview), hide_index=True, width='stretch')
                if len(items)>30:
                    st.caption("Showing the first 30 rows.")
    return mode,batch


@st.cache_resource(show_spinner=False)
def cutout_model():
    from rembg import new_session, remove
    model = new_session('u2netp')
    return lambda im: remove(im,session=model)


def process(batch, links, mode, host, copy, options, connect, report):
    df,items,insert_at,sheet = batch
    archive = links or mode=='Download ZIP'
    upload = None
    if host:
        try:
            upload = connect()
        except Exception:
            raise ItemError("The company server is unavailable. Check the app’s storage settings or use ZIP only.") from None
    remove = None
    if options[0]=='Transparent cutout':
        try:
            remove = cutout_model()
        except Exception:
            raise ItemError('Could not load background removal. Try Keep original.') from None
    started = datetime.now(timezone.utc)
    run = started.strftime('%Y%m%d_%H%M%S_')+uuid4().hex[:8]
    log, issues, urls, filenames, names = [], [], [], [], Names()
    buf = BytesIO()
    previews = []
    over = False
    with ExitStack() as resources:
        z = resources.enter_context(ZipFile(buf,'w')) if archive else None
        for idx,item in enumerate(items,1):
            filename, link, note = '', '', ''
            try:
                if item.source and not copy:
                    if not public_url(item.source):
                        raise ItemError('Invalid image URL.')
                    link = item.source
                else:
                    if over:
                        raise ItemError('ZIP size limit reached. Retry in a smaller batch.')
                    data,ext = prepare_image(item.read(),*options,remove=remove,jpeg=links)
                    name = names.take(item.label,ext)
                    if len(previews)<6:
                        with Image.open(BytesIO(data)) as thumb:
                            thumb.thumbnail((200,155))
                            picture = BytesIO()
                            thumb.save(picture,format='PNG')
                            previews.append((picture.getvalue(), name))
                    if z:
                        if buf.tell()+len(data)>MAX_ARCHIVE:
                            over = True
                            raise ItemError('ZIP size limit reached. Retry in a smaller batch.')
                        z.writestr(name,data)
                        filename = name
                    if upload:
                        try:
                            link = upload(data,'streamlit/'+run+'/'+name,'image/jpeg' if ext=='.jpg' else 'image/png')
                        except Exception:
                            raise ItemError("Upload failed. Image saved in ZIP." if filename else "Upload failed. Check the storage connection.") from None
            except ItemError as e:
                note = str(e)
            except Exception:
                note = 'Image processing failed. Check the file format and dimensions.'
            if note:
                issues.append({'Row':item.number,'Product':item.label,'Issue':note})
            urls.append(link)
            filenames.append(filename)
            log.append(f'Row {item.number}   '+(note or filename or ('Uploaded' if copy or item.local is not None else 'URL kept')))
            if idx==len(items) or idx==1 or idx%max(1,len(items)//100)==0:
                report(idx/len(items),text=f'Processing {idx:,} of {len(items):,} images')
    if archive:
        df.insert(insert_at,new_col(df,'Image File'),filenames)
    link_col = None
    if host or not archive:
        link_col = new_col(df,'Server Image URL' if links else 'Image Link')
        df.insert(insert_at,link_col,urls)
    files = []
    if any(filenames):
        files.append(('Images ZIP',buf.getvalue(),f'images_{run}.zip','application/zip'))
    base = 'updated' if links else ('folder_links' if mode=='Images / ZIP' else 'image_links')
    files.append(('Excel',encode_excel(df,sheet),f'{base}_{run}.xlsx',EXCEL))
    files.append(('CSV',encode_csv(df),f'{base}_{run}.csv','text/csv'))
    if issues:
        files.append(('Issues',encode_csv(pd.DataFrame(issues)),f'issues_{run}.csv','text/csv'))
    summary = dict(time=started.strftime('%H:%M'), mode=mode, count=len(items),errors=len(issues))
    return dict(summary=summary,previews=previews,files=files,issues=issues,preview=df.head(100).copy(),
                log='Run '+run+'\n'+'\n'.join(log[-300:]), urls=[s for s in urls if s],
                zipped=sum(bool(n) for n in filenames),archive=archive)


def settings(links,mode,batch,connect):
    heading('02', 'Export settings')
    bg,size,w,h = 'Keep original','Original size',1200,1200
    archive = links or mode=='Download ZIP'
    if links:
        host = st.toggle("Create public links",value=True, help="Upload a copy of each JPEG to the company server.")
        copy = True
        st.caption("Publishes JPEGs on static.ora.ma and adds each direct URL to your table."
                   if host else "ZIP only. No images will be published to the company server.")
        st.html('<div class="rule"></div><div class="formats"><strong>Included files</strong><div><b>ZIP</b><b>XLSX</b><b>CSV</b></div></div>')
        st.caption("Named JPEGs and a product table with matching file names.")
        action = "Download & publish" if host else "Create ZIP"
    else:
        bg = st.selectbox('Background', ['Keep original','White background','Transparent cutout'],
                          help="White fills transparent pixels. Cutout removes the background and saves a PNG.")
        size = st.selectbox('Image size', ['Original size','Enlarge to minimum','Fit with padding','Fill and crop'])
        if size!='Original size':
            a,b = st.columns(2)
            w = a.number_input('Width (px)',64,8000,1200,50)
            h = b.number_input('Height (px)',64,8000,1200,50)
        copy = archive or mode=='Images / ZIP' or bg!='Keep original' or size!='Original size'
        if not copy:
            copy = st.toggle("Rehost existing URLs", value=False)
        host = not archive and (copy or bool(batch and any(it.local is not None for it in batch[1])))
        if archive:
            st.caption("Export images and a file list without creating public links.")
            action = "Create ZIP"
        elif host:
            st.caption("Publishes images on static.ora.ma. Get direct links in Excel and CSV." if copy else
                       "Only embedded pictures are published on static.ora.ma. Existing URLs stay unchanged.")
            action = "Upload & create links"
        else:
            st.caption("Keep existing URLs as supplied. Embedded pictures are published on static.ora.ma.")
            action = "Export links"
    if st.button(action, type='primary',width='stretch',icon=':material/arrow_forward:',disabled=not batch):
        with st.spinner("Preparing your files…"):
            progress = st.progress(0.0,text="Starting batch…")
            try:
                result = process(batch, links, mode, host, copy, (bg,size,w,h), connect, progress.progress)
            except ItemError as exc:
                st.error(str(exc))
                return
            except Exception:
                st.error("Export interrupted. Check your file and try a smaller batch. Uploads already completed may be public.")
                return
        st.session_state.result = result
        st.session_state.run_details = result.pop('log')
        st.session_state.batch_log = [result['summary'],*st.session_state.get('batch_log',[])][:12]
        st.rerun()


def results(r):
    summary = r['summary']
    total,errors = summary['count'],summary['errors']
    title = 'Export ready' if not errors else ('Review this batch' if errors==total else 'Export with issues')
    parts = [count_text(total,'row')]
    if r['urls'] or not r['archive']:
        parts.append(count_text(len(r['urls']),'link'))
    if r['archive']:
        parts.append(count_text(r['zipped'],'image')+' in ZIP')
    parts.append(count_text(errors,'issue'))
    text = '   ·   '.join(parts)
    st.html(f'<div class="hero compact"><div><h1>{title}</h1><p>{text}</p></div></div>')
    with st.container(key='output'):
        with st.container(horizontal=True,vertical_alignment='center'):
            for i,(name,data,filename,mime) in enumerate(r['files']):
                st.download_button(name,data,filename,mime=mime,icon=':material/download:',
                                   type='primary' if i==0 else 'secondary',on_click='ignore')
        if r['previews']:
            with st.expander("Image preview"):
                with st.container(horizontal=True):
                    for image, label in r['previews']:
                        st.image(image, caption=label, width=132)
        if r['issues']:
            with st.expander("Rows to review", expanded=True):
                st.dataframe(pd.DataFrame(r['issues']), hide_index=True,width='stretch')
        if r['urls']:
            with st.expander("Copy direct URLs"):
                st.caption("One URL per successful row. Use the spreadsheet to keep missing rows in place.")
                st.code('\n'.join(r['urls']), language='text')
        st.dataframe(r['preview'],hide_index=True,width='stretch')
        if total>100:
            st.caption("Preview of the first 100 rows. Downloads include all rows.")
        if st.button("Start new batch",icon=':material/add:'):
            del st.session_state.result
            st.rerun()


def render(app,connect):
    links = app=='Link2Img'
    st.set_page_config(page_title=app+' · Image tools',page_icon=ROOT/'mark.svg',layout='wide')
    chrome(app, links)
    if st.session_state.get('result'):
        results(st.session_state.result)
    else:
        with ExitStack() as stack, st.container(key='workspace'):
            left,right = st.columns([1.48,1],gap='medium')
            with left,st.container(key='inputcard'):
                mode,batch = source(links,stack)
            with right,st.container(key='settings'):
                settings(links,mode,batch,connect)
    byline = 'Created by zeco37' if links else 'Created by Zakaria Belalioui · Ora Technologies'
    st.html(f'<div class="footer"><span>{byline}</span><a href="https://www.kooul.ma/" target="_blank" rel="noopener noreferrer">Kooul ↗</a></div>')
