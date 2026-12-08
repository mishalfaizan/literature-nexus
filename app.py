import os, json, tempfile, zipfile
from pathlib import Path
from dataclasses import asdict
import streamlit as st
from nexus.core import Article, Engine, QUERY, SOURCES, merge, exports
from nexus.seeds import seeds
st.set_page_config(page_title='Literature Nexus',page_icon='📚',layout='wide')
st.title('Literature Nexus · V1.0')
st.caption('Scientific literature discovery, legal open-access retrieval and provenance')
if 'root' not in st.session_state: st.session_state.root=Path(tempfile.mkdtemp(prefix='nexus-',dir=Path('workspace').mkdir(exist_ok=True) or 'workspace'))
root=st.session_state.root
if 'articles' not in st.session_state:st.session_state.articles=seeds()
if 'downloads' not in st.session_state:st.session_state.downloads=[]
with st.sidebar:
    st.header('API configuration')
    email=st.text_input('Research email (required for Unpaywall)',value=os.getenv('NEXUS_EMAIL',''))
    ncbi=st.text_input('NCBI key (optional)',value=os.getenv('NCBI_API_KEY',''),type='password')
    oa=st.text_input('OpenAlex key',value=os.getenv('OPENALEX_API_KEY',''),type='password')
    sem=st.text_input('Semantic Scholar key (optional)',value=os.getenv('SEMANTIC_SCHOLAR_API_KEY',''),type='password')
    sources=st.multiselect('Sources',SOURCES,default=SOURCES)
    limit=st.slider('Results per search source',5,100,20)
    st.caption('Unpaywall resolves DOI open-access locations; it is not a keyword search engine. Crossref and other sources may interpret Boolean queries differently.')
    if 'Unpaywall' in sources and not email:st.warning('Unpaywall skipped until email supplied.')
    st.caption(f'Local session folder: {root}')
def engine():return Engine(root,email,{'ncbi':ncbi,'openalex':oa,'semantic':sem})
q=st.text_area('Keyword query',QUERY)
c1,c2=st.columns(2)
if c1.button('Search literature',type='primary'):
    e=engine()
    try:
        with st.spinner('Searching sources…'):
            st.session_state.articles=merge(st.session_state.articles+e.search(q,limit,sources))
        if e.errors:st.warning('\n'.join(e.errors))
    finally:e.close()
if c2.button('Restore preloaded references (replace list)'):
    st.session_state.articles=seeds();st.session_state.downloads=[]
articles=st.session_state.articles
st.subheader(f'Reference library · {len(articles)} records')
options=list(range(len(articles)))
selected=st.multiselect('Select records for verification / downloads',options,default=options,format_func=lambda i:f'{i+1}. {articles[i].title[:110]}',key='selection_'+str(len(articles)))
st.dataframe([{k:v for k,v in asdict(a).items() if k!='oa'} for a in articles],use_container_width=True,hide_index=True)
pdf=st.checkbox('Download open-access PDFs',True);supp=st.checkbox('Download open-access supplementary ZIPs',True)
verify_only=st.button('Verify selected references',disabled=not selected)
retrieve=st.button('Verify and download selected references',disabled=not selected)
if verify_only or retrieve:
    e=engine();progress=st.progress(0); status=st.empty()
    try:
        for j,i in enumerate(selected):
            a=articles[i];status.text(f'{j+1}/{len(selected)}: {a.title[:100]}')
            if not (a.doi or a.pmid or a.pmcid):
                candidates=e.safe('Title lookup',lambda:e.crossref(a.title,3))
                exact=next((b for b in candidates if b.title.casefold().strip()==a.title.casefold().strip()),None)
                if exact:merge([a,exact])
            e.verify(a);e.log('verification',title=a.title,doi=a.doi,status=a.verification)
            if retrieve:
                if 'matched' in a.verification:
                    e.enrich(a,sources);results=e.retrieve(a,pdf,supp)
                else:results=[{'kind':'all','status':'skipped: reference requires review'}]
                st.session_state.downloads.extend({'title':a.title,'doi':a.doi,'pmid':a.pmid,**r} for r in results)
            progress.progress((j+1)/len(selected))
        status.text('Finished. See updated records below.')
        if e.errors:st.warning('\n'.join(dict.fromkeys(e.errors)))
    finally:e.close()
    st.dataframe([{'title':a.title,'doi':a.doi,'verification':a.verification} for a in articles],hide_index=True)
if st.session_state.downloads:st.dataframe(st.session_state.downloads,hide_index=True)
exports(root,articles,st.session_state.downloads)
for name,mime in [('metadata.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),('references.bib','text/plain'),('events.jsonl','application/x-ndjson')]:
    if (root/name).exists():st.download_button('Download '+name,(root/name).read_bytes(),file_name=name,mime=mime)
if st.button('Prepare complete research ZIP'):
    archive=root/'research_bundle.zip'
    with zipfile.ZipFile(archive,'w',zipfile.ZIP_DEFLATED) as z:
        for p in root.rglob('*'):
            if p.is_file() and p!=archive and not p.name.endswith('.part'):z.write(p,p.relative_to(root))
    st.session_state.archive=archive
if 'archive' in st.session_state and st.session_state.archive.exists():st.download_button('Download research ZIP',st.session_state.archive.read_bytes(),file_name='research_bundle.zip',mime='application/zip')
st.info('Verification checks metadata, not scientific validity or PDF identity. OA status is reported by providers; inspect the licence before redistribution. No paywall bypass. Export before ending the session; session lists are not automatically restored.')
with st.expander('Other previously discussed resources (manual access)'):
    import csv
    with Path('reference_resources.csv').open(encoding='utf8') as f:st.dataframe(list(csv.DictReader(f)),hide_index=True)
    st.download_button('Download resource register',Path('reference_resources.csv').read_bytes(),file_name='reference_resources.csv',mime='text/csv')
