import csv, hashlib, json, logging, os, re, time
from dataclasses import dataclass, field, asdict
from pathlib import Path
from urllib.parse import quote, urlparse
import httpx
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

SOURCES = ['PubMed','Europe PMC','Crossref','Unpaywall','OpenAlex','Semantic Scholar']
QUERY = '(IL33 OR IL-33 OR TSLP) AND (asthma OR COPD)'

def doi_clean(value):
    return re.sub(r'^(https?://(?:dx\.)?doi\.org/|doi:\s*)','',str(value or '').strip(),flags=re.I).lower()

def title_key(s): return re.sub(r'[^\w]+','',s.casefold())

@dataclass
class Article:
    title: str = ''
    doi: str = ''
    pmid: str = ''
    pmcid: str = ''
    year: str = ''
    authors: str = ''
    journal: str = ''
    sources: list = field(default_factory=list)
    oa: list = field(default_factory=list)
    verification: str = 'unverified'
    notes: str = ''
    def __post_init__(self): self.doi = doi_clean(self.doi)

def merge(records):
    out=[]
    for a in records:
        match=next((b for b in out if ((a.doi and b.doi==a.doi) or (a.pmid and b.pmid==a.pmid) or (a.pmcid and b.pmcid==a.pmcid) or (a.title and title_key(a.title)==title_key(b.title) and (not a.year or not b.year or a.year==b.year))) and not (a.doi and b.doi and a.doi!=b.doi) and not (a.pmid and b.pmid and a.pmid!=b.pmid)),None)
        if match is None: out.append(a); continue
        for k in ['title','doi','pmid','pmcid','year','authors','journal','notes']:
            if not getattr(match,k): setattr(match,k,getattr(a,k))
        match.sources=list(dict.fromkeys(match.sources+a.sources))
        for x in a.oa:
            if x not in match.oa: match.oa.append(x)
    return out

class Engine:
    def __init__(self, root, email='', keys=None, client=None):
        self.root=Path(root); self.root.mkdir(parents=True,exist_ok=True)
        self.email=email.strip(); self.keys=keys or {}; self.errors=[]
        self.client=client or httpx.Client(timeout=35,follow_redirects=True,headers={'User-Agent':f'LiteratureNexus/1.0 ({self.email or "research tool"})'})
    def close(self): self.client.close()
    def log(self,event,**kw):
        with (self.root/'events.jsonl').open('a',encoding='utf8') as f: f.write(json.dumps({'utc':time.strftime('%Y-%m-%dT%H:%M:%SZ',time.gmtime()),'event':event,**kw},ensure_ascii=False)+'\n')
    def get(self,url,params=None):
        for attempt in range(3):
            try:
                r=self.client.get(url,params=params)
                if r.status_code in (429,500,502,503,504) and attempt<2:
                    try: delay=min(30,max(1,float(r.headers.get('Retry-After',2**attempt))))
                    except ValueError: delay=2**attempt
                    time.sleep(delay); continue
                r.raise_for_status(); return r
            except httpx.TransportError:
                if attempt==2: raise
                time.sleep(2**attempt)
        raise RuntimeError('request failed')
    def safe(self,source,fn):
        try: return fn()
        except Exception as e:
            # Do not log URLs containing API keys.
            msg=f'{source}: {type(e).__name__}'+(f' HTTP {e.response.status_code}' if isinstance(e,httpx.HTTPStatusError) else '')
            self.errors.append(msg); self.log('error',source=source,message=msg); return []
    def epmc(self,q,n):
        j=self.get('https://www.ebi.ac.uk/europepmc/webservices/rest/search',{'query':q,'format':'json','resultType':'core','pageSize':min(n,100)}).json()
        out=[]
        for x in j.get('resultList',{}).get('result',[]):
            a=Article(x.get('title',''),x.get('doi',''),str(x.get('pmid','')),x.get('pmcid',''),str(x.get('pubYear','')),x.get('authorString',''),x.get('journalTitle',''),['Europe PMC'])
            for u in x.get('fullTextUrlList',{}).get('fullTextUrl',[]):
                if u.get('availabilityCode')=='OA' and u.get('documentStyle')=='pdf': a.oa.append({'url':u.get('url'),'source':'Europe PMC','license':'OA reported'})
            if a.pmcid and x.get('isOpenAccess')=='Y': a.oa.append({'url':f'https://www.ebi.ac.uk/europepmc/webservices/rest/{a.pmcid}/fullTextXML','source':'Europe PMC','kind':'xml','license':'OA reported'})
            out.append(a)
        return out
    def pubmed(self,q,n):
        base='https://eutils.ncbi.nlm.nih.gov/entrez/eutils/'
        p={'db':'pubmed','retmode':'json','term':q,'retmax':n,'tool':'literature_nexus'}
        if self.email: p['email']=self.email
        if self.keys.get('ncbi'): p['api_key']=self.keys['ncbi']
        ids=self.get(base+'esearch.fcgi',p).json().get('esearchresult',{}).get('idlist',[])
        if not ids:return []
        time.sleep(.35)
        p.pop('term');p.pop('retmax');p['id']=','.join(ids)
        j=self.get(base+'esummary.fcgi',p).json()['result']; out=[]
        for i in ids:
            x=j[i]; ident={v['idtype']:v['value'] for v in x.get('articleids',[])}
            out.append(Article(x.get('title',''),ident.get('doi',''),i,ident.get('pmc',''),x.get('pubdate','')[:4],'; '.join(v['name'] for v in x.get('authors',[])),x.get('fulljournalname',''),['PubMed']))
        return out
    def crossref_item(self,x):
        return Article((x.get('title') or [''])[0],x.get('DOI',''),year=str((x.get('published',{}).get('date-parts') or [['']])[0][0]),authors='; '.join(' '.join(filter(None,[a.get('given'),a.get('family')])) for a in x.get('author',[])),journal=(x.get('container-title') or [''])[0],sources=['Crossref'])
    def crossref(self,q,n):
        p={'query.bibliographic':q,'rows':n}
        if self.email:p['mailto']=self.email
        return [self.crossref_item(x) for x in self.get('https://api.crossref.org/works',p).json()['message']['items']]
    def openalex(self,q,n):
        p={'search':q,'per-page':min(n,100)}
        if self.keys.get('openalex'):p['api_key']=self.keys['openalex']
        out=[]
        for x in self.get('https://api.openalex.org/works',p).json()['results']:
            loc=x.get('best_oa_location') or {}; ids=x.get('ids') or {}; journal=((x.get('primary_location') or {}).get('source') or {}).get('display_name','')
            a=Article(x.get('display_name') or '',ids.get('doi') or '',(ids.get('pmid') or '').split('/')[-1],(ids.get('pmcid') or '').split('/')[-1],str(x.get('publication_year') or ''),'; '.join(y['author']['display_name'] for y in x.get('authorships',[])),journal,['OpenAlex'])
            if loc.get('is_oa') and loc.get('pdf_url'):a.oa.append({'url':loc['pdf_url'],'source':'OpenAlex','license':loc.get('license') or 'OA reported'})
            out.append(a)
        return out
    def semantic(self,q,n):
        p={'query':q,'limit':min(n,100),'fields':'title,authors,year,externalIds,journal,openAccessPdf'}
        url='https://api.semanticscholar.org/graph/v1/paper/search'
        # Optional key is set only on this request, never on other hosts.
        if self.keys.get('semantic'):
            r=self.client.get(url,params=p,headers={'x-api-key':self.keys['semantic']});r.raise_for_status();j=r.json()
        else:j=self.get(url,p).json()
        out=[]
        for x in j.get('data',[]):
            ids=x.get('externalIds') or {}; pdf=x.get('openAccessPdf') or {}
            a=Article(x.get('title') or '',ids.get('DOI',''),str(ids.get('PubMed','')),str(ids.get('PubMedCentral','')),str(x.get('year') or ''),'; '.join(y['name'] for y in x.get('authors',[])),(x.get('journal') or {}).get('name',''),['Semantic Scholar'])
            if pdf.get('url') and pdf.get('status') in ('GOLD','GREEN','HYBRID','BRONZE'):a.oa.append({'url':pdf['url'],'source':'Semantic Scholar','license':pdf.get('license') or 'OA reported'})
            out.append(a)
        return out
    def unpaywall(self,a):
        if not a.doi or not self.email:return []
        j=self.get('https://api.unpaywall.org/v2/'+quote(a.doi,safe='/'),{'email':self.email}).json()
        if j.get('is_oa'):
            for x in j.get('oa_locations',[]):
                if x.get('url_for_pdf'):a.oa.append({'url':x['url_for_pdf'],'source':'Unpaywall','license':x.get('license') or 'OA reported'})
        return [a]
    def search(self,q,n,sources):
        records=[]
        for name,fn in [('PubMed',self.pubmed),('Europe PMC',self.epmc),('Crossref',self.crossref),('OpenAlex',self.openalex),('Semantic Scholar',self.semantic)]:
            if name in sources:
                hits=self.safe(name,lambda:fn(q,n));records.extend(hits);self.log('search',source=name,query=q,count=len(hits),limit=n)
        return merge(records)
    def verify(self,a):
        if a.doi:
            r=self.safe('Crossref verification',lambda:[self.crossref_item(self.get('https://api.crossref.org/works/'+quote(a.doi,safe='/')).json()['message'])])
            if r:
                from difflib import SequenceMatcher
                score=SequenceMatcher(None,title_key(a.title),title_key(r[0].title)).ratio() if a.title else 1
                a.verification='DOI resolved; title matched' if score>=.85 else 'DOI resolved; title discrepancy — review'
                if score>=.85:
                    for k in ['title','year','authors','journal']:
                        if not getattr(a,k):setattr(a,k,getattr(r[0],k))
                return a
        if a.pmid or a.pmcid:
            token=f'EXT_ID:{a.pmid} AND SRC:MED' if a.pmid else f'PMCID:{a.pmcid}'
            r=self.safe('Europe PMC verification',lambda:self.epmc(token,5))
            if r:
                from difflib import SequenceMatcher
                exact=next((b for b in r if (a.pmid and b.pmid==a.pmid) or (a.pmcid and b.pmcid==a.pmcid)),None)
                if exact:
                    score=SequenceMatcher(None,title_key(a.title),title_key(exact.title)).ratio() if a.title else 1
                    a.verification='Identifier resolved; title matched' if score>=.85 else 'Identifier resolved; title discrepancy — review'
                    if score>=.85: merge([a,exact])
                    return a
        a.verification='unresolved; manual review';return a
    def enrich(self,a,sources):
        if 'Europe PMC' in sources and (a.doi or a.pmid or a.pmcid):
            q=f'DOI:"{a.doi}"' if a.doi else (f'EXT_ID:{a.pmid} AND SRC:MED' if a.pmid else f'PMCID:{a.pmcid}')
            for b in self.safe('Europe PMC lookup',lambda:self.epmc(q,5)):
                if (a.doi and a.doi==b.doi) or (a.pmid and a.pmid==b.pmid) or (a.pmcid and a.pmcid==b.pmcid): merge([a,b])
        if 'Unpaywall' in sources:self.safe('Unpaywall',lambda:self.unpaywall(a))
        return a
    def save_url(self,url,path,kind,max_bytes=100*1024*1024):
        if not url or urlparse(url).scheme not in ('http','https'):raise ValueError('invalid URL')
        path.parent.mkdir(parents=True,exist_ok=True); tmp=path.with_suffix(path.suffix+'.part')
        try:
            with self.client.stream('GET',url) as r:
                r.raise_for_status(); total=0
                with tmp.open('wb') as f:
                    for chunk in r.iter_bytes():
                        total+=len(chunk)
                        if total>max_bytes:raise ValueError('size limit')
                        f.write(chunk)
                final=str(r.url)
            with tmp.open('rb') as f:head=f.read(1024)
            if kind=='pdf' and b'%PDF-' not in head:raise ValueError('not PDF')
            if kind=='zip' and not head.startswith(b'PK'):raise ValueError('not ZIP')
            tmp.replace(path)
            return {'file':str(path.relative_to(self.root)),'sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'url':url,'final_url':final,'bytes':total}
        finally:tmp.unlink(missing_ok=True)
    def retrieve(self,a,pdf=True,supp=True):
        key=hashlib.sha256((a.doi or a.pmid or a.pmcid or a.title).encode()).hexdigest()[:16]; result=[]
        if 'discrepancy' in a.verification:return [{'kind':'all','status':'blocked: identifier discrepancy'}]
        if pdf:
            for x in a.oa:
                if x.get('kind')=='xml':continue
                r=self.safe('PDF download',lambda:[self.save_url(x['url'],self.root/'pdfs'/f'{key}.pdf','pdf')])
                if r:result.append({'kind':'pdf','status':'downloaded; content identity not checked','license':x.get('license'),'source':x.get('source'),**r[0]});break
            else:result.append({'kind':'pdf','status':'no accessible OA PDF retrieved'})
        if supp:
            if a.pmcid and any(x.get('kind')=='xml' for x in a.oa):
                url=f'https://www.ebi.ac.uk/europepmc/webservices/rest/{a.pmcid}/supplementaryFiles'
                r=self.safe('supplement download',lambda:[self.save_url(url,self.root/'supplements'/f'{key}.zip','zip')])
                if r:result.append({'kind':'supplement','status':'downloaded','source':'Europe PMC','license':'check individual files',**r[0]})
                else:result.append({'kind':'supplement','status':'not retrieved'})
            else:result.append({'kind':'supplement','status':'no confirmed OA PMC record'})
        for x in result:self.log('retrieval',doi=a.doi,pmid=a.pmid,**x)
        return result

def exports(root,articles,downloads):
    root=Path(root);root.mkdir(exist_ok=True,parents=True)
    wb=Workbook(); ws=wb.active;ws.title='References'
    fields=['title','doi','pmid','pmcid','year','authors','journal','sources','verification','notes','oa']
    def cell(v):
        v=ILLEGAL_CHARACTERS_RE.sub('',str(v or ''))[:32000]
        return "'"+v if v.startswith(('=','+','-','@')) else v
    ws.append(fields)
    for a in articles:ws.append([cell(getattr(a,k)) for k in fields])
    ds=wb.create_sheet('Downloads');keys=['doi','pmid','title','kind','status','source','license','file','url','final_url','sha256','bytes'];ds.append(keys)
    for d in downloads:ds.append([cell(d.get(k)) for k in keys])
    for s in wb:
        s.freeze_panes='A2';s.auto_filter.ref=s.dimensions
        for col in s.columns:s.column_dimensions[col[0].column_letter].width= min(65,max(16,len(str(col[0].value))+4))
    wb.save(root/'metadata.xlsx')
    def bib(s):return str(s or '').replace('\\',r'\textbackslash{}').replace('{',r'\{').replace('}',r'\}').replace('\n',' ')
    with (root/'references.bib').open('w',encoding='utf8') as f:
        for i,a in enumerate(articles):
            f.write('@article{nexus'+str(i+1)+',\n'+',\n'.join('  '+k+' = {'+bib(v)+'}' for k,v in [('title',a.title),('author',a.authors.replace('; ',' and ')),('year',a.year),('journal',a.journal),('doi',a.doi)] if v)+'\n}\n')
    (root/'references.json').write_text(json.dumps([asdict(a) for a in articles],indent=2,ensure_ascii=False),encoding='utf8')
