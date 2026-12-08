import httpx
from nexus.core import Article, Engine, merge, exports
from nexus.seeds import seeds
from openpyxl import load_workbook

def test_merge():
    a=Article('Title','https://doi.org/10.1234/ABC',sources=['one']);b=Article('Title','10.1234/abc',pmid='123',sources=['two'])
    assert len(merge([a,b]))==1 and a.pmid=='123' and a.sources==['one','two']
    assert len(merge([a,Article('Title','10.1234/other')]))==2

def test_verify(tmp_path):
    def handler(r):return httpx.Response(200,json={'message':{'title':['Correct title'],'DOI':'10.1234/x'}})
    e=Engine(tmp_path,client=httpx.Client(transport=httpx.MockTransport(handler)))
    assert 'matched' in e.verify(Article('Correct title','10.1234/x')).verification
    assert 'discrepancy' in e.verify(Article('Wrong unrelated text','10.1234/x')).verification
    e.close()

def test_download(tmp_path):
    def handler(r):return httpx.Response(200,content=b'%PDF-1.4\nexample' if r.url.path=='/pdf' else b'<html>login</html>')
    e=Engine(tmp_path,client=httpx.Client(transport=httpx.MockTransport(handler)))
    a=Article('test','10.1234/x',oa=[{'url':'https://example.org/html'},{'url':'https://example.org/pdf'}])
    result=e.retrieve(a,supp=False)
    assert result[0]['status'].startswith('downloaded') and len(result[0]['sha256'])==64
    assert len(list(tmp_path.rglob('*.pdf')))==1
    e.close()

def test_exports(tmp_path):
    exports(tmp_path,[Article('=1+1','10.1234/test')],[])
    assert load_workbook(tmp_path/'metadata.xlsx').active['A2'].data_type=='s'
    assert '@article' in (tmp_path/'references.bib').read_text()
    assert len(seeds())>=30

def test_epmc(tmp_path):
    def handler(r):return httpx.Response(200,json={'resultList':{'result':[{'title':'Test','doi':'10.1234/a','pmcid':'PMC123','isOpenAccess':'Y','fullTextUrlList':{'fullTextUrl':[{'availabilityCode':'OA','documentStyle':'pdf','url':'https://example.org/pdf'}]}}]}})
    e=Engine(tmp_path,client=httpx.Client(transport=httpx.MockTransport(handler)))
    a=e.epmc('test',5)[0];assert len(a.oa)==2
    e.close()
