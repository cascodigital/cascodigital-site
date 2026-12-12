from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit,unquote
import re,shutil
BASE=Path(__file__).resolve().parent
class Preview(SimpleHTTPRequestHandler):
 def serve(self,head=False):
  path=unquote(urlsplit(self.path).path)
  support=path.startswith('/suporte/')
  folder=BASE/('suporte' if support else 'site')
  rel=path[len('/suporte/'):] if support else path.lstrip('/')
  if not rel or rel.endswith('/'):rel+='index.html'
  if rel=='diagnostico':rel+='.'+'html'
  f=(folder/rel).resolve()
  if not f.is_relative_to(folder):return self.send_error(403)
  status=200
  if not f.is_file():f=BASE/'site/404.html';status=404
  self.send_response(status)
  self.send_header('Content-Type',self.guess_type(str(f))+('; charset=utf-8' if f.suffix=='.html' else ''))
  if f.suffix=='.html':
   data=f.read_text()
   data=re.sub(r'<script>\(function\(w,d,s,l,i\).*?</script>|<noscript>.*?</noscript>','',data,flags=re.S)
   data=data.replace('href="https://suporte.cascodigital.com.br/', 'href="/suporte/').replace('href="https://cascodigital.com.br/','href="/')
   raw=data.encode();size=len(raw)
  else:raw=None;size=f.stat().st_size
  self.send_header('Content-Length',str(size));self.send_header('Cache-Control','no-store');self.end_headers()
  if not head:
   if raw is not None:self.wfile.write(raw)
   else:
    with f.open('rb') as fp:shutil.copyfileobj(fp,self.wfile)
 def do_GET(self):self.serve()
 def do_HEAD(self):self.serve(True)
ThreadingHTTPServer(('127.0.0.1',18765),Preview).serve_forever()
