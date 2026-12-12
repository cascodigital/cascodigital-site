import asyncio,base64,json,urllib.request,websockets
from pathlib import Path
url='http://127.0.0.1:18765'
out=Path.home()/'ai/outbox'
async def main():
 t=next(x for x in json.load(urllib.request.urlopen('http://127.0.0.1:9223/json/list')) if url in x['url'])
 async with websockets.connect(t['webSocketDebuggerUrl'],max_size=None) as ws:
  async def cmd(m,p={}):
   await ws.send(json.dumps(dict(id=1,method=m,params=p)))
   while True:
    r=json.loads(await ws.recv())
    if 'id' in r:return r['result']
  async def ev(js):
   r=await cmd('Runtime.evaluate',dict(expression=js,awaitPromise=True,returnByValue=True))
   if 'exceptionDetails'in r:raise ValueError(r['exceptionDetails'])
   return r['result'].get('value')
  async def go(where):
   await cmd('Page.navigate',{'url':url+where})
   for i in range(30):
    await asyncio.sleep(.1)
    if await ev("location.pathname==="+json.dumps(where)+" && document.readyState==='complete'"):break
   await ev("document.fonts.ready.then(()=>true)")
  try:
   for width,height,screen in [(1440,900,'desktop'),(390,844,'celular')]:
    await cmd('Emulation.setDeviceMetricsOverride',dict(width=width,height=height,deviceScaleFactor=1,mobile=False))
    await go('/')
    for val in (0,50,100,60):
     assert await ev(f"deskRange.value={val};deskRange.dispatchEvent(new Event('input'));deskPct.textContent")==f'{val}% migrado'
    assert await ev("document.getElementById('afterScene').innerText.includes('SharePoint')")
    async def shot(name,target):
     await ev("document.querySelector("+json.dumps(target)+").scrollIntoView({behavior:'instant',block:'center'})")
     await asyncio.sleep(.2)
     assert await ev("document.documentElement.scrollWidth<=innerWidth")
     data=await cmd('Page.captureScreenshot',{'format':'png'})
     (out/f'casco-vidro-{name}-{screen}.png').write_bytes(base64.b64decode(data['data']))
    await shot('lente','#desk')
    assert await ev("""(()=>{const f=document.querySelector('#quote');f.elements.mail.value='Google Workspace';f.elements.boxes.value=8;f.elements.files.value='Servidor do escritório';f.requestSubmit();return !quoteReview.hidden && decodeURIComponent(quoteSend.href).includes('Caixas de e-mail: 8')})()""")
    assert await ev("quoteText.value+=' (teste)';quoteText.dispatchEvent(new Event('input'));decodeURIComponent(quoteSend.href).includes('(teste)')")
    await ev("quoteEdit.click()")
    assert await ev("document.querySelector('#quote').elements.boxes.value==='8'")
    await shot('orcamento','#quote')
    await go('/diagnostico')
    info=await ev("""(async()=>{domain.value='cascodigital.com.br';dns.requestSubmit();while(dns.querySelector('button').disabled)await new Promise(r=>setTimeout(r,100));return document.querySelector('#mailMap').innerText})()""")
    assert 'Microsoft 365' in info and 'Pedir rejeição' in info,info
    await shot('raiox','#mailMap')
    assert await ev("domain.value='invalido';dns.requestSubmit();document.querySelector('#mailMap').hidden")
    print(screen,'OK')
  finally:
   await cmd('Emulation.clearDeviceMetricsOverride');await go('/');await ev("document.querySelector('#antes-depois').scrollIntoView({behavior:'instant'})");await cmd('Page.bringToFront')
asyncio.run(main())
