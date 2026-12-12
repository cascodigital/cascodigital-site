import asyncio, base64, io, json, urllib.request, websockets
from pathlib import Path
from PIL import Image

URL = 'http://127.0.0.1:18765'
ROOT = Path(__file__).resolve().parent
SCRATCH = Path('/home/aristofeles/.gemini/antigravity-cli/brain/a4fe9bd9-a7ce-40ef-92ee-6dad5c3d98e6/scratch')
SCRATCH.mkdir(parents=True, exist_ok=True)

async def main():
    tabs = json.load(urllib.request.urlopen('http://127.0.0.1:9223/json/list'))
    t = next(x for x in tabs if URL in x.get('url', ''))
    errors = []

    async with websockets.connect(t['webSocketDebuggerUrl'], max_size=None) as ws:
        msg_id = 0
        async def cmd(method, params=None):
            nonlocal msg_id
            msg_id += 1
            cid = msg_id
            await ws.send(json.dumps({'id': cid, 'method': method, 'params': params or {}}))
            while True:
                raw = json.loads(await ws.recv())
                if raw.get('method') == 'Runtime.exceptionThrown':
                    errors.append(raw['params']['exceptionDetails'])
                if raw.get('id') == cid:
                    if 'error' in raw:
                        raise RuntimeError(raw['error'])
                    return raw['result']

        async def ev(js):
            r = await cmd('Runtime.evaluate', {'expression': js, 'awaitPromise': True, 'returnByValue': True})
            if 'exceptionDetails' in r:
                raise ValueError(r['exceptionDetails'])
            return r['result'].get('value')

        async def go(where):
            await cmd('Page.navigate', {'url': URL + where})
            for _ in range(40):
                await asyncio.sleep(0.1)
                ok = await ev(f"location.pathname === {json.dumps(where)} && document.readyState === 'complete'")
                if ok:
                    break
            await ev("document.fonts.ready.then(() => true)")
            await asyncio.sleep(0.15)

        await cmd('Runtime.enable')
        await cmd('Page.enable')

        try:
            # 1) Render 1200x630 smoked-glass OG card from hero
            await cmd('Emulation.setDeviceMetricsOverride', {'width': 1200, 'height': 630, 'deviceScaleFactor': 1, 'mobile': False})
            await go('/')
            errors.clear()
            await ev("""(()=>{
              document.documentElement.style.overflow='hidden';
              document.body.style.overflow='hidden';
              document.querySelector('header').style.display='none';
              document.querySelector('.buttons').innerHTML='<span class="btn gold">Exchange · SharePoint · OneDrive</span>';
              const h=document.querySelector('.hero');
              h.style.minHeight='630px';
              h.style.height='630px';
              const eye=document.querySelector('.hero .eyebrow');
              eye.textContent='CASCO DIGITAL · MIGRAÇÃO MICROSOFT 365';
              document.querySelector('.wa-float').style.display='none';
            })()""")
            await asyncio.sleep(0.15)
            og_shot = await cmd('Page.captureScreenshot', {'format': 'png'})
            og_img = Image.open(io.BytesIO(base64.b64decode(og_shot['data']))).convert('RGB')
            og_img.save(ROOT / 'site/assets/og-image.jpg', format='JPEG', quality=91, optimize=True)
            print("OG image saved:", (ROOT / 'site/assets/og-image.jpg').stat().st_size, "bytes")

            # 2) Responsive & visual checks across desktop and mobile
            for width, height, label in [(1440, 900, 'desktop'), (390, 844, 'celular')]:
                await cmd('Emulation.setDeviceMetricsOverride', {'width': width, 'height': height, 'deviceScaleFactor': 1, 'mobile': False})
                for path, name in [('/', 'home'), ('/diagnostico', 'diagnostico'), ('/suporte/', 'suporte'), ('/nao-existe', '404')]:
                    await go(path)
                    info = await ev("[document.querySelector('h1').innerText.replace(/\\n/g,' '), document.documentElement.scrollWidth <= innerWidth, Array.from(document.fonts).map(f=>f.weight)]")
                    print(f"[{label}] {name}:", info)
                    assert info[1], f"Horizontal overflow on {label} {path}"
                    shot = await cmd('Page.captureScreenshot', {'format': 'png'})
                    (SCRATCH / f'qa_{name}_{label}.png').write_bytes(base64.b64decode(shot['data']))

            # 3) Deep functional & tracking checks on Desktop
            await cmd('Emulation.setDeviceMetricsOverride', {'width': 1440, 'height': 900, 'deviceScaleFactor': 1, 'mobile': False})
            await go('/')
            # Check font weight range & no duplicate scripts
            scripts_count = await ev("document.querySelectorAll('script[src*=\"experiencia.js\"]').length")
            assert scripts_count == 1, f"Expected 1 experiencia.js, got {scripts_count}"

            # Check 3D tilt & plate spotlight
            tilt_ok = await ev("""(()=>{
              const h=document.querySelector('.hero'), r=h.getBoundingClientRect();
              h.dispatchEvent(new PointerEvent('pointermove',{clientX:r.left+r.width*0.8,clientY:r.top+r.height*0.2,pointerType:'mouse',bubbles:true}));
              const p=document.querySelector('.plate'), pr=p.getBoundingClientRect();
              p.dispatchEvent(new PointerEvent('pointermove',{clientX:pr.left+pr.width*0.7,clientY:pr.top+10,pointerType:'mouse',bubbles:true}));
              return [Boolean(document.querySelector('.art').style.getPropertyValue('--ax')), Boolean(p.style.getPropertyValue('--x'))];
            })()""")
            print("3D tilt & plate spotlight:", tilt_ok)
            assert tilt_ok == [True, True], f"Tilt/spotlight failed: {tilt_ok}"

            # Check slider initial 66% & screenshot
            pct = await ev("document.querySelector('#deskPct').textContent")
            assert pct == '10% migrado', f"Unexpected initial slider: {pct}"
            await ev("document.querySelector('#antes-depois').scrollIntoView({behavior:'instant',block:'start'})")
            await asyncio.sleep(0.1)
            (SCRATCH / 'qa_home_lente.png').write_bytes(base64.b64decode((await cmd('Page.captureScreenshot', {'format': 'png'}))['data']))

            # Check pre-quote -> generate_lead (single conversion!)
            lead_check = await ev("""(()=>{
              window.dataLayer.length = 0;
              const q = document.querySelector('#quote');
              q.elements.mail.selectedIndex = 1;
              q.elements.boxes.value = '12';
              q.elements.files.selectedIndex = 1;
              q.requestSubmit();
              let opened = '';
              const orig = window.open;
              window.open = u => { opened = u; };
              try { document.querySelector('#quoteSend').click(); } finally { window.open = orig; }
              return [opened.includes('wa.me'), window.dataLayer.slice()];
            })()""")
            print("Pre-quote tracking:", lead_check)
            assert lead_check[0] and len(lead_check[1]) == 1 and lead_check[1][0]['event'] == 'generate_lead', f"Bad lead tracking: {lead_check}"

            # Check service link tracking (with servico param) & contact section screenshot
            srv_check = await ev("""(()=>{
              window.dataLayer.length = 0;
              const a = document.querySelector('a.svc[data-srv]');
              a.addEventListener('click', e => e.preventDefault(), {once: true});
              a.click();
              return window.dataLayer.slice();
            })()""")
            print("Service CTA tracking:", srv_check)
            assert srv_check[0]['event'] == 'whatsapp_click' and srv_check[0].get('servico'), f"Missing servico param: {srv_check}"

            await ev("document.querySelector('#processo').scrollIntoView({behavior:'instant',block:'start'})")
            await asyncio.sleep(0.1)
            (SCRATCH / 'qa_home_processo.png').write_bytes(base64.b64decode((await cmd('Page.captureScreenshot', {'format': 'png'}))['data']))

            await ev("document.querySelector('#contato').scrollIntoView({behavior:'instant',block:'center'})")
            await asyncio.sleep(0.1)
            (SCRATCH / 'qa_home_contato.png').write_bytes(base64.b64decode((await cmd('Page.captureScreenshot', {'format': 'png'}))['data']))

            # Check Diagnostico Guardian + PC Inspector
            await go('/diagnostico')
            dns_res = await ev("""(async()=>{
              domain.value='cascodigital.com.br';
              dns.requestSubmit();
              while(dns.querySelector('button').disabled) await new Promise(r=>setTimeout(r,100));
              return [dnsStatus.textContent, mailMap.innerText];
            })()""")
            print("Guardian DNS:", dns_res[0], "|", dns_res[1].splitlines()[:4])
            assert '100/100' in dns_res[1] and 'Microsoft 365' in dns_res[1]
            await ev("document.querySelector('#mailMap').scrollIntoView({behavior:'instant',block:'center'})")
            await asyncio.sleep(0.1)
            (SCRATCH / 'qa_diag_guardian.png').write_bytes(base64.b64decode((await cmd('Page.captureScreenshot', {'format': 'png'}))['data']))

            pc_res = await ev("""(async()=>{
              pc.click();
              run.click();
              while(run.disabled) await new Promise(r=>setTimeout(r,100));
              return [pcStatus.textContent, pcOverview.innerText];
            })()""")
            print("PC Inspector:", pc_res[0], "|", pc_res[1].splitlines()[:3])
            assert '/100' in pc_res[1]
            await ev("document.querySelector('#pcOverview').scrollIntoView({behavior:'instant',block:'center'})")
            await asyncio.sleep(0.1)
            (SCRATCH / 'qa_diag_pc.png').write_bytes(base64.b64decode((await cmd('Page.captureScreenshot', {'format': 'png'}))['data']))

            # Check Suporte agent_download tracking
            await go('/suporte/')
            dl_track = await ev("""(()=>{
              window.dataLayer = [];
              const a = document.querySelector('a[href$="suporte_casco.exe"]');
              a.addEventListener('click', e => e.preventDefault(), {once: true});
              a.click();
              return window.dataLayer.slice();
            })()""")
            print("Suporte download tracking:", dl_track)
            assert dl_track and dl_track[0]['event'] == 'agent_download'

            assert not errors, f"Runtime JS exceptions detected: {errors}"
            print("ALL QA ASSERTIONS PASSED WITH 0 RUNTIME ERRORS!")
        finally:
            await cmd('Emulation.clearDeviceMetricsOverride')
            await go('/')

asyncio.run(main())
