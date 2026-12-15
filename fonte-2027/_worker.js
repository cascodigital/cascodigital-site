// Pages advanced mode: o host antigo suporte.cascodigital.com.br (era o .46 pelo tunnel) vira redirect.
const AGENT = 'https://static.cascodigital.com.br/suporte_casco.exe';
export default {
  async fetch(req, env) {
    const u = new URL(req.url);
    if (u.hostname === 'suporte.cascodigital.com.br') {
      const to = u.pathname.toLowerCase().endsWith('.exe') ? AGENT : 'https://cascodigital.com.br/suporte/';
      return Response.redirect(to, 301);
    }
    return env.ASSETS.fetch(req);
  }
};
