// Cloudflare Worker — set three encrypted environment secrets in Settings → Variables.
// TELEGRAM_WEBHOOK_SECRET, GAS_WEBHOOK_SECRET, GAS_WEBAPP_URL
export default {
  async fetch(request, env) {
    if (request.method !== 'POST') return new Response('Not found', {status:404});
    const incoming=request.headers.get('X-Telegram-Bot-Api-Secret-Token')||'';
    if (!env.TELEGRAM_WEBHOOK_SECRET || incoming!==env.TELEGRAM_WEBHOOK_SECRET)
      return new Response('Forbidden',{status:403});
    if (!env.GAS_WEBAPP_URL?.startsWith('https://script.google.com/macros/s/') || !env.GAS_WEBHOOK_SECRET)
      return new Response('Configuration error',{status:500});
    let update;
    try { update=await request.json(); } catch { return new Response('Invalid JSON',{status:400}); }
    try {
      const response=await fetch(env.GAS_WEBAPP_URL,{
        method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},
        body:JSON.stringify({action:'monriWebhook',secret:env.GAS_WEBHOOK_SECRET,update}),
        redirect:'follow'
      });
      if(!response.ok)return new Response('Backend unavailable',{status:502});
      const body=await response.json();
      if(body.error||body.ok!==true)return new Response('Backend error',{status:502});
      return new Response('OK',{status:200});
    } catch { return new Response('Backend unavailable',{status:502}); }
  }
};
