// usage: node cdp.mjs <port> "<expr>" [shot.png] [cssSelectorToClip]
const [,, port, expr, shot, sel] = process.argv;
const list = await (await fetch(`http://localhost:${port}/json`)).json();
const ws = new WebSocket(list.find(t => t.url.startsWith('app://')).webSocketDebuggerUrl);
let id = 0; const pend = {};
ws.onmessage = e => { const m = JSON.parse(e.data); pend[m.id]?.(m); };
const call = (method, params = {}) => new Promise(r => { pend[++id] = r; ws.send(JSON.stringify({ id, method, params })); });
await new Promise(r => ws.onopen = r);
await call('Page.bringToFront');
const r = await call('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
if (process.env.KEY) { await new Promise(r => setTimeout(r, 300)); for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: process.env.KEY, code: process.env.KEY, windowsVirtualKeyCode: process.env.KEY === 'Enter' ? 13 : 27, text: process.env.KEY === 'Enter' ? '\r' : undefined }); await new Promise(r => setTimeout(r, 800)); }
console.log(JSON.stringify(r.result?.result?.value ?? r.result?.exceptionDetails ?? r.result));
if (shot) {
  await new Promise(r => setTimeout(r, 900));
  let clip;
  if (sel) {
    const b = await call('Runtime.evaluate', { expression: `(()=>{const e=document.querySelector(${JSON.stringify(sel)}); if(!e) return null; const r=e.getBoundingClientRect(); return {x:r.x,y:r.y,width:r.width,height:r.height}})()`, returnByValue: true });
    const v = b.result?.result?.value; if (v) clip = { ...v, scale: 1 };
  }
  const s = await call('Page.captureScreenshot', { format: 'png', ...(clip ? { clip } : {}) });
  (await import('fs')).writeFileSync(shot, Buffer.from(s.result.data, 'base64'));
}
process.exit(0);
