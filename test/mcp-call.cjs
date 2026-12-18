// Cliente MCP mínimo por stdio para probar el servidor.
// Uso: node mcp-call.cjs calls.json   (arreglo [{name, arguments}]; name "list" lista herramientas)
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const exe = process.env.MSP_EXE || path.join(__dirname, '..', 'bin', 'Release', 'net10.0-windows', 'MsProjectMcp.exe');
const calls = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const maxChars = +(process.env.MAXC || 3000);
const p = spawn(exe, [], { stdio: ['pipe', 'pipe', 'inherit'] });
let buf = '', id = 0; const pending = new Map();
p.stdout.on('data', d => {
  buf += d.toString('utf8'); let i;
  while ((i = buf.indexOf('\n')) >= 0) {
    const line = buf.slice(0, i).trim(); buf = buf.slice(i + 1);
    if (!line) continue;
    const m = JSON.parse(line); if (m.id && pending.has(m.id)) { pending.get(m.id)(m); pending.delete(m.id); }
  }
});
const send = (method, params) => new Promise(r => { const mid = ++id; pending.set(mid, r); p.stdin.write(JSON.stringify({ jsonrpc: '2.0', id: mid, method, params }) + '\n'); });
(async () => {
  await send('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'test', version: '1' } });
  p.stdin.write(JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }) + '\n');
  for (const c of calls) {
    const t0 = Date.now();
    if (c.name === 'list') { const r = await send('tools/list', {}); console.log('TOOLS', r.result.tools.length, r.result.tools.map(t => t.name).join(', ')); continue; }
    const r = await send('tools/call', { name: c.name, arguments: c.arguments || {} });
    const txt = r.error ? JSON.stringify(r.error) : (r.result.content || []).map(x => x.text).join('\n');
    if (c.save) fs.writeFileSync(c.save, txt);
    console.log(`\n=== ${c.name} (${Date.now() - t0} ms)\n` + txt.slice(0, c.max || maxChars));
  }
  p.stdin.end(); setTimeout(() => process.exit(0), 300);
})();
