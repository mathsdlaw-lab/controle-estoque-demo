/* Testes de lógica pura — executar com: node tests/run.mjs */
import vm from 'node:vm';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const RAIZ = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

export function criarContexto() {
  const store = new Map();
  const localStorage = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => {
      if (String(v).length > 5_000_000) { const e = new Error('quota'); e.name = 'QuotaExceededError'; throw e; }
      store.set(k, String(v));
    },
    removeItem: (k) => store.delete(k),
    clear: () => store.clear(),
  };
  const ctx = {
    console: { log: console.log, error: console.error, warn: () => {} }, localStorage, TextDecoder, TextEncoder, Blob, CompressionStream, DecompressionStream, Response,
    setTimeout, clearTimeout, Date, Math, JSON, Map, Set, Number, String, Object, Array, Intl, isFinite, parseFloat, atob, btoa,
  };
  ctx.window = ctx;
  ctx.globalThis = ctx;
  ctx.self = ctx;
  vm.createContext(ctx);
  return ctx;
}

export function carregar(ctx, ...arquivos) {
  for (const rel of arquivos) {
    const p = path.join(RAIZ, rel);
    vm.runInContext(fs.readFileSync(p, 'utf8'), ctx, { filename: p });
  }
  return ctx;
}

export const espera = {
  ok(cond, msg) { if (!cond) throw new Error('esperado verdadeiro: ' + msg); },
  igual(a, b, msg) { if (a !== b) throw new Error(msg + ' → esperado ' + JSON.stringify(b) + ', recebido ' + JSON.stringify(a)); },
  perto(a, b, msg, tol = 1e-6) { if (Math.abs(a - b) > tol) throw new Error(msg + ' → esperado ~' + b + ', recebido ' + a); },
  lanca(fn, msg) { try { fn(); } catch (e) { return e; } throw new Error('esperado exceção: ' + msg); },
};

export function suite(nome, fn) { return { nome, fn }; }

export async function rodar(suites) {
  let falhas = 0, total = 0;
  for (const s of suites) {
    const ctx = carregar(criarContexto(), 'js/store.js', 'js/analytics.js', 'lib/xlsx.full.min.js', 'js/import.js');
    const casos = [];
    const t = (nome, fn) => casos.push({ nome, fn });
    try { s.fn({ ctx, t, E: ctx.Estoque, A: ctx.Analytics, I: ctx.Importar, espera }); }
    catch (e) { console.error('✗ ' + s.nome + ' (ao montar): ' + e.message); falhas++; continue; }
    for (const c of casos) {
      total++;
      try { await c.fn(); process.stdout.write('  ✓ ' + c.nome + '\n'); }
      catch (e) { falhas++; console.error('  ✗ ' + c.nome + '\n    ' + e.message); }
    }
  }
  console.log('\n' + (falhas ? '✗ ' + falhas + ' falha(s)' : '✓ tudo certo') + ' — ' + total + ' caso(s)');
  if (falhas) process.exitCode = 1;
}