// Arma index.html: cifra la página (.src/partitura.html + imágenes) con la llave del servidor (.content-key)
// y la mete en la pantalla de entrada (gate.html). Uso: node build.mjs
import { readFileSync, writeFileSync } from 'node:fs';
import { webcrypto as C } from 'node:crypto';
const API = readFileSync(new URL('./api-url.txt', import.meta.url), 'utf8').trim();
const KEY = readFileSync(new URL('./.content-key', import.meta.url), 'utf8').trim();
const dir = new URL('./.src/', import.meta.url).pathname;
let body = readFileSync(dir + 'partitura.html', 'utf8').replace(/__API__/g, API);
const mime = { jpg: 'image/jpeg', png: 'image/png' };
const uri = p => `data:${mime[p.split('.').pop()]};base64,${readFileSync(dir + p).toString('base64')}`;
body = body.replace(/src="(img\/[\w.\/-]+\.(?:jpg|png))"/g, (m, p) => `src="${uri(p)}"`);
const umg = {};
for (const f of ['karolg','anitta','jbalvin','yatra','greeicy','fonsi','feid','lauana','juanes','afernandez','aitana','badgyal','arrolladora','santosbravos','alvarodiaz','llane','thewarning','camila','anasof','coreanera','tiare','sofiamonroy','kevinaguilar','freekids','brillo','agris','samurai','oliviawald']) umg[f] = uri(`img/umg/${f}.jpg`);
const n = (body.match(/src="img\/umg\/\$\{f\}\.jpg"/g) || []).length;
if (n !== 2) throw new Error('Esperaba 2 imágenes dinámicas, hay ' + n);
body = body.replace(/src="img\/umg\/\$\{f\}\.jpg"/g, 'src="${window.__U[f]}"');
body = `<script>window.__U=${JSON.stringify(umg)}</script>` + body;
if (/src="img\//.test(body)) throw new Error('Quedó una imagen sin incrustar');
const page = `<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="robots" content="noindex,nofollow">${body}</html>`;
const enc = new TextEncoder(), ITER = 1000;
const salt = C.getRandomValues(new Uint8Array(16)), iv = C.getRandomValues(new Uint8Array(12));
const k0 = await C.subtle.importKey('raw', enc.encode(KEY), 'PBKDF2', false, ['deriveKey']);
const key = await C.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: ITER, hash: 'SHA-256' }, k0, { name: 'AES-GCM', length: 256 }, false, ['encrypt']);
const ct = new Uint8Array(await C.subtle.encrypt({ name: 'AES-GCM', iv }, key, enc.encode(page)));
const b64 = u => Buffer.from(u).toString('base64');
const gate = readFileSync(new URL('./gate.html', import.meta.url), 'utf8')
  .replace("'__API__'", JSON.stringify(API)).replace("'__S__'", `'${b64(salt)}'`).replace("'__V__'", `'${b64(iv)}'`).replace("'__D__'", `'${b64(ct)}'`).replace('__N__', String(ITER));
writeFileSync(new URL('./index.html', import.meta.url), gate);
console.log('index.html listo:', (gate.length / 1024).toFixed(0), 'KB');
