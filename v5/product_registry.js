/* =========================================================
   신상품 / 개선상품 구분

   생명보험협회 공시의 '판매일자'는 최초 출시일이 아니라
   마지막 개선(개정) 시행일이라, 기존 상품을 개선해도 그달 신상품처럼 보인다.
   그래서 아래 순서로 구분한다.

   1) 상품 이력(v5/history/klia_products.json)에
      같은 회사·같은 상품명이 대상월 이전 판매일자로 있으면 → 개선
   2) 상품명 안 개정코드(예: (2601) = 26년 1월)가 대상월보다 이르면 → 개선(개정코드)
   3) 개정코드만 다른 같은 상품(예: (2605)→(2612))이 이력에 있으면 → 개정(버전 변경)
   3-2) 1종·2종·간편심사형 등 형태만 다른 같은 상품군이 이력에 있으면 → 개선
   4) 그 외 → 신상품

   매 실행마다 13개 공시 파일 전체 상품을 이력에 더해(가장 이른 판매일자 유지)
   다음 달부터는 더 정확해진다.
========================================================= */

const fs = require('fs');
const path = require('path');

const REGISTRY_FILE = path.join(__dirname, 'history', 'klia_products.json');

function clean(v) { return String(v ?? '').replace(/\s+/g, ' ').trim(); }
function norm(v) {
  return clean(v).toLowerCase().replace(/[\s\(\)\[\]\{\}·ㆍ\-_,.\/\\:：'"“”‘’]/g, '');
}
const CODE_RE = /\((2\d)(0[1-9]|1[0-2])\)/;
function baseName(name) { return norm(String(name).replace(new RegExp(CODE_RE.source, 'g'), '')); }
// 상품군: 괄호 안 구분(1종·간편심사형·해약환급금…·개정코드)과 '무배당'을 뺀 이름
function familyName(name) {
  let t = String(name);
  for (let i = 0; i < 3; i++) t = t.replace(/\([^()]*\)/g, '');
  return norm(t.replace(/\[[^\]]*\]/g, '').replace(/무배당|\(무\)/g, ''));
}
const fkey = (co, nm) => `${norm(co)}|${familyName(nm)}`;
const key = (co, nm) => `${norm(co)}|${norm(nm)}`;
const bkey = (co, nm) => `${norm(co)}|${baseName(nm)}`;

function loadRegistry() {
  try { return JSON.parse(fs.readFileSync(REGISTRY_FILE, 'utf8')); }
  catch { return { products: {}, bases: {}, families: {} }; }
}

function classify(reg, company, name, targetMonth) {
  const monthStart = `${targetMonth}-01`;
  const d = reg.products[key(company, name)];
  if (d && d < monthStart) {
    return { type: '개선', reason: `이전 공시 판매일자 ${d}` };
  }
  const m = String(name).match(CODE_RE);
  if (m) {
    const code = `20${m[1]}-${m[2]}`;
    if (code < targetMonth) return { type: '개선', reason: `상품명 개정코드 (${m[1]}${m[2]}) = ${code} 상품` };
  }
  const b = reg.bases[bkey(company, name)];
  if (b && b < monthStart) {
    return { type: '개정', reason: `같은 상품의 이전 버전 판매일자 ${b}` };
  }
  const f = (reg.families || {})[fkey(company, name)];
  if (f && f < monthStart) {
    return { type: '개선', reason: `같은 상품군(1종·2종 등 다른 형태)의 이전 공시 판매일자 ${f}` };
  }
  return { type: '신상품', reason: '이전 공시 이력 없음' };
}

function updateRegistry(reg, rows, today) {
  let added = 0;
  for (const r of rows) {
    const co = r.보험회사명, nm = r.상품명, d = r.판매일자;
    if (!co || !nm || !/^\d{4}-\d{2}-\d{2}$/.test(d || '')) continue;
    const k = key(co, nm), b = bkey(co, nm);
    if (!reg.products[k]) added++;
    if (!reg.products[k] || d < reg.products[k]) reg.products[k] = d;
    if (!reg.bases[b] || d < reg.bases[b]) reg.bases[b] = d;
    reg.families = reg.families || {};
    const f = fkey(co, nm);
    if (!reg.families[f] || d < reg.families[f]) reg.families[f] = d;
  }
  reg.updated = today;
  fs.mkdirSync(path.dirname(REGISTRY_FILE), { recursive: true });
  fs.writeFileSync(REGISTRY_FILE, JSON.stringify(reg));
  return added;
}

module.exports = { loadRegistry, classify, updateRegistry, familyName, REGISTRY_FILE };
