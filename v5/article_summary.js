/* =========================================================
   보험신보 신상품 기사 → 상품 주요특징 3줄 (규칙형, AI 미사용)

   규칙
   1) 첫 문장 "○○는 (지난 N일) [수식어] ‘상품명’을 출시했다"에서
      [수식어]를 상품 정의 한 줄로 사용
   2) '보장'이 들어간 첫 문장 → 보장내용 한 줄
   3) 전환·특징·최초·가입 가능·체증·보너스·면제·선택 순으로
      해당 단어가 들어간 첫 문장 → 차별점 한 줄
   4) 관계자 인용, 통계(에 따르면), 예시(예를 들어), 이벤트 문장 제외
   5) 문장 끝을 보고서체로 바꿈
      보장한다→보장 / 전환할 수 있도록 했다→전환 가능 / 것이 특징이다→삭제
========================================================= */

function cleanText(v) {
  return String(v || '').replace(/\s+/g, ' ').trim();
}

/* 본문에서 기사 문장만 남기기 */
function cleanBody(body) {
  let b = cleanText(body);
  b = b.replace(/\$\(function[\s\S]*$/, '');                 // 페이지 스크립트
  b = b.replace(/^.*?\[보험신보[^\]]*기자\]\s*/, '');           // 머리 바이라인
  b = b.replace(/[가-힣]{2,4}\s?기자\s+\S+@\S+.*$/, '');       // 꼬리 기자명·메일
  b = b.replace(/ⓒ\S+/g, '');
  b = b.replace(/◆\s*개발\s*배경\s*=.*?(?=◆|$)/g, ' ');       // 개발배경(통계·사회 배경) 단락
  return cleanText(b);
}

function splitSentences(text) {
  return cleanText(text)
    .replace(/◆[^=]{1,10}=/g, ' ')
    .split(/(?<=다\.)\s+|(?<=다\.)(?=[가-힣‘'“"])/)
    .map(cleanText)
    .filter(s => s.length >= 8);
}

const DROP_RE =
  /관계자|본부장|팀장|대표|“|”|"|말했다|에 따르면|예를 들어|예컨대|이벤트|상품권|한편|해약환급률은|세 남성이|세 여성이|월보험료|기준으로 보면/;

/* 문장 끝을 보고서체로 */
function toReportStyle(s) {
  let t = cleanText(s).replace(/\.$/, '');

  t = t.replace(/^(이 상품은|이 특약은|이 보험은|해당 상품은|또한|또|아울러|특히|우선|여기에|구체적으로|이에 따라|이와 함께|더불어)\s*,?\s*/, '');

  // 수식어 + "것이 특징이다"
  t = t.replace(/\s*것이 특징이다$/, '|FEAT');
  if (t.endsWith('|FEAT')) {
    t = t.slice(0, -5);
    t = t.replace(/더한$/, '더함').replace(/하는$/, '').replace(/(\S+)할 수 있도록 한$/, '$1 가능').replace(/수 있도록 한$/, '수 있도록 설계').replace(/(한|된)$/, '')
         .replace(/낮춘$/, '낮춤').replace(/넓힌$/, '넓힘').replace(/높인$/, '높임')
         .replace(/늘린$/, '늘림').replace(/담은$/, '담음').replace(/묶은$/, '결합')
         .replace(/있는$/, '있음').replace(/(는|은|인)$/, '');
    return cleanText(t);
  }

  const rules = [
    [/(\S+)할 수 있도록 했다$/, '$1 가능'],
    [/(\S+)할 수 있도록 설계했다$/, '$1 가능하도록 설계'],
    [/(\S+)할 수 있다$/, '$1 가능'],
    [/(\S+)을 수 있도록 했다$/, '$1을 수 있음'],
    [/(\S+)를 수 있도록 했다$/, '$1를 수 있음'],
    [/(\S+)ㄹ 수 있도록 했다$/, '$1 가능'],
    [/수 있도록 했다$/, '수 있음'],
    [/수 있다$/, '수 있음'],
    [/가능하다$/, '가능'],
    [/(\S+)하도록 했다$/, '$1'],
    [/(\S+)했다$/, '$1'],
    [/\s했다$/, ' 함'],
    [/(\S+)한다$/, '$1'],
    [/(\S+)된다$/, '$1'],
    [/(\S+)해준다$/, '$1'],
    [/돕는다$/, '지원'],
    [/(\S+)도록 돕는다$/, '$1도록 지원'],
    [/준다$/, '지급'],
    [/늘어난다$/, '증가'],
    [/이어진다$/, '유지'],
    [/있다$/, '있음'],
    [/없다$/, '없음'],
    [/받는다$/, '받음'],
    [/(\S+)이다$/, '$1'],
    [/다$/, '함']
  ];
  for (const [re, to] of rules) {
    if (re.test(t)) { t = t.replace(re, to); break; }
  }
  return cleanText(t);
}

/* 너무 긴 문장은 첫 절만 */
function shorten(s, max = 110) {
  if (s.length <= max) return s;
  s = s.replace(/\s*\([^)]{2,40}\)/g, '');
  if (s.length <= max) return s;
  const m = s.match(/^(.{20,}?\S+)(하며|하고|되며|으며|며)\s/);
  if (m && m[1].length <= max) return m[1].replace(/(\S+)$/, '$1');
  return s.slice(0, max - 1) + '…';
}

/* 첫 문장의 상품 수식어 */
function leadDefinition(sentences, productName) {
  for (const s of sentences.slice(0, 2)) {
    const m = s.match(/(?:은|는|이|가)\s+(?:지난\s*\d+월?\s*\d*일\s*)?(.+?)\s*[‘'"“]([^’'"”]+)[’'"”]\s*(?:을|를)\s*(?:개정\s*)?(?:출시|선보|판매)/);
    const m2 = s.match(/(?:출시|선보인)한?\s*[‘'"“]([^’'"”]+)[’'"”]\s*(?:은|는)\s+(.+)$/);
    if (!(m && m[1] && m[1].length >= 6) && m2) {
      return { text: toReportStyle(m2[2]), product: m2[1], idx: sentences.indexOf(s) };
    }
    if (m && m[1] && m[1].length >= 6) {
      let mod = cleanText(m[1]).replace(/^(지난\s*\S+\s*)/, '');
      mod = mod.replace(/더한$/, '더함').replace(/(하는|한)$/, '').replace(/할 수 있는$/, ' 가능').replace(/받을 수 있는$/, '받을 수 있음')
               .replace(/돕는$/, '지원').replace(/묶은$/, '결합').replace(/(은|는|인)$/, '');
      return { text: cleanText(mod), product: m[2], idx: sentences.indexOf(s) };
    }
  }
  return { text: '', product: productName || '' };
}

const KEY_ORDER = ['전환', '특징', '최초', '가입할 수', '가입이 가능', '가입 가능', '체증', '보너스', '납입면제', '면제', '선택',
  '간편', '미지급', '일부지급', '확대', '강화'];

function similar(a, b, th = 0.4) {
  const wa = new Set(a.split(/\s+/)), wb = new Set(b.split(/\s+/));
  let n = 0; for (const w of wa) if (wb.has(w)) n++;
  return n / Math.min(wa.size, wb.size) >= th;
}

/* 숫자 덩어리가 많은 세부 조건 문장인지 */
function numberHeavy(s) {
  return (s.match(/\d+(?:[.,]\d+)?\s*(?:%|세|년|만원|원|회|배|개|종)/g) || []).length >= 4;
}

/* 2) 보장내용 문장 고르기
   '보장'(또는 지급·제공)이 들어가고, 문장 끝이
   보장한다 / 지급한다 / 제공한다 / 것이 특징이다 / 수 있게·있도록 했다 / 수 있다 인 문장 중 점수 최고 */
const COVER_END = /(보장한다|지급한다|제공한다|보장받을 수 있다|것이 특징이다|수 있게 했다|수 있도록 했다|수 있다)\.?$/;
function pickCoverage(cands) {
  let best = null, bestScore = -99;
  cands.slice(0, 12).forEach((x, order) => {
    const s = x.s;
    if (!/보장|지급|제공/.test(s) || !COVER_END.test(s)) return;
    let sc = 0;
    if (/보장한다\.?$/.test(s)) sc += 4;
    else if (/(지급|제공)한다\.?$/.test(s)) sc += 3;
    else if (/것이 특징이다\.?$/.test(s)) sc += 2;
    else sc += 1;
    if (/^(이 상품은|이 특약은|주계약|이 보험은)/.test(s)) sc += 2;
    if (/보장/.test(s)) sc += 1;
    if (numberHeavy(s)) sc -= 3;
    if (s.length > 140) sc -= 2;
    if (/^(특약\s*\d+종|보험기간 중|계약일|가입 후)/.test(s)) sc -= 2;
    sc -= order * 0.3;                       // 앞 문장 우선
    if (sc > bestScore) { bestScore = sc; best = x; }
  });
  return best;
}

/* 3) 차별점: 키워드 순서대로, 이미 쓴 줄에 같은 키워드가 있으면 다음 키워드로 */
function pickDifferentiator(cands, bullets) {
  for (const k of KEY_ORDER) {
    if (bullets.some(b => b.includes(k.replace(/할 수|이 가능/, '')))) continue;
    const hit = cands.find(x =>
      x.s.includes(k) &&
      !numberHeavy(x.s) &&
      x.s.length <= 160 &&
      !/반면/.test(x.s) &&
      !(bullets.length >= 2 && /보장(을|를)?\s*(제공|한다)|보장한다/.test(x.s)) &&
      !bullets.some(b => similar(b, x.s, 0.3))
    );
    if (hit) return hit;
  }
  return null;
}

function extractFeatures(title, body) {
  const titleName = (cleanText(title).match(/[‘'"“]([^’'"”]+)[’'"”]/) || [])[1] || '';
  const all = splitSentences(cleanBody(body));
  const lead = leadDefinition(all, titleName);
  const bullets = [];
  const used = new Set();

  // 첫 문장(출시 발표)·'밝혔다' 문장·기존 방식 비교 문장 제외
  const cands = all.map((s, i) => ({ s, i }))
    .filter(x => x.i !== lead.idx && !DROP_RE.test(x.s) && !/밝혔다|^기존\s.*방식|반면|계획이다|계획$|^(현재|다만|한편)\s|정부는|^[가-힣A-Za-z]+(생명|라이프|손해보험)(은|는|이)\s/.test(x.s));

  // 1) 상품 정의 : 첫 문장 수식어, 없으면 "것이 특징이다" 문장
  if (lead.text) {
    bullets.push(lead.text);
  } else {
    const feat = cands.find(x => /것이 특징이다\.?$/.test(x.s) && !numberHeavy(x.s));
    if (feat) { bullets.push(toReportStyle(feat.s)); used.add(feat.i); }
  }

  // 2) 보장내용
  const cov = pickCoverage(cands.filter(x => !used.has(x.i) && !bullets.some(b => similar(b, x.s))));
  if (cov) { bullets.push(toReportStyle(cov.s)); used.add(cov.i); }

  // 3) 차별점
  const dif = pickDifferentiator(cands.filter(x => !used.has(x.i)), bullets);
  if (dif) { bullets.push(toReportStyle(dif.s)); used.add(dif.i); }

  // 모자라면 앞 문장부터 (숫자 많은 문장 제외)
  for (const x of cands) {
    if (bullets.length >= 3) break;
    if (!used.has(x.i) && !numberHeavy(x.s) && !bullets.some(b => similar(b, x.s))) {
      bullets.push(toReportStyle(x.s)); used.add(x.i);
    }
  }

  return {
    product: lead.product || titleName,
    bullets: bullets.map(b => shorten(b)).filter(Boolean).slice(0, 3)
  };
}

/* 기사 ↔ 생보협회 공시 상품 매칭 */
function normName(s) {
  return cleanText(s)
    .replace(/\(무\)|무배당|\(무배당\)|해약환급금\s*\S*지급형\S*|간편가입|간편심사형?|일반심사형?/g, '')
    .replace(/[^0-9A-Za-z가-힣]/g, '')
    .toLowerCase();
}
function normCo(s) {
  return cleanText(s).replace(/생명보험|생명|라이프|손해보험|\s/g, '').toLowerCase();
}
function matchProducts(article, productKeys) {
  const co = normCo(cleanText(article.title).split(/[,，]/)[0]);
  const pn = normName(article.productName || '');
  if (!pn || pn.length < 3) return [];
  return productKeys.filter(k => {
    const kc = normCo(k.company);
    if (!(kc.includes(co) || co.includes(kc))) return false;
    const kn = normName(k.name).replace(normCo(k.company), '');
    return kn.includes(pn.replace(co, '')) || pn.replace(co, '').includes(kn);
  });
}

module.exports = { cleanBody, splitSentences, toReportStyle, extractFeatures, matchProducts, normName };
