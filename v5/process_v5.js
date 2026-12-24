const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const { loadRegistry, classify, updateRegistry } = require('./product_registry');

const ROOT = path.resolve(__dirname, '..');
const OUTPUT_DIR = path.join(ROOT, 'output');

const TARGET_MONTH = String(
  process.env.TARGET_MONTH || ''
).trim();

const UPLOAD_URL =
  process.env.UPLOAD_URL || '';

const UPLOAD_SECRET =
  process.env.UPLOAD_SECRET || '';

if (!/^\d{4}-\d{2}$/.test(TARGET_MONTH)) {
  throw new Error(
    'TARGET_MONTH는 YYYY-MM 형식이어야 합니다.'
  );
}

fs.mkdirSync(
  OUTPUT_DIR,
  { recursive: true }
);

const OUTPUT_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_생보협회_상품_통합.xlsx`
);

const META_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_V5_meta.json`
);


/* =========================================================
   최종 통합본 컬럼
========================================================= */

const TARGET_COLUMNS = [
  '보험회사명',
  '상품명',
  '정리상품명',
  '상품형태',
  '급부명칭',
  '지급사유',
  '지급금액',
  '판매일자',
  '특이사항'
];

const CATEGORY_ORDER = [
  '종신보험',
  '정기보험',
  '질병보험',
  '암보험',
  'CI보험',
  '상해보험',
  '어린이보험',
  '치아보험',
  '간병/치매보험',
  '기타',
  '연금',
  '저축',
  '교육'
];


/* =========================================================
   원본 엑셀 헤더 후보
========================================================= */

const HEADER_ALIASES = {

  보험회사명: [
    '보험회사명',
    '회사명',
    '보험회사',
    '생명보험회사'
  ],

  상품명: [
    '상품명',
    '보험상품명',
    '상품 명'
  ],

  구분: [
    '구분'
  ],

  급부명칭: [
    '급부명칭',
    '급부명',
    '급부 명칭',
    '보장명',
    '담보명'
  ],

  지급사유: [
    '지급사유',
    '보험금지급사유',
    '보험금 지급사유',
    '급부지급사유',
    '지급조건'
  ],

  지급금액: [
    '지급금액',
    '보험금액',
    '급부금액',
    '보장금액',
    '지급 금액'
  ],

  판매일자: [
    '판매일자',
    '판매개시일',
    '판매개시일자',
    '판매일',
    '판매 일자'
  ],

  특이사항: [
    '특이사항',
    '비고',
    '특이 사항'
  ]

};


/* =========================================================
   기본 문자열 정리
========================================================= */

function decodeHtmlEntities(v) {

  let text = String(v ?? '');

  const named = {
    amp: '&',
    lt: '<',
    gt: '>',
    quot: '"',
    apos: "'",
    nbsp: ' ',
    ldquo: '“',
    rdquo: '”',
    lsquo: '‘',
    rsquo: '’',
    middot: '·',
    hellip: '…',
    ndash: '–',
    mdash: '—',
    times: '×'
  };

  /*
    원본 XLS 안에 &ldquo; 또는 &#x201C;처럼
    HTML 엔티티가 그대로 들어오는 경우가 있어
    최대 3회까지 반복 복원한다.
  */
  for (let pass = 0; pass < 3; pass++) {

    const before = text;

    text = text
      .replace(/&#x([0-9a-f]+);?/gi, (_, hex) => {
        const code = Number.parseInt(hex, 16);
        return Number.isFinite(code) ? String.fromCodePoint(code) : _;
      })
      .replace(/&#(\d+);?/g, (_, dec) => {
        const code = Number.parseInt(dec, 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : _;
      })
      .replace(/&([a-z]+);?/gi, (match, name) => {
        const decoded = named[name.toLowerCase()];
        return decoded === undefined ? match : decoded;
      });

    if (text === before) {
      break;
    }

  }

  return text;

}


function clean(v) {

  return decodeHtmlEntities(v)
    .replace(/\u00a0/g, ' ')
    .replace(/\r/g, ' ')
    .replace(/\n+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

}


function isProductVariantText(value) {

  const text = clean(value);

  if (!text) {
    return false;
  }

  /*
    상품형태로 인정하는 예시

    일반심사형
    표준형
    건강체형
    50%형
    100%환급형
    해약환급금미지급형V2
    해약환급금미지급형Ⅱ
    간편심사형(3.10.5)
    해약환급금미지급형(V2)
    납입면제형[Ⅱ]
    1종 / 2종 / 제1종 / 제2종

    핵심:
    '~형' 또는 '종' 뒤에 붙는 버전표시/세부표기는
    상품형태의 일부로 함께 보존한다.
  */

  let compact = text
    .replace(/\s+/g, '')
    .replace(/[._-]+/g, '');

  /*
    끝에 붙은 세부표기 괄호를 판별용 문자열에서만 제거한다.
    원문은 variants에 그대로 저장하므로
    '간편심사형(3.10.5)' 형태는 그대로 유지된다.
  */
  let previous = null;

  while (previous !== compact) {
    previous = compact;

    compact = compact.replace(
      /(?:\([^()]*\)|（[^（）]*）|\[[^\[\]]*\]|［[^［］]*］|\{[^{}]*\})$/u,
      ''
    );
  }

  const typeWithOptionalVersion =
    /형(?:(?:V|VER|VERSION)?\d+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+|[IVX]+)?$/iu;

  const numberedClass =
    /^(?:제)?(?:\d+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+|[IVX]+)종$/iu;

  return (
    typeWithOptionalVersion.test(compact) ||
    numberedClass.test(compact)
  );

}


function splitTopLevelParts(text) {

  const separators = new Set([
    ',', '，', '|', '·', 'ㆍ', ';', '；'
  ]);

  const openToClose = {
    '(': ')',
    '（': '）',
    '[': ']',
    '［': '］',
    '{': '}'
  };

  const stack = [];
  const parts = [];
  let current = '';

  for (const ch of String(text || '')) {

    if (openToClose[ch]) {
      stack.push(openToClose[ch]);
      current += ch;
      continue;
    }

    if (
      stack.length &&
      ch === stack[stack.length - 1]
    ) {
      stack.pop();
      current += ch;
      continue;
    }

    if (
      stack.length === 0 &&
      separators.has(ch)
    ) {
      const value = clean(current);

      if (value) {
        parts.push(value);
      }

      current = '';
      continue;
    }

    current += ch;
  }

  const last = clean(current);

  if (last) {
    parts.push(last);
  }

  return parts;

}


function replaceBalancedBracketGroups(input, replacer) {

  const text = String(input || '');

  const openToClose = {
    '(': ')',
    '（': '）',
    '[': ']',
    '［': '］',
    '{': '}'
  };

  let result = '';
  let i = 0;

  while (i < text.length) {

    const open = text[i];

    if (!openToClose[open]) {
      result += open;
      i++;
      continue;
    }

    const start = i;
    const stack = [openToClose[open]];
    i++;

    while (
      i < text.length &&
      stack.length
    ) {

      const ch = text[i];

      if (openToClose[ch]) {
        stack.push(openToClose[ch]);
      } else if (
        ch === stack[stack.length - 1]
      ) {
        stack.pop();
      }

      i++;
    }

    /* 닫히지 않은 괄호는 원문 그대로 남긴다. */
    if (stack.length) {
      result += text.slice(start);
      break;
    }

    const group = text.slice(start, i);
    result += replacer(group);
  }

  return result;

}


function splitProductName(productName) {

  const original = clean(productName);
  const variants = [];

  /*
    중첩 괄호까지 하나의 그룹으로 읽는다.

    예:
    (간편심사형(3.10.5))
    (해약환급금미지급형(V2))
    (무배당, 간편심사형(3.10.5))
  */
  const normalized = replaceBalancedBracketGroups(
    original,
    group => {

      const open = group[0];
      const close = group[group.length - 1];
      const content = clean(
        group.slice(1, -1)
      );

      if (!content) {
        return group;
      }

      /*
        먼저 최상위 구분자로 나눈다.
        중첩 괄호 안의 쉼표/구분자는 건드리지 않는다.
      */
      const parts = splitTopLevelParts(content);

      /*
        괄호 전체가 하나의 상품형태라면
        세부 괄호까지 통째로 상품형태로 이동한다.

        단, "무배당, 간편심사형(...)"처럼
        여러 항목이 섞여 있으면 전체를 하나의 형태로 보지 않는다.
      */
      if (
        parts.length === 1 &&
        isProductVariantText(content)
      ) {
        variants.push(content);
        return '';
      }

      const keep = [];

      for (const part of parts) {

        if (isProductVariantText(part)) {
          variants.push(part);
        } else {
          keep.push(part);
        }

      }

      if (!keep.length) {
        return '';
      }

      return `${open}${keep.join(', ')}${close}`;

    }
  )
  /*
    괄호 밖에서 언더바로 붙는 상품형태도 분리한다.
    예:
    상품명_100%환급형
    상품명_50%환급형V2
    상품명_제1종
  */
  .replace(/_([^_()\[\]{}（）［］]+)(?=_|$)/gu, (match, part) => {

    const candidate = clean(part);

    if (isProductVariantText(candidate)) {
      variants.push(candidate);
      return '';
    }

    return match;

  })
  .replace(/_{2,}/g, '_')
  .replace(/^_+|_+$/g, '')
  .replace(/\s+/g, ' ')
  .replace(/\s+([)\]］）}])/g, '$1')
  .trim();

  /*
    동일한 형태가 반복되어도 한 번만 표시한다.
    띄어쓰기/대소문자 차이는 동일 항목으로 본다.
  */
  const seen = new Set();
  const uniqueVariants = [];

  for (const variant of variants) {

    const key = clean(variant)
      .replace(/\s+/g, '')
      .toLowerCase();

    if (seen.has(key)) {
      continue;
    }

    seen.add(key);
    uniqueVariants.push(
      clean(variant)
    );

  }

  return {
    original,
    normalized,
    variants: uniqueVariants
  };

}


function norm(v) {

  return clean(v)
    .toLowerCase()
    .replace(
      /[\s\(\)\[\]\{\}·ㆍ\-_,.\/\\:：'"“”‘’]/g,
      ''
    );

}


/* =========================================================
   상품 중복 판단 기준

   보험회사명 + 상품명

   동일 상품이 보험기간, 급부 등으로 여러 행이어도
   상품 수는 1건
========================================================= */

function uniqueProductKey(row) {

  return (
    `${norm(row.보험회사명)}|` +
    `${norm(row.상품명)}`
  );

}


/* =========================================================
   급부 중복 판단 기준

   회사 + 상품 + 급부명칭
========================================================= */

function productBenefitKey(row) {

  return (
    `${uniqueProductKey(row)}|` +
    `${norm(row.급부명칭)}`
  );

}


/* =========================================================
   파일명에서 상품 카테고리 확인
========================================================= */

function parseCategoryFromFile(filePath) {

  /*
   * 'KLIA_저축성_교육.xls' 처럼 앞의 보험구분(저축성)에
   * '저축'이 포함되어 오분류되지 않도록
   * 보험구분 접두어와 확장자를 떼고 카테고리 부분만 비교한다.
   * scraper.js가 '/'를 '_'로 바꿔 저장하므로 '간병_치매보험'도 인식한다.
   */
  const name =
    path.basename(filePath)
      .replace(/^KLIA_(보장성|저축성)_/i, '')
      .replace(/\.[^.]+$/, '');

  if (/^간병[_·]?치매(보험)?$/.test(name)) {
    return '간병/치매보험';
  }

  const categories = [

    '종신보험',
    '정기보험',
    '질병보험',
    '암보험',
    'CI보험',
    '상해보험',

    '어린이보험',
    '치아보험',

    '간병/치매보험',
    '간병치매보험',
    '간병·치매보험',

    '기타',

    '연금',
    '저축',
    '교육'

  ];

  for (const c of categories) {

    if (name.includes(c)) {

      if (
        c === '간병치매보험' ||
        c === '간병·치매보험'
      ) {

        return '간병/치매보험';

      }

      return c;

    }

  }

  return '';

}


/* =========================================================
   저축성 여부

   연금 / 저축 / 교육

   저축성의 경우
   급부명칭
   지급사유
   지급금액

   → 전부 빈칸
========================================================= */

function isSavingCategory(
  category,
  filePath
) {

  const name =
    path.basename(filePath);

  return (

    name.includes('저축성') ||

    [
      '연금',
      '저축',
      '교육'
    ].includes(category)

  );

}


/* =========================================================
   판매일자 YYYY-MM-DD 변환
========================================================= */

function excelDateToIso(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {

    return '';

  }


  /* Date 객체 */

  if (
    value instanceof Date &&
    !Number.isNaN(value.getTime())
  ) {

    const y =
      value.getFullYear();

    const m =
      String(
        value.getMonth() + 1
      ).padStart(2, '0');

    const d =
      String(
        value.getDate()
      ).padStart(2, '0');

    return `${y}-${m}-${d}`;

  }


  /* Excel serial date */

  if (
    typeof value === 'number'
  ) {

    const parsed =
      XLSX.SSF.parse_date_code(
        value
      );

    if (parsed) {

      return (
        `${parsed.y}-` +
        `${String(parsed.m).padStart(2, '0')}-` +
        `${String(parsed.d).padStart(2, '0')}`
      );

    }

  }


  const s =
    clean(value);


  /*
    2026-10-01
    2026.10.01
    2026/10/01
    2026년10월01일
  */

  let m =
    s.match(
      /^(20\d{2})[-./년\s]+(\d{1,2})[-./월\s]+(\d{1,2})/
    );

  if (m) {

    return (
      `${m[1]}-` +
      `${String(Number(m[2])).padStart(2, '0')}-` +
      `${String(Number(m[3])).padStart(2, '0')}`
    );

  }


  /*
    20261001
  */

  m =
    s.match(
      /^(\d{4})(\d{2})(\d{2})$/
    );

  if (m) {

    return (
      `${m[1]}-${m[2]}-${m[3]}`
    );

  }


  return s;

}


/* =========================================================
   병합 셀 펼치기

   예)
   삼성생명이라는 셀이 5개 행에 병합되어 있으면

   삼성생명
   삼성생명
   삼성생명
   삼성생명
   삼성생명

   형태로 복제
========================================================= */

function cloneSheetWithExpandedMerges(ws) {

  const copy = {};


  /* 일반 셀 복사 */

  for (
    const key of Object.keys(ws)
  ) {

    if (
      key === '!merges'
    ) {

      continue;

    }

    copy[key] =
      ws[key] &&
      typeof ws[key] === 'object'
        ? { ...ws[key] }
        : ws[key];

  }


  copy['!ref'] =
    ws['!ref'];


  /* 병합셀 펼치기 */

  for (
    const merge
    of ws['!merges'] || []
  ) {

    const sourceAddress =
      XLSX.utils.encode_cell(
        merge.s
      );

    const source =
      ws[sourceAddress];

    if (!source) {

      continue;

    }


    for (
      let r = merge.s.r;
      r <= merge.e.r;
      r++
    ) {

      for (
        let c = merge.s.c;
        c <= merge.e.c;
        c++
      ) {

        const addr =
          XLSX.utils.encode_cell({
            r,
            c
          });

        copy[addr] = {
          ...source
        };

      }

    }

  }


  return copy;

}


/* =========================================================
   실제 헤더 행 찾기

   생보협회 엑셀은
   첫 행부터 바로 헤더가 아닐 수 있으므로
   앞쪽 최대 30개 행을 검사
========================================================= */

function findHeaderRowAndColumns(ws) {

  const expanded =
    cloneSheetWithExpandedMerges(
      ws
    );


  const range =
    XLSX.utils.decode_range(
      expanded['!ref'] ||
      'A1:A1'
    );


  const maxRow =
    Math.min(
      range.e.r,
      29
    );


  let best = null;


  for (
    let r = range.s.r;
    r <= maxRow;
    r++
  ) {

    const found = {};

    let score = 0;


    for (
      let c = range.s.c;
      c <= range.e.c;
      c++
    ) {

      const addr =
        XLSX.utils.encode_cell({
          r,
          c
        });


      const value =
        clean(
          expanded[addr]?.v
        );


      if (!value) {

        continue;

      }


      for (
        const [
          field,
          aliases
        ]
        of Object.entries(
          HEADER_ALIASES
        )
      ) {

        if (

          aliases.some(
            alias =>
              norm(value) ===
              norm(alias)
          )

          &&

          found[field] ===
          undefined

        ) {

          found[field] = c;

          score++;

        }

      }

    }


    if (
      !best ||
      score > best.score
    ) {

      best = {

        row: r,

        columns:
          found,

        score

      };

    }

  }


  if (

    !best ||

    best.score < 3 ||

    best.columns.보험회사명 ===
      undefined ||

    best.columns.상품명 ===
      undefined

  ) {

    return null;

  }


  return {

    expanded,

    headerRow:
      best.row,

    columns:
      best.columns

  };

}


/* =========================================================
   개별 XLS 읽기
========================================================= */

/* =========================================================
   배타적 사용권 (신규 특약 판별용)

   생명보험협회 '배타적사용권 부여상품' 목록 중
   부여기간 시작일이 대상월인 상품·특약만 NEW로 본다.
   예) 부여기간 2026-11-10 ~ → 2026-11월에만 NEW, 12월에는 제외
========================================================= */

const EXCL_LIST_URL =
  'https://www.klia.or.kr/member/exclUse/exclProduct/list.do';

let EXCL_KEYS =
  [];


/* 판매일자와 무관한 전체 공시 행 (배타적 사용권 상품 위치 확인용) */
const ALL_ROWS =
  [];


/* 협회 배타적사용권 부여상품 전체 목록 */
async function fetchExclusiveRights() {

  const out = [];

  for (let pageIndex = 1; pageIndex <= 40; pageIndex++) {

    const response =
      await fetch(
        `${EXCL_LIST_URL}?pageIndex=${pageIndex}`,
        { headers: { 'user-agent': 'Mozilla/5.0' } }
      );

    const html =
      await response.text();

    const rows =
      [...html.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/g)]
        .map(m =>
          [...m[1].matchAll(/<td[^>]*>([\s\S]*?)<\/td>/g)]
            .map(c => decodeHtmlEntities(c[1].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim())
        )
        .filter(c => c.length >= 5 && /^\d+$/.test(c[0]));

    if (!rows.length) {
      break;
    }

    for (const c of rows) {

      const company = c[1];

      /* 상품명 칸은 '상품명 상품명 다운로드 회사 신청일 : …' 형태 */
      let name =
        c[3]
          .split(' 다운로드')[0]
          .split(` ${company} 신청일`)[0]
          .trim();

      const half = (name.length - 1) / 2;

      if (
        Number.isInteger(half) &&
        name.slice(0, half) === name.slice(half + 1)
      ) {
        name = name.slice(0, half);
      }

      const period =
        c[4].match(/(\d{4}-\d{2}-\d{2})\s*~\s*(\d{4}-\d{2}-\d{2})/);

      if (!period) {
        continue;
      }

      out.push({
        보험회사명: company,
        신청일: c[2],
        상품명: name,
        부여시작: period[1],
        부여종료: period[2],
        key: riderKey(name)
      });

    }

  }

  return out;

}


function sameCompany(a, b) {

  const x = norm(a).replace(/생명보험|생명|보험/g, '');
  const y = norm(b).replace(/생명보험|생명|보험/g, '');

  return Boolean(x && y && (x.includes(y) || y.includes(x)));

}


function keyMatch(a, b) {

  return Boolean(a && b && (a === b || a.includes(b) || b.includes(a)));

}


function isExclusiveRider(key) {

  return Boolean(
    key &&
    EXCL_KEYS.some(k =>
      k && (k === key || k.includes(key) || key.includes(k))
    )
  );

}


function stripNested(text, open, close) {

  let s = text;
  let prev;
  const re = new RegExp(`\\${open}[^\\${open}\\${close}]*\\${close}`, 'g');

  do {
    prev = s;
    s = s.replace(re, '');
  } while (s !== prev);

  return s;

}


function riderKey(name) {

  let s =
    clean(name)
      .replace(/\/.*$/, '');

  s = stripNested(s, '(', ')');
  s = stripNested(s, '[', ']');

  return s
    .replace(/^\s*R(?=[가-힣])/, '')
    .replace(/무배당|유배당|비갱신형|갱신형|간편가입형?|간편심사형?|일반심사형?|간편/g, '')
    .replace(/[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]/g, '')
    .replace(/[\s·ㆍ_\-]/g, '')
    .toLowerCase();

}


function riderDisplayName(name) {

  let s =
    clean(name)
      .replace(/\s*무배당\s*/g, ' ')
      .replace(/\(무\)/g, '')
      .replace(/\s*\/\s*해약환급금.*$/, '');

  /* 해약환급금 관련 괄호 등 긴 꼬리표 제거 */
  s = s.replace(/\((?:[^()]|\([^()]*\))*해약환급금(?:[^()]|\([^()]*\))*\)/g, '');

  /* '(갱신형, )' 같은 빈 항목 정리 */
  s = s
    .replace(/,\s*\)/g, ')')
    .replace(/\(\s*\)/g, '');

  return clean(s);

}


function shortText(text, max) {

  const s =
    clean(text);

  return s.length > max
    ? s.slice(0, max - 1) + '…'
    : s;

}


function readDataRows(filePath) {

  const category =
    parseCategoryFromFile(
      filePath
    );


  const saving =
    isSavingCategory(
      category,
      filePath
    );


  const wb =
    XLSX.readFile(
      filePath,
      {
        cellDates: true
      }
    );


  const out = [];


  for (
    const sheetName
    of wb.SheetNames
  ) {

    const ws =
      wb.Sheets[
        sheetName
      ];


    if (
      !ws ||
      !ws['!ref']
    ) {

      continue;

    }


    const info =
      findHeaderRowAndColumns(
        ws
      );


    if (!info) {

      console.log(
        `헤더 탐색 실패: ` +
        `${path.basename(filePath)} / ` +
        `${sheetName}`
      );

      continue;

    }


    const {

      expanded,

      headerRow,

      columns

    } = info;


    const range =
      XLSX.utils.decode_range(
        expanded['!ref']
      );


    for (
      let r =
        headerRow + 1;

      r <=
        range.e.r;

      r++
    ) {


      const get =
        field => {

          const c =
            columns[field];


          if (
            c === undefined
          ) {

            return '';

          }


          const addr =
            XLSX.utils.encode_cell({
              r,
              c
            });


          return (
            expanded[addr]?.v ??
            ''
          );

        };


      const company =
        clean(
          get(
            '보험회사명'
          )
        );


      const product =
        clean(
          get(
            '상품명'
          )
        );


      const productParts =
        splitProductName(
          product
        );


      /*
        회사명 / 상품명 없는 행은 제외
      */

      if (
        !company ||
        !product
      ) {

        continue;

      }


      const saleDate =
        excelDateToIso(
          get(
            '판매일자'
          )
        );


      /*
        전체 공시 행 보관 (배타적 사용권 상품 찾기용)
      */

      ALL_ROWS.push({
        category,
        row: {
          보험회사명: company,
          상품명: productParts.original,
          정리상품명: productParts.normalized,
          구분: clean(get('구분')),
          급부명칭: clean(get('급부명칭')),
          지급사유: clean(get('지급사유')),
          판매일자: saleDate
        }
      });


      /*
        판매일자 기준 대상월만 추출
      */

      if (

        !saleDate ||

        saleDate.slice(
          0,
          7
        ) !==
        TARGET_MONTH

      ) {

        continue;

      }


      out.push({

        category,

        row: {

          보험회사명:
            company,

          상품명:
            productParts.original,

          정리상품명:
            productParts.normalized,

          상품형태:
            productParts.variants.join(' | '),

          구분:
            saving
              ? ''
              : clean(
                  get(
                    '구분'
                  )
                ),

          급부명칭:
            saving
              ? ''
              : clean(
                  get(
                    '급부명칭'
                  )
                ),

          지급사유:
            saving
              ? ''
              : clean(
                  get(
                    '지급사유'
                  )
                ),

          지급금액:
            saving
              ? ''
              : clean(
                  get(
                    '지급금액'
                  )
                ),

          판매일자:
            saleDate,

          특이사항:
            clean(
              get(
                '특이사항'
              )
            )

        }

      });

    }

  }


  return out;

}


/* =========================================================
   ★ 수정 핵심 ★

   기존 scraper.js는

   downloads/

   폴더 아래에

   KLIA_보장성_...
   KLIA_저축성_...

   형식으로 저장함.

   파일명 자체에는
   2026-10 같은 TARGET_MONTH가 없으므로

   파일명에 월이 들어가는지 검사하면 안 됨.
========================================================= */

function findRawFiles() {

  const downloadDir =
    path.join(
      ROOT,
      'downloads'
    );


  if (
    !fs.existsSync(
      downloadDir
    )
  ) {

    console.log(
      `downloads 폴더 없음: ${downloadDir}`
    );

    return [];

  }


  const files =
    fs.readdirSync(
      downloadDir,
      {
        withFileTypes: true
      }
    )

    .filter(
      entry =>
        entry.isFile()
    )

    .map(
      entry =>
        entry.name
    )

    .filter(
      name =>
        /\.(xls|xlsx)$/i.test(
          name
        )
    )

    .filter(
      name =>
        /^KLIA_(보장성|저축성)_/i.test(
          name
        )
    )

    .map(
      name =>
        path.join(
          downloadDir,
          name
        )
    )

    .sort(
      (a, b) =>
        a.localeCompare(
          b,
          'ko'
        )
    );


  console.log(
    `downloads 폴더: ${downloadDir}`
  );


  return files;

}


/* =========================================================
   랜덤 선정용

   완전 랜덤이 아니라
   같은 TARGET_MONTH에서는
   같은 결과가 나오도록 seed 사용
========================================================= */

function makeSeed(str) {

  let h =
    2166136261;


  for (
    let i = 0;
    i < str.length;
    i++
  ) {

    h ^=
      str.charCodeAt(i);

    h =
      Math.imul(
        h,
        16777619
      );

  }


  return h >>> 0;

}


function mulberry32(seed) {

  return function () {

    let t =
      seed +=
        0x6D2B79F5;


    t =
      Math.imul(
        t ^ (t >>> 15),
        t | 1
      );


    t ^=
      t +
      Math.imul(
        t ^ (t >>> 7),
        t | 61
      );


    return (
      (
        (
          t ^
          (t >>> 14)
        ) >>> 0
      )
      /
      4294967296
    );

  };

}


/* =========================================================
   카테고리별 상품 1개 선정
========================================================= */

function pickOneByProduct(
  records,
  category,
  seedSuffix
) {

  const grouped =
    new Map();


  for (
    const item
    of records.filter(
      x =>
        x.category ===
        category
    )
  ) {

    const key =
      uniqueProductKey(
        item.row
      );


    if (
      !grouped.has(
        key
      )
    ) {

      grouped.set(
        key,
        []
      );

    }


    grouped
      .get(key)
      .push(
        item.row
      );

  }


  let allProducts =
    [
      ...grouped.values()
    ];

  // 완전 신상품을 먼저 (그 유형에 신상품이 없을 때만 개선상품 사용)
  const onlyNew = allProducts.filter(rows => rows[0] && rows[0].신상품구분 === '신상품');
  if (onlyNew.length) allProducts = onlyNew;


  if (
    !allProducts.length
  ) {

    console.log(
      `뉴스레터 후보 없음: ${category}`
    );

    return null;

  }


  /*
    신규 특약이 있는 상품을 우선 선정
  */

  const withNewRider =
    allProducts.filter(
      rows =>
        buildRiderList(rows)
          .some(r => r.신규)
    );


  const products =
    withNewRider.length
      ? withNewRider
      : allProducts;


  const rng =
    mulberry32(
      makeSeed(
        `${TARGET_MONTH}|${category}|${seedSuffix}`
      )
    );


  const index =
    Math.floor(
      rng() *
      products.length
    );


  const rows =
    products[index];


  /*
    여러 급부행 중
    급부명칭이 있는 첫 행을 대표값으로 사용
  */

  const representative =

    rows.find(
      r =>
        r.구분 === '주계약' &&
        clean(
          r.급부명칭
        )
    )

    ||

    rows.find(
      r =>
        clean(
          r.급부명칭
        )
    )

    ||

    rows[0];


  return {

    카테고리:
      category,

    보험회사명:
      representative
        .보험회사명,

    상품명:
      representative
        .상품명,

    정리상품명:
      representative
        .정리상품명 ||
      representative
        .상품명,

    상품형태:
      representative
        .상품형태 ||
      '',

    급부명칭:
      representative
        .급부명칭,

    지급사유:
      representative
        .지급사유,

    지급금액:
      representative
        .지급금액,

    주요특약:
      buildRiderList(rows)
        .slice(0, 4)

  };

}


/* =========================================================
   상품 1개의 특약 목록 (신규 특약 우선)
========================================================= */

function buildRiderList(
  rows
) {

  const map =
    new Map();


  for (
    const r
    of rows
  ) {

    if (
      r.구분 !== '특약' ||
      !clean(r.급부명칭)
    ) {
      continue;
    }

    const key =
      riderKey(
        r.급부명칭
      );

    if (
      !key ||
      map.has(key)
    ) {
      continue;
    }

    map.set(
      key,
      {
        특약명:
          riderDisplayName(
            r.급부명칭
          ),

        지급사유:
          shortText(
            r.지급사유,
            110
          ),

        지급금액:
          shortText(
            r.지급금액,
            60
          ),

        신규:
          isExclusiveRider(key)
      }
    );

  }


  return [
    ...map.values()
  ].sort(
    (a, b) =>
      Number(b.신규) -
      Number(a.신규)
  );

}


/* =========================================================
   배타적 사용권 항목별로 대상월 공시 상품에서 지급사유 찾기
========================================================= */

function attachExclusiveDetails(
  exclusives,
  records
) {

  /* 대상월 판매상품 우선, 없으면 전체 공시상품에서 찾기 */
  const pools = [records, ALL_ROWS];

  return exclusives.map(x => {

    let hit = null;
    let isProduct = false;

    for (const pool of pools) {

      for (const item of pool) {

        if (!sameCompany(item.row.보험회사명, x.보험회사명)) {
          continue;
        }

        if (keyMatch(riderKey(item.row.급부명칭 || ''), x.key)) {
          hit = item;
          break;
        }

        if (keyMatch(riderKey(item.row.정리상품명 || item.row.상품명 || ''), x.key)) {
          hit = item;
          isProduct = true;
          break;
        }

      }

      if (hit) {
        break;
      }

    }

    return {
      보험회사명: x.보험회사명,
      상품명: riderDisplayName(x.상품명),
      신청일: x.신청일,
      부여기간: `${x.부여시작} ~ ${x.부여종료}`,
      구분: isProduct || !/특약/.test(x.상품명) ? '상품' : '특약',
      카테고리: hit ? hit.category : '',
      공시상품: hit ? (hit.row.정리상품명 || hit.row.상품명) : '',
      판매일자: hit ? hit.row.판매일자 : '',
      지급사유: hit && !isProduct ? shortText(hit.row.지급사유, 110) : ''
    };

  });

}


/* =========================================================
   통합 엑셀 Google Drive 업로드
========================================================= */

async function uploadIfConfigured(
  filePath
) {

  if (
    !UPLOAD_URL ||
    !UPLOAD_SECRET
  ) {

    console.log(
      'Drive 업로드 건너뜀: ' +
      'UPLOAD_URL/UPLOAD_SECRET 없음'
    );

    return;

  }


  const response =
    await fetch(
      UPLOAD_URL,
      {

        method: 'POST',

        headers: {
          'Content-Type':
            'application/json'
        },

        body:
          JSON.stringify({

            secret:
              UPLOAD_SECRET,

            action:
              'upload',

            folderType:
              'merged',

            fileName:
              path.basename(
                filePath
              ),

            mimeType:
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',

            base64:
              fs
                .readFileSync(
                  filePath
                )
                .toString(
                  'base64'
                )

          })

      }
    );


  const text =
    await response.text();


  let data;


  try {

    data =
      JSON.parse(
        text
      );

  } catch {

    throw new Error(
      'Apps Script 응답이 JSON이 아닙니다: ' +
      text.slice(
        0,
        500
      )
    );

  }


  if (
    !response.ok ||
    !data.ok
  ) {

    throw new Error(
      data.error ||
      `Drive 업로드 실패 HTTP ${response.status}`
    );

  }


  console.log(
    `Drive 저장 완료: ` +
    `${path.basename(filePath)}`
  );

}


/* =========================================================
   MAIN
========================================================= */

async function main() {

  const rawFiles =
    findRawFiles();


  console.log(
    `V5 대상월: ${TARGET_MONTH}`
  );


  console.log(
    `V5 원본 엑셀 발견: ${rawFiles.length}개`
  );


  /*
    발견된 원본파일 이름 확인
  */

  for (
    const file
    of rawFiles
  ) {

    console.log(
      `원본 발견: ${path.basename(file)}`
    );

  }


  if (
    !rawFiles.length
  ) {

    throw new Error(
      '대상월 원본 XLS/XLSX 파일을 찾지 못했습니다.'
    );

  }


  const records = [];


  /* =======================================================
     모든 원본 읽기
  ======================================================= */

  for (
    const file
    of rawFiles
  ) {

    const rows =
      readDataRows(
        file
      );


    console.log(
      `- ${path.basename(file)}: ` +
      `${rows.length}행`
    );


    if (
      rows.length
    ) {

      records.push(
        ...rows
      );

    }

  }


  if (
    !records.length
  ) {

    throw new Error(
      `${TARGET_MONTH} 판매일자에 해당하는 행이 없습니다.`
    );

  }


  /* =======================================================
     통합본 전체 행
  ======================================================= */

  // 신상품 / 개선상품 구분 (상품 이력 기준, 이력은 아래에서 갱신)
  const registry = loadRegistry();
  const mainRows =
    records.map(
      x => {
        const c = classify(registry, x.row.보험회사명, x.row.상품명, TARGET_MONTH);
        x.row.신상품구분 = c.type;   // 뉴스레터 상품 선정에도 사용
        return {
          ...x.row,
          // 보고서 표 생성기(HTML)에서 13개 상품유형 선택에 사용
          상품유형: x.category,
          신상품구분: c.type,
          구분근거: c.reason
        };
      }
    );
  try {
    const added = updateRegistry(registry, ALL_ROWS.map(x => x.row), new Date().toISOString().slice(0, 10));
    console.log(`상품 이력 갱신: 새로 확인된 상품 ${added}개`);
  } catch (e) {
    console.warn(`상품 이력 갱신 실패: ${e.message}`);
  }


  /* =======================================================
     상품 수

     보험회사명 + 상품명
     중복 제거
  ======================================================= */

  const uniqueProducts =
    new Set(
      mainRows.map(
        uniqueProductKey
      )
    );


  /* =======================================================
     급부 항목 수

     저축성은 급부명칭 빈칸이라 제외
  ======================================================= */

  const benefitRows =
    mainRows.filter(
      r =>
        clean(
          r.급부명칭
        )
    );


  const uniqueBenefits =
    new Set(
      benefitRows.map(
        productBenefitKey
      )
    );


  /* =======================================================
     카테고리별 상품 수
  ======================================================= */

  const categoryProductCounts =
    {};


  for (
    const item
    of records
  ) {

    if (
      !item.category
    ) {

      continue;

    }


    if (
      !categoryProductCounts[
        item.category
      ]
    ) {

      categoryProductCounts[
        item.category
      ] =
        new Set();

    }


    categoryProductCounts[
      item.category
    ].add(
      uniqueProductKey(
        item.row
      )
    );

  }


  /* =======================================================
     배타적 사용권 (부여 시작일이 대상월인 것만)
  ======================================================= */

  let exclusivesAll = [];

  try {

    exclusivesAll =
      await fetchExclusiveRights();

  } catch (error) {

    console.log(
      `배타적사용권 목록 수집 실패 (NEW 표시 없이 진행): ${error.message}`
    );

  }

  const exclusives =
    exclusivesAll.filter(x =>
      x.부여시작.startsWith(`${TARGET_MONTH}-`)
    );

  EXCL_KEYS =
    exclusives.map(x => x.key);

  console.log(
    `${TARGET_MONTH} 배타적사용권 부여: ${exclusives.length}건` +
    exclusives.map(x => `\n  - ${x.보험회사명} | ${x.상품명} | ${x.부여시작}`).join('')
  );


  /* =======================================================
     뉴스레터에 넣을 공시 상품 13개

     생명보험협회 13개 상품유형별 각 1개
  ======================================================= */

  const newsletterSamples =
    CATEGORY_ORDER
      .map(
        (category, i) =>
          pickOneByProduct(
            records,
            category,
            i
          )
          ||
          {
            카테고리: category,
            보험회사명: '',
            상품명: '',
            정리상품명: '해당 월 판매개시 상품 없음',
            상품형태: '',
            급부명칭: '',
            지급사유: '',
            지급금액: ''
          }
      );


  /* =======================================================
     요약 시트
  ======================================================= */

  const summaryRows = [

    {
      항목:
        '판매개시 상품 수',

      건수:
        uniqueProducts.size
    },

    {
      항목:
        '급부 항목 수',

      건수:
        uniqueBenefits.size
    },

    {
      항목:
        '통합 행 수',

      건수:
        mainRows.length
    },

    ...Object.entries(
      categoryProductCounts
    )

      .sort(
        (a, b) =>
          a[0].localeCompare(
            b[0],
            'ko'
          )
      )

      .map(
        (
          [
            category,
            set
          ]
        ) => ({

          항목:
            `${category} 상품 수`,

          건수:
            set.size

        })
      )

  ];


  /* =======================================================
     Excel 생성
  ======================================================= */

  const wb =
    XLSX.utils.book_new();


  const wsMain =
    XLSX.utils.json_to_sheet(
      mainRows,
      {
        header:
          TARGET_COLUMNS
      }
    );


  /* 컬럼 폭 */

  wsMain['!cols'] = [

    { wch: 18 },  // 보험회사명
    { wch: 48 },  // 상품명(전체)
    { wch: 40 },  // 정리상품명
    { wch: 42 },  // 상품형태
    { wch: 30 },  // 급부명칭
    { wch: 58 },  // 지급사유
    { wch: 28 },  // 지급금액
    { wch: 14 },  // 판매일자
    { wch: 40 },  // 특이사항
    { wch: 10 },  // 구분
    { wch: 14 },  // 상품유형
    { wch: 10 },  // 신상품구분
    { wch: 34 }   // 구분근거

  ];


  /* 자동 필터 */

  wsMain['!autofilter'] = {

    ref:
      XLSX.utils.encode_range({

        s: {
          r: 0,
          c: 0
        },

        e: {
          r:
            mainRows.length,

          c:
            TARGET_COLUMNS.length -
            1
        }

      })

  };


  XLSX.utils.book_append_sheet(
    wb,
    wsMain,
    '통합본'
  );


  /* 요약 시트 */

  const wsSummary =
    XLSX.utils.json_to_sheet(
      summaryRows
    );


  wsSummary['!cols'] = [

    {
      wch: 30
    },

    {
      wch: 12
    }

  ];


  XLSX.utils.book_append_sheet(
    wb,
    wsSummary,
    '요약'
  );


  /* 배타적사용권 부여상품 시트 (부여 시작일이 대상월인 것만) */

  const wsExcl =
    XLSX.utils.json_to_sheet(
      exclusives.map(x => ({
        회사: x.보험회사명,
        신청일: x.신청일,
        상품명: x.상품명,
        부여기간: `${x.부여시작} ~ ${x.부여종료}`
      })),
      {
        header: ['회사', '신청일', '상품명', '부여기간']
      }
    );

  wsExcl['!cols'] = [
    { wch: 16 },
    { wch: 12 },
    { wch: 60 },
    { wch: 26 }
  ];

  XLSX.utils.book_append_sheet(
    wb,
    wsExcl,
    '배타적사용권'
  );


  /* 엑셀 저장 */

  XLSX.writeFile(
    wb,
    OUTPUT_FILE
  );


  /* =======================================================
     뉴스레터용 META JSON 생성
  ======================================================= */

  const meta = {

    targetMonth:
      TARGET_MONTH,

    totalRows:
      mainRows.length,

    newProductCount:
      new Set(mainRows.filter(r => r.신상품구분 === '신상품').map(uniqueProductKey)).size,

    revisedProductCount:
      new Set(mainRows.filter(r => r.신상품구분 !== '신상품').map(uniqueProductKey)).size,

    productCount:
      uniqueProducts.size,

    benefitCount:
      uniqueBenefits.size,

    categoryProductCounts:
      Object.fromEntries(

        Object.entries(
          categoryProductCounts
        ).map(
          (
            [
              k,
              set
            ]
          ) => [

            k,

            set.size

          ]
        )

      ),

    newsletterSamples,

    exclusiveRights:
      attachExclusiveDetails(
        exclusives,
        records
      ),

    exclusiveListUrl:
      EXCL_LIST_URL

  };


  fs.writeFileSync(

    META_FILE,

    JSON.stringify(
      meta,
      null,
      2
    ),

    'utf8'

  );


  /* =======================================================
     로그
  ======================================================= */

  console.log(
    ''
  );


  console.log(
    '=============================='
  );


  console.log(
    'V5 처리 완료'
  );


  console.log(
    '=============================='
  );


  console.log(
    `통합 행 수: ${mainRows.length}`
  );


  console.log(
    `상품 수(회사+상품명 중복제거): ${uniqueProducts.size} (신상품 ${meta.newProductCount} / 개선·개정 ${meta.revisedProductCount})`
  );


  console.log(
    `급부 항목 수: ${uniqueBenefits.size}`
  );


  console.log(
    `뉴스레터 공시상품 선정: ${newsletterSamples.length}건`
  );


  for (
    const sample
    of newsletterSamples
  ) {

    console.log(
      `[${sample.카테고리}] ` +
      `${sample.보험회사명} | ` +
      `${sample.상품명}`
    );

  }


  console.log(
    `V5 통합본 생성: ${OUTPUT_FILE}`
  );


  console.log(
    `V5 메타 생성: ${META_FILE}`
  );


  /* =======================================================
     Drive 업로드
  ======================================================= */

  await uploadIfConfigured(
    OUTPUT_FILE
  );

}


/* =========================================================
   실행
========================================================= */

main().catch(
  err => {

    console.error(
      'process_v5.js 실행 실패'
    );

    console.error(
      err
    );

    process.exit(
      1
    );

  }
);
