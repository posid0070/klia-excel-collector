const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const { extractFeatures, matchProducts, cleanBody } = require('./article_summary');

const ROOT = path.resolve(__dirname, '..');
const OUTPUT_DIR = path.join(ROOT, 'output');

const TARGET_MONTH = String(process.env.TARGET_MONTH || '').trim();

const V5_MAIL_URL =
  process.env.V5_MAIL_URL || '';

const V5_MAIL_SECRET =
  process.env.V5_MAIL_SECRET || '';

const SEND_MAIL =
  String(
    process.env.SEND_MAIL || 'false'
  ).toLowerCase() === 'true';

// mid: 15일 중간보고(당월 1일~실행일), final: 1일 최종보고(전월 전체)
const REPORT_TYPE =
  String(process.env.REPORT_TYPE || 'final').trim().toLowerCase() === 'mid'
    ? 'mid'
    : 'final';
const REPORT_LABEL = REPORT_TYPE === 'mid' ? ' (중간보고)' : '';


if (!/^\d{4}-\d{2}$/.test(TARGET_MONTH)) {
  throw new Error(
    'TARGET_MONTH는 YYYY-MM 형식이어야 합니다.'
  );
}


/* =========================================================
   파일명
========================================================= */

const META_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_V5_meta.json`
);

const EXCEL_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_생보협회_상품_통합.xlsx`
);

const HTML_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_민영사_신상품동향.html`
);

const JSON_FILE = path.join(
  OUTPUT_DIR,
  `${TARGET_MONTH}_newsletter.json`
);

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
   생명보험사 키워드
========================================================= */

const LIFE_COMPANY_KEYWORDS = [
  '삼성생명',
  '한화생명',
  '교보생명',
  '신한라이프',

  'NH농협생명',
  '농협생명',

  '동양생명',
  'ABL생명',
  '흥국생명',

  '미래에셋생명',

  '메트라이프생명',
  '메트라이프',

  'KB라이프',
  'KDB생명',

  '푸본현대생명',

  '라이나생명',

  'AIA생명',

  '처브라이프',

  '하나생명',

  'DB생명',

  'BNP파리바카디프생명',
  '카디프생명',

  'IBK연금보험',

  '교보라이프플래닛'
];


/* =========================================================
   제외 키워드
========================================================= */

const EXCLUDE_KEYWORDS = [
  '손해보험',
  '화재',
  '손보',

  '변액',

  '퇴직연금',

  '연금저축',

  '실손'
];


/* =========================================================
   문자열 정리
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


/* =========================================================
   HTML Escape
========================================================= */

function escapeHtml(v) {

  return clean(v)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

}


/* =========================================================
   월별 고정 랜덤
========================================================= */

function makeSeed(str) {

  let h = 2166136261;

  for (
    let i = 0;
    i < str.length;
    i++
  ) {

    h ^= str.charCodeAt(i);

    h = Math.imul(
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


function seededPick(
  items,
  count,
  seedText
) {

  const pool =
    [...items];


  const rng =
    mulberry32(
      makeSeed(
        seedText
      )
    );


  const picked = [];


  while (
    pool.length &&
    picked.length < count
  ) {

    const index =
      Math.floor(
        rng() *
        pool.length
      );


    picked.push(
      pool.splice(
        index,
        1
      )[0]
    );

  }


  return picked;

}


/* =========================================================
   보험신보 작성일 파싱
========================================================= */

function parseInsweekDate(text) {

  const m =
    clean(text).match(
      /(\d{1,2})-(\d{1,2})\s+\d{1,2}:\d{2}/
    );


  if (!m) {

    return '';

  }


  const [
    targetYear,
    targetMonth
  ] =
    TARGET_MONTH
      .split('-')
      .map(Number);


  const articleMonth =
    Number(m[1]);


  const articleDay =
    Number(m[2]);


  let articleYear =
    targetYear;


  /*
    연말/연초 경계 보정
  */

  if (
    targetMonth - articleMonth > 6
  ) {

    articleYear += 1;

  } else if (
    articleMonth - targetMonth > 6
  ) {

    articleYear -= 1;

  }


  return (
    `${articleYear}-` +
    `${String(articleMonth).padStart(2, '0')}-` +
    `${String(articleDay).padStart(2, '0')}`
  );

}


/* =========================================================
   보험신보 신상품 섹션 시작 URL

   - page=2, page=3 주소를 코드에서 조립하지 않음
   - 1페이지에서 사이트가 실제 생성한 pagination href를 읽음
   - 그 href 그대로 다음 페이지로 이동
========================================================= */

const INSWEEK_URL =
  'https://www.insweek.co.kr/news/articleList.html?sc_sub_section_code=S2N19&view_type=sm';


/* =========================================================
   현재 보험신보 목록 페이지에서

   작성일
   제목
   URL

   추출
========================================================= */

async function extractCurrentList(page) {

  /*
    보험신보 본문 기사목록만 추출한다.
    공통 최신기사 / 실시간기사 영역은 제외한다.
  */

  return await page.evaluate(() => {

    const list =
      document.querySelector(
        'article#section-list ul.altlist-text, article#section-list ul.altlist-webzine'
      );


    if (!list) {

      throw new Error(
        '보험신보 본문 기사목록(article#section-list ul.altlist-text)을 찾을 수 없습니다.'
      );

    }


    return [
      ...list.querySelectorAll(
        ':scope > li.altlist-text-item:not(.blind), :scope > li.altlist-webzine-item:not(.blind)'
      )
    ]
      .map(li => {

        const link =
          li.querySelector(
            'h2.altlist-subject > a[href*="articleView.html"]'
          );


        const dateElement =
          [
            ...li.querySelectorAll(
              '.altlist-info-item'
            )
          ]
            .find(
              el =>
                /\b\d{1,2}-\d{1,2}\s+\d{1,2}:\d{2}\b/
                  .test(
                    el.textContent || ''
                  )
            );


        if (
          !link ||
          !dateElement
        ) {

          return null;

        }


        const title =
          (
            link.textContent ||
            ''
          )
            .replace(
              /\s+/g,
              ' '
            )
            .trim();


        const url =
          link.href ||
          '';


        const dateText =
          (
            dateElement.textContent ||
            ''
          ).trim();


        return (
          title &&
          url
        )
          ? {
              title,
              url,
              dateText
            }
          : null;

      })

      .filter(Boolean);

  });

}


/* =========================================================
   현재 화면에서 사이트가 만든 실제 pagination href 읽기

   targetPageNo = 2라면
   href의 searchParams.get('page')가 정확히 "2"인 링크만 사용한다.

   따라서 page=20을 page=2로 잘못 잡지 않는다.
========================================================= */

async function getActualPaginationHref(
  page,
  targetPageNo
) {

  const href =
    await page.evaluate(
      targetPageNo => {

        const selectors = [

          'article#section-list a.pagination-link[href*="page="]',

          'article#section-list ul.pagination a[href*="page="]',

          'article#section-list a[href*="page="]'

        ];


        const seen =
          new Set();


        const links =
          [];


        for (
          const selector
          of selectors
        ) {

          for (
            const element
            of document.querySelectorAll(
              selector
            )
          ) {

            const rawHref =
              element.getAttribute(
                'href'
              ) ||
              '';


            if (
              !rawHref
            ) {

              continue;

            }


            let absoluteHref =
              '';


            try {

              absoluteHref =
                new URL(
                  rawHref,
                  document.baseURI
                ).href;

            } catch {

              continue;

            }


            if (
              seen.has(
                absoluteHref
              )
            ) {

              continue;

            }


            seen.add(
              absoluteHref
            );


            let pageNo =
              0;


            try {

              pageNo =
                Number(
                  new URL(
                    absoluteHref
                  )
                    .searchParams
                    .get('page')
                ) || 0;

            } catch {

              pageNo = 0;

            }


            links.push({

              href:
                absoluteHref,

              pageNo,

              text:
                (
                  element.textContent ||
                  ''
                )
                  .replace(
                    /\s+/g,
                    ' '
                  )
                  .trim()

            });

          }

        }


        const target =
          links.find(
            item =>
              item.pageNo ===
              targetPageNo
          );


        return target
          ? target.href
          : '';

      },

      targetPageNo
    );


  return clean(
    href
  );

}


/* =========================================================
   실제 href로 이동 후 본문이 바뀌었는지 검증

   1차: page.goto(actualHref, referer=currentUrl)
   2차 fallback: 같은 actualHref를 window.location.assign()으로 이동

   둘 다 "사이트가 만든 실제 href"를 사용하며,
   page=2 같은 URL을 코드가 직접 조립하지 않는다.
========================================================= */

async function goToActualPaginationHref(
  page,
  actualHref,
  expectedPageNo,
  previousSignature
) {

  const previousUrl =
    page.url();


  async function validateCurrentPage() {

    await page
      .locator(
        'article#section-list ul.altlist-text > li.altlist-text-item, article#section-list ul.altlist-webzine > li.altlist-webzine-item'
      )
      .first()
      .waitFor({
        state:
          'attached',
        timeout:
          12000
      });


    await page.waitForTimeout(
      500
    );


    const articles =
      await extractCurrentList(
        page
      );


    const signature =
      articles
        .map(
          item =>
            item.url
        )
        .join('|');


    const currentPageNo =
      Number(
        new URL(
          page.url()
        )
          .searchParams
          .get('page')
      ) || 0;


    console.log(
      `실제 href 이동 후 URL: ${page.url()}`
    );


    console.log(
      `URL page 값: ${currentPageNo || '확인불가'}`
    );


    console.log(
      `본문 기사목록: ${articles.length}건`
    );


    console.log(
      `첫 기사: ${articles[0]?.dateText || '-'} | ${articles[0]?.title || '-'}`
    );


    if (
      articles.length === 0
    ) {

      return {
        ok:
          false,
        articles,
        signature
      };

    }


    if (
      signature ===
      previousSignature
    ) {

      return {
        ok:
          false,
        articles,
        signature
      };

    }


    /*
      사이트가 URL의 page 값을 유지하지 않는 경우도 있을 수 있으므로
      핵심 검증은 "본문 목록이 실제로 달라졌는가"로 한다.

      다만 URL page 값이 존재하면서 엉뚱한 값이면 실패 처리한다.
    */

    if (
      currentPageNo &&
      currentPageNo !==
        expectedPageNo
    ) {

      return {
        ok:
          false,
        articles,
        signature
      };

    }


    return {
      ok:
        true,
      articles,
      signature
    };

  }


  console.log(
    `사이트 실제 href 사용: ${actualHref}`
  );


  /*
    1차: 실제 href를 page.goto
    referer도 현재 페이지로 지정해서 일반적인 페이지 이동과 최대한 비슷하게 한다.
  */

  try {

    const response =
      await page.goto(
        actualHref,
        {
          waitUntil:
            'domcontentloaded',
          timeout:
            30000,
          referer:
            previousUrl
        }
      );


    if (
      response &&
      !response.ok()
    ) {

      throw new Error(
        `HTTP ${response.status()}`
      );

    }


    const checked =
      await validateCurrentPage();


    if (
      checked.ok
    ) {

      return checked.articles;

    }


    console.warn(
      `page.goto(actualHref) 후 ${expectedPageNo}페이지 본문으로 변경되지 않았습니다. 브라우저 location 이동으로 1회 재시도합니다.`
    );

  } catch (err) {

    console.warn(
      `page.goto(actualHref) 실패: ${err.message}`
    );

  }


  /*
    2차 fallback:
    링크 클릭은 하지 않고, 읽어둔 실제 href를 브라우저 location에 그대로 넣는다.
  */

  await page.evaluate(
    href => {

      window.location.assign(
        href
      );

    },
    actualHref
  );


  await page.waitForLoadState(
    'domcontentloaded',
    {
      timeout:
        30000
    }
  )
    .catch(
      () => null
    );


  const checked =
    await validateCurrentPage();


  if (
    !checked.ok
  ) {

    throw new Error(
      `보험신보 ${expectedPageNo}페이지 실제 href로 이동했지만 본문 목록이 이전 페이지와 동일합니다.`
    );

  }


  return checked.articles;

}


/* =========================================================
   보험신보 대상월 기사 수집

   1. 신상품 섹션 1페이지 접속
   2. 현재 화면에서 "다음 페이지 번호"의 실제 href 추출
   3. 그 href 그대로 이동
   4. 대상월보다 오래된 기사까지 확인되면 자동 종료

   과거처럼 1~3페이지로 제한하지 않는다.
   월말에 직전월을 재실행해도 대상월 기사까지 내려간다.
========================================================= */

/* =========================================================
   보험신보 신상품 기사 수집 (기사번호 역순 조회)

   해외 서버(GitHub)에서는 섹션 목록·검색 페이지가 '전체' 목록으로
   바뀌어 오지만, 기사 본문 페이지는 정상 응답한다.
   RSS 최신 기사번호부터 거꾸로 기사 페이지를 열어
   meta article:section1 = '신상품' 이고 대상월에 게재된 기사만 모은다.
========================================================= */

const LAUNCH_EXCLUDE_RE =
  /앱|어플|애플리케이션|플랫폼|서비스|캠페인|이벤트|굿즈|카드|펀드|ETF|챗봇|AI\s?에이전트|시스템|솔루션|멤버십|회원|포인트|구독|제휴|리워드|쿠폰/;

async function collectInsweekByIdxno() {

  const rss =
    await (
      await fetch(
        'https://www.insweek.co.kr/rss/allArticle.xml',
        { headers: { 'user-agent': 'Mozilla/5.0' } }
      )
    ).text();

  const ids =
    [...rss.matchAll(/idxno=(\d+)/g)].map(m => Number(m[1]));

  if (!ids.length) {
    throw new Error('RSS에서 기사번호를 찾지 못했습니다.');
  }

  const monthStart = `${TARGET_MONTH}-01`;
  const results = [];
  let idx = Math.max(...ids);
  let olderStreak = 0;
  let failStreak = 0;
  let checked = 0;
  const BATCH = 6;
  const MAX_CHECK = 2500;

  const meta = (html, prop) =>
    (
      html.match(
        new RegExp(`<meta[^>]+property="${prop}"[^>]+content="([^"]*)"`)
      ) || []
    )[1] || '';

  while (idx > 0 && olderStreak < 40 && checked < MAX_CHECK) {

    const batchIds =
      Array.from({ length: BATCH }, (_, i) => idx - i).filter(n => n > 0);

    idx -= BATCH;
    checked += batchIds.length;

    const pages =
      await Promise.all(
        batchIds.map(async n => {
          const url = `https://www.insweek.co.kr/news/articleView.html?idxno=${n}`;
          try {
            const res = await fetch(url, { headers: { 'user-agent': 'Mozilla/5.0' } });
            if (!res.ok) return { n, url, html: '' };
            return { n, url, html: await res.text() };
          } catch {
            return { n, url, html: '' };
          }
        })
      );

    for (const pg of pages) {

      const published = meta(pg.html, 'article:published_time').slice(0, 10);

      if (!published) {
        failStreak += 1;
        continue;
      }

      failStreak = 0;

      if (published < monthStart) {
        olderStreak += 1;
        continue;
      }

      olderStreak = 0;

      if (!published.startsWith(`${TARGET_MONTH}-`)) continue;

      const title =
        decodeHtmlEntities(meta(pg.html, 'og:title')).replace(/\s*-\s*보험신보\s*$/, '').trim();

      const inSection =
        meta(pg.html, 'article:section1') === '신상품';

      // 다른 코너라도 제목에 '출시'가 있으면 포함 (앱·서비스 등 비상품 출시는 제외)
      const launchTitle =
        /출시/.test(title) && !LAUNCH_EXCLUDE_RE.test(title);

      if (inSection || launchTitle) {
        results.push({
          title,
          url: pg.url,
          articleDate: published,
          source: inSection ? '신상품코너' : '제목출시'
        });
      }
    }

    if (failStreak >= 60) {
      throw new Error('기사 페이지를 연속으로 열지 못했습니다.');
    }
  }

  console.log(
    `보험신보 기사번호 조회: ${checked}건 확인 → 대상월 수집 기사 ${results.length}건 (신상품 코너 + 제목 '출시')`
  );

  for (const a of results) {
    console.log(`${a.articleDate} | [${a.source}] ${a.title}`);
  }

  return results;
}


/* =========================================================
   보험신보 RSS 대체 수집 (최근 50건, 전체 섹션)
========================================================= */

async function collectInsweekRss() {

  const response =
    await fetch(
      'https://www.insweek.co.kr/rss/allArticle.xml',
      { headers: { 'user-agent': 'Mozilla/5.0' } }
    );

  const xml =
    await response.text();

  const pick = (block, tag) =>
    (
      (block.match(new RegExp(`<${tag}>([\\s\\S]*?)</${tag}>`)) || [])[1] ||
      ''
    )
      .replace(/<!\[CDATA\[|\]\]>/g, '')
      .trim();

  const results =
    [...xml.matchAll(/<item>[\s\S]*?<\/item>/g)]
      .map(m => ({
        title: pick(m[0], 'title'),
        url: pick(m[0], 'link'),
        articleDate: pick(m[0], 'pubDate').slice(0, 10)
      }))
      .filter(a =>
        a.title &&
        a.url &&
        a.articleDate.startsWith(`${TARGET_MONTH}-`)
      );

  console.log(
    `보험신보 RSS 대상월 기사: ${results.length}건 (최근 50건 범위만 포함)`
  );

  return results;

}


/* =========================================================
   보험신보 신상품 목록 (직접 주소 조립 + 섹션 확인)

   사이트 pagination href가 가끔 섹션코드(S2N19)를 잃어
   전체 최신기사 목록으로 바뀌는 문제가 있어,
   page 주소를 직접 만들고 페이지 제목이 '신상품'인지 확인한다.
   아니면 새 브라우저 세션으로 최대 4회 재시도한다.
========================================================= */

/*
  수집 모드
  - section: 신상품 섹션 목록 (기본)
  - search : 해외 서버(GitHub)에서 섹션 목록이 '전체' 목록으로 바뀌어 오는 경우가 있어,
             이때는 사이트 검색('출시')으로 대신 수집한다. 검색 페이지는 정상 응답함.
*/
const INSWEEK_MODES = {

  /*
    해외 서버에서는 사이트가 실제로 쓰는 주소 형식일 때만 정상 응답하는 경우가 많아
    조건을 덧붙이지 않고 사이트 링크와 똑같은 형식으로 만든다.
    - 1페이지: 메뉴 링크 그대로
    - 2페이지~: 사이트 pagination 링크 형식 (page, total, 섹션코드, view_type)
  */
  section: {
    url: (pageNo, state) =>
      pageNo === 1
        ? INSWEEK_URL
        : `https://www.insweek.co.kr/news/articleList.html?page=${pageNo}&total=${state.total || ''}&sc_sub_section_code=S2N19&view_type=sm`,
    valid: title => title.includes('신상품')
  },

  search: {
    url: pageNo => `https://www.insweek.co.kr/news/articleList.html?view_type=sm&sc_area=A&sc_word=${encodeURIComponent('출시')}&page=${pageNo}`,
    valid: title => title.includes('출시')
  }

};


async function collectInsweekListDirect(
  browser
) {

  /* 테스트용: INSWEEK_FORCE_SEARCH=1 이면 검색 방식만 사용 */
  if (process.env.INSWEEK_FORCE_SEARCH === '1') {
    return await collectInsweekByMode(browser, 'search');
  }

  try {

    return await collectInsweekByMode(browser, 'section');

  } catch (e) {

    console.log(`보험신보 신상품 섹션 수집 실패 → 검색('출시') 방식으로 수집: ${e.message}`);

    return await collectInsweekByMode(browser, 'search');

  }

}


async function collectInsweekByMode(
  browser,
  modeName
) {

  const mode = INSWEEK_MODES[modeName];
  const start = `${TARGET_MONTH}-01`;
  const map = new Map();
  const state = { total: '' };

  for (let pageNo = 1; pageNo <= 25; pageNo++) {

    let items = null;

    for (let attempt = 1; attempt <= 3 && !items; attempt++) {

      const context = await browser.newContext({ locale: 'ko-KR' });
      const page = await context.newPage();

      try {

        await page.goto(
          mode.url(pageNo, state),
          { waitUntil: 'domcontentloaded', timeout: 45000 }
        );

        await page.waitForTimeout(1200);

        const title = await page.title();

        if (!mode.valid(title)) {
          console.log(`보험신보(${modeName}) ${pageNo}페이지: 잘못된 페이지 (${title}) → 재시도 ${attempt}/3`);
          continue;
        }

        /* 사이트 pagination 링크의 total 값 저장 (2페이지~ 주소에 사용) */
        if (!state.total) {
          state.total =
            await page.evaluate(() => {
              const a = [...document.querySelectorAll('a[href*="total="]')]
                .find(x => x.href.includes('S2N19'));
              return a ? new URL(a.href).searchParams.get('total') || '' : '';
            });
        }

        items = await extractCurrentList(page);

      } catch (e) {

        console.log(`보험신보(${modeName}) ${pageNo}페이지 오류 → 재시도 ${attempt}/3: ${e.message}`);

      } finally {

        await context.close();

      }

    }

    if (!items || !items.length) {
      throw new Error(`보험신보(${modeName}) ${pageNo}페이지를 확인하지 못했습니다.`);
    }

    let earliest = '9999-99-99';

    for (const item of items) {

      const articleDate = parseInsweekDate(item.dateText);

      if (!articleDate) {
        continue;
      }

      if (articleDate < earliest) {
        earliest = articleDate;
      }

      /* 검색 방식은 본문에만 '출시'가 있는 기사도 섞이므로 제목 기준으로 거름 */
      if (
        modeName === 'search' &&
        !/출시|개정|선보/.test(item.title)
      ) {
        continue;
      }

      if (articleDate.startsWith(`${TARGET_MONTH}-`)) {

        const url = item.url.split('#')[0];

        if (!map.has(url)) {
          map.set(url, { title: item.title, url, articleDate });
        }

      }

    }

    console.log(`보험신보(${modeName}) ${pageNo}페이지: ${items.length}건, 가장 이른 날짜 ${earliest}, 누적 ${map.size}건`);

    if (earliest < start) {
      break;
    }

  }

  return [...map.values()]
    .sort((a, b) => a.articleDate.localeCompare(b.articleDate));

}


async function collectInsweekList(
  browser
) {

  const start =
    `${TARGET_MONTH}-01`;


  const [
    targetYear,
    targetMonth
  ] =
    TARGET_MONTH
      .split('-')
      .map(Number);


  const endDay =
    new Date(
      Date.UTC(
        targetYear,
        targetMonth,
        0
      )
    )
      .getUTCDate();


  const end =
    `${TARGET_MONTH}-${String(endDay).padStart(2, '0')}`;


  const map =
    new Map();


  const signatures =
    new Set();


  /*
    안전장치용 최대 페이지.
    실제로는 목표월보다 오래된 날짜가 나오면 그 전에 종료한다.
  */

  const MAX_PAGES =
    50;


  const context =
    await browser.newContext();


  const page =
    await context.newPage();


  try {

    console.log(
      `보험신보 신상품 섹션 시작: ${INSWEEK_URL}`
    );


    const firstResponse =
      await page.goto(
        INSWEEK_URL,
        {
          waitUntil:
            'domcontentloaded',
          timeout:
            30000
        }
      );


    if (
      firstResponse &&
      !firstResponse.ok()
    ) {

      throw new Error(
        `보험신보 첫 페이지 HTTP ${firstResponse.status()}`
      );

    }


    await page
      .locator(
        'article#section-list ul.altlist-text > li.altlist-text-item, article#section-list ul.altlist-webzine > li.altlist-webzine-item'
      )
      .first()
      .waitFor({
        state:
          'attached',
        timeout:
          12000
      });


    let articles =
      await extractCurrentList(
        page
      );


    for (
      let pageNo = 1;
      pageNo <= MAX_PAGES;
      pageNo++
    ) {

      if (
        !articles.length
      ) {

        throw new Error(
          `보험신보 ${pageNo}페이지 기사목록이 비어 있습니다.`
        );

      }


      const signature =
        articles
          .map(
            item =>
              item.url
          )
          .join('|');


      if (
        signatures.has(
          signature
        )
      ) {

        throw new Error(
          `보험신보 ${pageNo}페이지 본문이 이전 페이지와 중복되었습니다.`
        );

      }


      signatures.add(
        signature
      );


      console.log(
        `보험신보 ${pageNo}페이지 수집 확정: ${articles.length}건`
      );


      console.log(
        `현재 URL: ${page.url()}`
      );


      console.log(
        `첫 기사: ${articles[0]?.dateText || '-'} | ${articles[0]?.title || '-'}`
      );


      const pageDates =
        [];


      for (
        const item
        of articles
      ) {

        if (
          !item.url ||
          !item.title ||
          !item.dateText
        ) {

          continue;

        }


        const articleDate =
          parseInsweekDate(
            item.dateText
          );


        if (
          !articleDate
        ) {

          continue;

        }


        pageDates.push(
          articleDate
        );


        console.log(
          `  ${articleDate} | ${item.title}`
        );


        if (
          articleDate >= start &&
          articleDate <= end
        ) {

          const title =
            clean(
              item.title
            );


          const articleUrl =
            item.url
              .split('#')[0];


          if (
            !map.has(
              articleUrl
            )
          ) {

            map.set(
              articleUrl,
              {
                title,
                url:
                  articleUrl,
                articleDate
              }
            );

          }

        }

      }


      console.log(
        `대상월 누적 기사: ${map.size}건`
      );


      const oldestDate =
        pageDates.length
          ? pageDates
              .slice()
              .sort()[0]
          : '';


      /*
        목록이 최신 → 과거 순서라고 보고,
        대상월 시작일 이전 날짜까지 내려오면 탐색 종료.
      */

      if (
        oldestDate &&
        oldestDate < start
      ) {

        console.log(
          `대상월 시작일(${start})보다 오래된 기사(${oldestDate})까지 확인되어 탐색 종료`
        );


        break;

      }


      if (
        pageNo === MAX_PAGES
      ) {

        console.warn(
          `보험신보 ${MAX_PAGES}페이지까지 확인했지만 대상월 시작일 이전 기사까지 도달하지 못했습니다.`
        );


        break;

      }


      const nextPageNo =
        pageNo + 1;


      const actualHref =
        await getActualPaginationHref(
          page,
          nextPageNo
        );


      if (
        !actualHref
      ) {

        throw new Error(
          `보험신보 현재 페이지에서 ${nextPageNo}페이지의 실제 pagination href를 찾지 못했습니다.`
        );

      }


      console.log(
        `보험신보 ${nextPageNo}페이지 실제 href 발견: ${actualHref}`
      );


      articles =
        await goToActualPaginationHref(
          page,
          actualHref,
          nextPageNo,
          signature
        );

    }

  } finally {

    await context.close();

  }


  const results =
    [
      ...map.values()
    ]
      .sort(
        (a, b) =>
          a.articleDate
            .localeCompare(
              b.articleDate
            )
      );


  console.log(
    `보험신보 ${TARGET_MONTH} 대상월 기사: ${results.length}건`
  );


  for (
    const article
    of results
  ) {

    console.log(
      `${article.articleDate} | ${article.title}`
    );

  }


  return results;

}


/* =========================================================
   보험신보 기사 본문 읽기
========================================================= */

async function enrichArticles(
  browser,
  articles
) {

  const page =
    await browser.newPage();


  const out = [];


  try {

    for (
      const article
      of articles
    ) {

      let body = '';


      try {

        await page.goto(
          article.url,
          {

            waitUntil:
              'domcontentloaded',

            timeout:
              30000

          }
        );


        await page.waitForTimeout(
          500
        );


        body =
          await page.evaluate(
            () => {

              const selectors = [

                '[itemprop="articleBody"]',

                '#article-view-content-div',

                '.article-view-content-div',

                '.article-body',

                '.article-content',

                'article',

                'main'

              ];


              for (
                const selector
                of selectors
              ) {

                const el =
                  document.querySelector(
                    selector
                  );


                const text =
                  el &&
                  (
                    el.innerText ||
                    el.textContent ||
                    ''
                  ).trim();


                if (
                  text &&
                  text.length > 100
                ) {

                  return text;

                }

              }


              return (
                document.body &&
                document.body.innerText
              ) || '';

            }
          );


      } catch (e) {

        console.log(
          `보험신보 본문 실패: ${article.title}`
        );


        console.log(
          e.message
        );

      }


      out.push({

        ...article,

        body:
          clean(
            body
          ).slice(
            0,
            9000
          )

      });

    }

  } finally {

    await page.close();

  }


  return out;

}


/* =========================================================
   생명보험 기사 필터
========================================================= */

const NEW_PRODUCT_TITLE_RE =
  /출시|선보|신상품|새\s?상품|신규\s?상품|론칭|런칭|판매\s?개시|배타적\s?사용권|개정|리뉴얼|업그레이드|새롭게|첫\s?선/;

// 따옴표 안 상품명: ‘100세까지 암케어보험’, "○○연금" 등
const PRODUCT_NAME_TITLE_RE =
  /[‘'“"][^‘'“"’”]{2,40}(보험|연금|플랜|케어)[^‘'“"’”]{0,10}[’'”"]/;

const NON_PRODUCT_TITLE_RE =
  /수상|표창|시상|사회공헌|봉사|기부|후원|결의|인사|임원|CEO|대표이사|실적|순이익|당기순|콜옵션|자본|신종자본|채권|소송|제재|과징금|결산|캠페인|협약식|MOU|멤버십|회원|포인트|구독|리워드|쿠폰/;

function isNewProductArticle(title) {

  const t =
    String(title || '');

  if (
    NON_PRODUCT_TITLE_RE.test(t)
  ) {
    return false;
  }

  return (
    NEW_PRODUCT_TITLE_RE.test(t) ||
    PRODUCT_NAME_TITLE_RE.test(t)
  );

}


function filterLifeInsuranceArticles(
  articles
) {

  const results =
    articles.filter(
      article => {

        const title =
          article.title ||
          '';


        const text =
          `${article.title} ${article.body}`;


        /*
          제목에 생명보험사명 존재
        */

        const titleHasLifeCompany =
          LIFE_COMPANY_KEYWORDS.some(
            keyword =>
              title.includes(
                keyword
              )
          );


        /*
          본문에 생명보험사명 존재
        */

        const bodyHasLifeCompany =
          LIFE_COMPANY_KEYWORDS.some(
            keyword =>
              text.includes(
                keyword
              )
          );


        if (
          !titleHasLifeCompany &&
          !bodyHasLifeCompany
        ) {

          return false;

        }


        /*
          제목 자체가 손보기사면 제외
        */

        const titleHasExcludedKeyword =
          EXCLUDE_KEYWORDS.some(
            keyword =>
              title.includes(
                keyword
              )
          );


        if (
          titleHasExcludedKeyword &&
          !titleHasLifeCompany
        ) {

          return false;

        }


        /*
          신상품 기사만: 제목에 출시·개정 표현이나 ‘○○보험’ 상품명이 있어야 하고,
          수상·사회공헌·실적 등 일반 뉴스는 제외
        */

        if (
          !isNewProductArticle(
            title
          )
        ) {

          return false;

        }


        return true;

      }
    );


  console.log(
    `보험신보 생명보험 신상품 기사 필터 후: ${results.length}건`
  );


  for (
    const article
    of results
  ) {

    console.log(
      `${article.articleDate} | ${article.title}`
    );

  }


  return results;

}


/* =========================================================
   보험신보 5건 선정

   1~10일  : 1건
   11~20일 : 2건
   21~말일 : 2건
========================================================= */


/* =========================================================
   보험신보 신상품 기사 → 엑셀 정리
   - '보험신보 신상품 기사' 시트: 대상월 수집 기사 전부
   - '통합본' 시트: 기사와 매칭된 상품 행에 '기사 주요특징', '관련 기사' 열 추가
========================================================= */

function addArticleSheet(articles, lifeSet) {

  if (!fs.existsSync(EXCEL_FILE)) {
    console.warn(`엑셀 없음, 기사 시트 건너뜀: ${EXCEL_FILE}`);
    return false;
  }

  const wb = XLSX.readFile(EXCEL_FILE);
  const ws = wb.Sheets['통합본'];
  const rows = ws ? XLSX.utils.sheet_to_json(ws, { defval: '' }) : [];

  const keys = [];
  const seen = new Set();
  for (const r of rows) {
    const name = String(r['정리상품명'] || r['상품명'] || '').split('_')[0].trim();
    const k = `${r['보험회사명']}|${name}`;
    if (!seen.has(k)) { seen.add(k); keys.push({ company: r['보험회사명'], name, key: k }); }
  }

  const matchByKey = new Map();
  const sheetRows = articles.map(a => {
    const isLife = lifeSet.has(a.url);
    const hits = isLife ? matchProducts(a, keys) : [];
    for (const h of hits) {
      if (!matchByKey.has(h.key)) matchByKey.set(h.key, a);
    }
    const f = a.features || [];
    return {
      게재일: a.articleDate || '',
      업권: isLife ? '생명보험' : '기타(손해보험 등)',
      회사명: String(a.title || '').split(/[,，]/)[0].trim(),
      기사제목: a.title || '',
      '상품명(기사)': a.productName || '',
      주요특징1: f[0] || '',
      주요특징2: f[1] || '',
      주요특징3: f[2] || '',
      '매칭 공시상품': hits.map(h => h.name).join(' / '),
      기사URL: a.url || '',
      // 엑셀 셀 최대 32,767자
      '기사 본문': cleanBody(a.body || '').slice(0, 32000)
    };
  });

  // 생명보험 기사 먼저, 같은 업권 안에서는 최신 게재일 순
  sheetRows.sort((a, b) =>
    (a.업권 === '생명보험' ? 0 : 1) - (b.업권 === '생명보험' ? 0 : 1) ||
    String(b.게재일).localeCompare(String(a.게재일))
  );
  const wsArt = XLSX.utils.json_to_sheet(sheetRows);
  wsArt['!cols'] = [
    { wch: 11 }, { wch: 14 }, { wch: 14 }, { wch: 50 }, { wch: 34 },
    { wch: 60 }, { wch: 60 }, { wch: 60 }, { wch: 40 }, { wch: 62 }, { wch: 120 }
  ];
  const name = '보험신보 신상품 기사';
  if (wb.SheetNames.includes(name)) {
    delete wb.Sheets[name];
    wb.SheetNames.splice(wb.SheetNames.indexOf(name), 1);
  }
  XLSX.utils.book_append_sheet(wb, wsArt, name);

  // 통합본에 기사 열 추가 (기존 셀은 그대로 두고 오른쪽에 두 열만 씀)
  if (ws && ws['!ref']) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    const headers = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: range.s.r, c })];
      headers.push(cell ? String(cell.v) : '');
    }
    let cFeat = headers.indexOf('기사 주요특징');
    let cUrl = headers.indexOf('관련 기사');
    if (cFeat < 0) { cFeat = range.e.c + 1; }
    if (cUrl < 0) { cUrl = Math.max(range.e.c, cFeat) + 1; }
    ws[XLSX.utils.encode_cell({ r: 0, c: cFeat })] = { t: 's', v: '기사 주요특징' };
    ws[XLSX.utils.encode_cell({ r: 0, c: cUrl })] = { t: 's', v: '관련 기사' };
    rows.forEach((r, i) => {
      const nameK = String(r['정리상품명'] || r['상품명'] || '').split('_')[0].trim();
      const a = matchByKey.get(`${r['보험회사명']}|${nameK}`);
      if (!a) return;
      ws[XLSX.utils.encode_cell({ r: i + 1, c: cFeat })] = { t: 's', v: (a.features || []).map(x => '• ' + x).join('\n') };
      ws[XLSX.utils.encode_cell({ r: i + 1, c: cUrl })] = { t: 's', v: a.url };
    });
    range.e.c = Math.max(range.e.c, cFeat, cUrl);
    ws['!ref'] = XLSX.utils.encode_range(range);
    if (ws['!cols']) { ws['!cols'][cFeat] = { wch: 70 }; ws['!cols'][cUrl] = { wch: 60 }; }
  }

  XLSX.writeFile(wb, EXCEL_FILE);
  console.log(`엑셀에 보험신보 기사 정리: ${sheetRows.length}건, 공시상품 매칭 ${matchByKey.size}개`);
  return true;
}

async function reuploadExcel() {
  const url = process.env.UPLOAD_URL || '';
  const secret = process.env.UPLOAD_SECRET || '';
  if (!url || !secret) { console.log('Drive 재업로드 건너뜀: UPLOAD_URL/UPLOAD_SECRET 없음'); return; }
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      secret, action: 'upload', folderType: 'merged',
      fileName: path.basename(EXCEL_FILE),
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      base64: fs.readFileSync(EXCEL_FILE).toString('base64')
    })
  });
  console.log(`Drive 재업로드(기사 시트 포함): HTTP ${res.status}`);
}

function pickRandomFive(articles) {
  const a = [...articles];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a.slice(0, 5).sort((x, y) => String(y.articleDate).localeCompare(String(x.articleDate)));
}

function selectFiveArticles(
  articles
) {

  const bucket1 = articles.filter(article => {
    const day = Number(article.articleDate.slice(8, 10));
    return day >= 1 && day <= 10;
  });

  const bucket2 = articles.filter(article => {
    const day = Number(article.articleDate.slice(8, 10));
    return day >= 11 && day <= 20;
  });

  const bucket3 = articles.filter(article => {
    const day = Number(article.articleDate.slice(8, 10));
    return day >= 21;
  });

  const picked = [
    ...seededPick(bucket1, 1, `${TARGET_MONTH}|1-10`),
    ...seededPick(bucket2, 2, `${TARGET_MONTH}|11-20`),
    ...seededPick(bucket3, 2, `${TARGET_MONTH}|21-end`)
  ];

  const uniquePicked = [];
  const used = new Set();

  for (const item of picked) {
    if (!item || used.has(item.url)) {
      continue;
    }
    used.add(item.url);
    uniquePicked.push(item);
  }

  if (uniquePicked.length < 5) {
    const remaining = articles.filter(article => !used.has(article.url));

    uniquePicked.push(
      ...seededPick(
        remaining,
        5 - uniquePicked.length,
        `${TARGET_MONTH}|fallback`
      )
    );
  }

  return uniquePicked.slice(0, 5);
}


/* =========================================================
   생보협회 공시상품 카드
========================================================= */

function buildBenefitBlock(
  label,
  value
) {

  return `

<table
  width="100%"
  cellpadding="0"
  cellspacing="0"
  border="0"
  role="presentation"
  style="
    margin-top:8px;
    background:#FAFAFA;
    border:1px solid #EEEEEE;
    border-radius:7px;
  "
>

<tr>

<td style="
  padding:10px 12px;
">

  <p style="
    margin:0 0 4px 0;
    font-size:10px;
    font-weight:800;
    color:#FF5E1F;
    letter-spacing:0.2px;
  ">
    ${escapeHtml(label)}
  </p>

  <p style="
    margin:0;
    font-size:12px;
    color:#555555;
    line-height:1.75;
  ">
    ${escapeHtml(value || '-')}
  </p>

</td>

</tr>

</table>

`;

}


/* =========================================================
   주요 특약 블록 (상품유형별 카드 내부)
========================================================= */

const NEW_BADGE =
  '<span style="display:inline-block;font-size:10px;font-weight:800;color:#ffffff;background:#FF5E1F;border-radius:3px;padding:1px 5px;margin-right:5px;vertical-align:1px;">NEW</span>';


function buildArticleSummaryHtml(
  r
) {

  if (!r.기사요약) {
    return '';
  }

  return `<br><span style="display:inline-block;margin-top:4px;color:#555555;">
    <b style="color:#E84E12;">기사 요약</b> ${escapeHtml(r.기사요약)}
    ${r.기사URL ? ` <a href="${escapeHtml(r.기사URL)}" target="_blank" style="color:#999999;">[원문]</a>` : ''}
  </span>`;

}


function buildRiderBlock(
  riders,
  title = '주요 특약'
) {

  if (
    !riders.length
  ) {
    return '';
  }

  const items =
    riders
      .map(r => `
        <p style="margin:0 0 7px 0;font-size:12px;line-height:1.65;color:#444444;">
          ${r.신규 ? NEW_BADGE : ''}<b>${escapeHtml(r.특약명)}</b>
          ${r.부여기간 ? `<br><span style="color:#888888;">배타적 사용권 ${escapeHtml(r.부여기간)}</span>` : ''}
          ${r.지급사유 ? `<br><span style="color:#777777;">${escapeHtml(r.지급사유)}</span>` : ''}
          ${buildArticleSummaryHtml(r)}
        </p>`)
      .join('');

  return `
    <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"
      style="margin-top:8px;background:#FFFCFA;border:1px solid #FFE3D6;border-radius:7px;">
      <tr>
        <td style="padding:10px 12px 4px 12px;">
          <p style="margin:0 0 7px 0;font-size:11px;font-weight:800;color:#E84E12;">${escapeHtml(title)}</p>
          ${items}
        </td>
      </tr>
    </table>`;

}


/* =========================================================
   배타적 사용권 ↔ 보험신보 기사 매칭
   (특약명/상품명 키워드 또는 '회사명 + 배타적' 제목)
========================================================= */

function compactKey(text) {

  return String(text || '')
    .replace(/\([^)]*\)|\[[^\]]*\]/g, '')
    .replace(/무배당|\(무\)|갱신형|특약|보험/g, '')
    .replace(/[\s'"‘’“”·ㆍ_\-]/g, '')
    .toLowerCase();

}


/*
  신상품 섹션에 없으면 보험신보 전체 검색 (예: '보험가 소식' 섹션 기사)
*/
async function searchInsweekArticle(
  browser,
  x
) {

  const base =
    String(x.상품명 || '')
      .replace(/\([^)]*\)|\[[^\]]*\]/g, '')
      .replace(/무배당/g, '')
      .trim();

  const words =
    [...new Set([base, base.replace(/특약$/, '')])]
      .filter(w => w.length >= 4);

  const page =
    await browser.newPage();

  try {

    for (const w of words) {

      await page.goto(
        `https://www.insweek.co.kr/news/articleList.html?sc_area=A&view_type=sm&sc_word=${encodeURIComponent(w)}`,
        { waitUntil: 'domcontentloaded', timeout: 30000 }
      );

      await page.waitForTimeout(1500);

      const found =
        await page.$$eval(
          'article#section-list h2.altlist-subject a[href*="articleView.html"]',
          as => as.map(a => ({ title: a.innerText.trim(), url: a.href }))
        );

      if (found.length) {
        return found[0];
      }

    }

  } catch (e) {

    console.log(`보험신보 검색 실패: ${x.상품명} / ${e.message}`);

  } finally {

    await page.close();

  }

  return null;

}


async function attachExclusiveArticles(
  browser,
  exclusives,
  articles
) {

  for (const x of exclusives) {

    const key = compactKey(x.상품명);
    const company = String(x.보험회사명 || '').replace(/생명.*$/, '');

    let hit =
      articles.find(a =>
        key.length >= 4 &&
        compactKey(a.title).includes(key)
      ) ||
      articles.find(a =>
        a.title.includes(company) &&
        /배타적/.test(a.title)
      ) ||
      articles.find(a =>
        key.length >= 4 &&
        a.title.includes(company) &&
        compactKey(a.body).includes(key)
      );

    if (!hit) {

      const found =
        await searchInsweekArticle(
          browser,
          x
        );

      if (found) {

        const [withBody] =
          await enrichArticles(
            browser,
            [found]
          );

        hit = withBody || null;

      }

    }

    if (hit) {

      x.기사제목 = hit.title;
      x.기사URL = hit.url;
      x.기사요약 = summarizeArticle(hit.body);

      console.log(`배타적사용권 기사 매칭: ${x.보험회사명} ${x.상품명} → ${hit.title}`);

    } else {

      console.log(`배타적사용권 기사 없음: ${x.보험회사명} ${x.상품명}`);

    }

  }

}


/* 배타적 사용권 항목 → 상품유형별 카드 형태 */
function exclusiveToCard(
  x
) {

  return {
    카테고리: x.카테고리 || '배타적 사용권',
    보험회사명: x.보험회사명,
    상품명: x.공시상품 || x.상품명,
    정리상품명: x.공시상품 || x.상품명,
    상품형태: '',
    급부명칭: '',
    지급사유: '',
    지급금액: '',
    배타적: true,
    주요특약: [
      {
        특약명: x.상품명,
        부여기간: x.부여기간,
        지급사유: x.지급사유,
        기사요약: x.기사요약,
        기사URL: x.기사URL,
        신규: true
      }
    ]
  };

}


/* =========================================================
   이달 배타적 사용권 획득 섹션
   (부여기간 시작일이 대상월인 항목만)
========================================================= */

function buildExclusiveSection(
  items,
  listUrl
) {

  if (
    !items.length
  ) {
    return '';
  }

  const list =
    items
      .map(r => `
        <p style="margin:0 0 11px 0;font-size:12px;line-height:1.65;color:#444444;">
          ${NEW_BADGE}<b>${escapeHtml(r.상품명)}</b>
          <span style="color:#999999;">| ${escapeHtml(r.보험회사명)}</span>
          <br><span style="color:#888888;">부여기간 ${escapeHtml(r.부여기간)}</span>
          ${r.지급사유 ? `<br><span style="color:#777777;">${escapeHtml(r.지급사유)}</span>` : ''}
          ${buildArticleSummaryHtml(r)}
        </p>`)
      .join('');

  return `
<tr>
<td style="padding:25px 28px 18px 28px;border-bottom:1px solid #eeeeee;">
  <span style="display:inline-block;font-size:11px;font-weight:700;color:#ffffff;background:#FF5E1F;padding:4px 10px;border-radius:3px;letter-spacing:1px;">EXCLUSIVE RIGHT</span>
  <h2 style="font-size:18px;font-weight:800;color:#222222;margin:11px 0 4px 0;">이달 배타적 사용권 획득</h2>
  <p style="font-size:12px;color:#999999;margin:0 0 14px 0;">
    생명보험협회 신상품심의위원회에서 이달 배타적 사용권이 부여된 상품·특약입니다. (총 ${items.length}건)
    상품 카드의 <b>NEW</b> 표시도 이 목록에 해당하는 특약에만 붙습니다.
    ${listUrl ? `<a href="${escapeHtml(listUrl)}" target="_blank" style="color:#E84E12;">협회 목록 보기</a>` : ''}
  </p>
  ${list}
</td>
</tr>`;

}


function buildDisclosureCards(
  samples
) {

  return samples

    .map(
      (
        item,
        index
      ) => {

        const variants = clean(
          item.상품형태 || ''
        )
          .split('|')
          .map(x => clean(x))
          .filter(Boolean);

        const variantHtml = variants.length
          ? `
            <p style="
              margin:0 0 10px 0;
              font-size:11px;
              color:#8A5A44;
              line-height:1.8;
            ">
              ${variants
                .map(v => `<span style="display:inline-block;background:#FFF3ED;border:1px solid #FFD8C8;border-radius:999px;padding:2px 7px;margin:0 4px 4px 0;">${escapeHtml(v)}</span>`)
                .join('')}
            </p>
          `
          : '';

        const isSavingCategory = [
          '연금',
          '저축',
          '교육'
        ].includes(clean(item.카테고리));

        const hasBenefit = Boolean(
          clean(item.급부명칭) ||
          clean(item.지급사유) ||
          clean(item.지급금액)
        );

        const benefitHtml = (isSavingCategory || item.배타적)
          ? ''
          : hasBenefit
            ? [
                buildBenefitBlock('급부명칭', item.급부명칭),
                buildBenefitBlock('지급사유', item.지급사유),
                buildBenefitBlock('지급금액', item.지급금액)
              ].join('')
            : `
              <table
                width="100%"
                cellpadding="0"
                cellspacing="0"
                border="0"
                role="presentation"
                style="margin-top:8px;background:#FAFAFA;border:1px solid #EEEEEE;border-radius:7px;"
              >
                <tr>
                  <td style="padding:10px 12px;font-size:12px;color:#888888;line-height:1.7;">
                    급부 상세 미표기
                  </td>
                </tr>
              </table>
            `;

        return `

<tr>

  <td style="
    padding:20px 28px;
    border-bottom:1px solid #eeeeee;
  ">

    <table
      width="100%"
      cellpadding="0"
      cellspacing="0"
      border="0"
      role="presentation"
    >

      <tr>

        <td style="
          width:42px;
          vertical-align:top;
        ">

          <div style="
            width:30px;
            height:30px;
            line-height:30px;
            text-align:center;
            border-radius:50%;
            background:#FFF0EA;
            color:#FF5E1F;
            font-size:12px;
            font-weight:800;
          ">

            ${String(index + 1).padStart(2, '0')}

          </div>

        </td>


        <td style="vertical-align:top;">

          <p style="
            margin:0 0 5px 0;
            font-size:11px;
            font-weight:800;
            color:#FF5E1F;
          ">
            ${escapeHtml(item.카테고리)}
          </p>


          <p style="
            margin:0 0 4px 0;
            font-size:12px;
            font-weight:700;
            color:#777777;
            line-height:1.5;
          ">
            ${escapeHtml(item.보험회사명 || '')}
          </p>


          <p style="
            margin:0 0 8px 0;
            font-size:15px;
            font-weight:800;
            color:#222222;
            line-height:1.55;
          ">
            ${escapeHtml(
              item.정리상품명 ||
              item.상품명 ||
              '해당 월 판매개시 상품 없음'
            )}
          </p>

          ${variantHtml}

          ${benefitHtml}

          ${buildRiderBlock(item.주요특약 || [], item.배타적 ? '배타적 사용권 획득' : '주요 특약')}

        </td>

      </tr>

    </table>

  </td>

</tr>

`;

      }
    )

    .join('');

}


/* =========================================================
   보험신보 카드
========================================================= */

/* =========================================================
   보험신보 기사 본문 → 상품내용 1~2문장 요약
   (기사 리드문이 대개 상품 소개이므로 앞 1~2문장 사용)
========================================================= */

function summarizeArticle(
  body
) {

  let text =
    String(body || '')
      .replace(/\s+/g, ' ')
      .replace(/^[\s\S]*?\[보험신보[^\]]*\]\s*/, '')
      .replace(/[^\s]+@[^\s]+/g, '')
      .trim();

  const sentences =
    (text.match(/[\s\S]+?(?:다|요|음)\.(?=\s|$)/g) || [])
      .map(s => s.trim())
      .filter(s => s.length >= 15);

  if (!sentences.length) {
    return '';
  }

  let summary =
    sentences[0];

  if (
    sentences[1] &&
    (summary + ' ' + sentences[1]).length <= 220
  ) {
    summary += ' ' + sentences[1];
  }

  return summary.length > 240
    ? summary.slice(0, 237) + '…'
    : summary;

}


function buildNewsCards(
  articles
) {

  return articles

    .map(
      (
        article,
        index
      ) => `

<tr>

  <td style="
    padding:20px 28px;
    border-bottom:1px solid #eeeeee;
  ">

    <table
      width="100%"
      cellpadding="0"
      cellspacing="0"
      border="0"
      role="presentation"
    >

      <tr>

        <td style="
          width:42px;
          vertical-align:top;
        ">

          <div style="
            width:30px;
            height:30px;
            line-height:30px;
            text-align:center;
            border-radius:50%;
            background:#FFF0EA;
            color:#FF5E1F;
            font-size:12px;
            font-weight:800;
          ">
            ${String(index + 1).padStart(2, '0')}
          </div>

        </td>


        <td style="vertical-align:top;">

          <p style="
            margin:0 0 9px 0;
            font-size:15px;
            font-weight:800;
            color:#222222;
            line-height:1.6;
          ">
            <a
              href="${escapeHtml(article.url)}"
              target="_blank"
              style="
                color:#222222;
                text-decoration:underline;
              "
            >
              ${escapeHtml(article.title)}
            </a>
          </p>

          ${summarizeArticle(article.body) ? `
          <p style="
            margin:0 0 9px 0;
            font-size:13px;
            color:#555555;
            line-height:1.65;
          ">
            ${escapeHtml(summarizeArticle(article.body))}
          </p>` : ''}


          <p style="
            margin:0;
            font-size:11px;
            color:#aaaaaa;
          ">
            보험신보 |
            ${escapeHtml(article.articleDate)}
          </p>

        </td>

      </tr>

    </table>

  </td>

</tr>

`
    )

    .join('');

}


/* =========================================================
   상품유형별 건수
========================================================= */

function buildCategoryCountRows(
  counts
) {

  const items = CATEGORY_ORDER.map(
    category => ({
      category,
      count: Number(counts?.[category] || 0)
    })
  )
    .filter(item => item.count > 0);

  const rows = [];

  for (let i = 0; i < items.length; i += 3) {
    const group = items.slice(i, i + 3);

    while (group.length < 3) {
      group.push(null);
    }

    rows.push(`
      <tr>
        ${group.map((item, colIndex) => `
          <td style="
            padding:6px ${colIndex === 2 ? '0' : '10px'} 6px ${colIndex === 0 ? '0' : '10px'};
            width:33.33%;
            vertical-align:top;
          ">
            ${item
              ? `<span style="font-size:12px;color:#666666;white-space:nowrap;">${escapeHtml(item.category)}</span><br><strong style="font-size:12px;color:#222222;">${item.count}건</strong>`
              : ''}
          </td>
        `).join('')}
      </tr>
    `);
  }

  return rows.join('');
}


/* =========================================================
   뉴스레터 전체 HTML
========================================================= */

/* =========================================================
   뉴스레터 디자인 (포스터형 2단 레이아웃)
   컬러: 우체국금융개발원 로고 (레드·오렌지·골드 + 차콜)
========================================================= */

const LOGO_URL =
  'https://raw.githubusercontent.com/posid0070/klia-excel-collector/main/v5/assets/logo.png';

/* 상단 제목 이미지 (월별 01~12) */
const TITLE_IMG_URL = month =>
  `https://raw.githubusercontent.com/posid0070/klia-excel-collector/main/v5/assets/title_${String(month).padStart(2, '0')}.png`;

/*
  컬러 팔레트: #F47321(오렌지) · #8EA8C3(슬레이트 블루) · #B4D7CD(민트) · #FFEEB3(옐로)
  (키 이름은 기존 코드 호환용)
*/
const C = {
  red: '#F47321',        // 메인 포인트 (오렌지)
  redDark: '#C25A17',    // 포인트 텍스트 (진한 오렌지)
  orange: '#5A7390',     // 보조 텍스트/라벨 (진한 슬레이트)
  gold: '#8EA8C3',       // 보조 포인트 (슬레이트 블루)
  mint: '#B4D7CD',
  yellow: '#FFEEB3',
  ink: '#26303B',
  gray: '#6B7580',
  line: '#E2E8EC',
  bg: '#F4F6F7',
  tintRed: '#FFEEB3',    // 상품유형 태그 배경 (옐로)
  tintSlate: '#EEF3F8',  // 상품명 블록 배경
  tintMint: '#EAF4F1'
};

const NEW_TAG =
  `<span style="display:inline-block;font-size:9px;font-weight:800;color:#ffffff;background:${C.red};border-radius:3px;padding:1px 4px;margin-right:4px;vertical-align:1px;">NEW</span>`;


function cut(text, max) {

  const s = clean(text);
  return s.length > max ? s.slice(0, max - 1) + '…' : s;

}


/* 섹션 제목 (영문 라벨 + 국문 제목 + 설명) */
function sectionTitle(label, title, desc) {

  return `
    <p style="margin:0;font-size:10px;font-weight:800;letter-spacing:1.5px;color:${C.orange};">${label}</p>
    <p style="margin:3px 0 0 0;font-size:17px;font-weight:800;color:${C.ink};">${escapeHtml(title)}</p>
    <table cellpadding="0" cellspacing="0" border="0" role="presentation" style="margin:7px 0 6px 0;"><tr>
      <td style="width:24px;height:3px;background:${C.red};font-size:0;line-height:0;">&nbsp;</td>
      <td style="width:12px;height:3px;background:${C.gold};font-size:0;line-height:0;">&nbsp;</td>
      <td style="width:8px;height:3px;background:${C.mint};font-size:0;line-height:0;">&nbsp;</td>
      <td style="width:6px;height:3px;background:${C.yellow};font-size:0;line-height:0;">&nbsp;</td>
    </tr></table>
    ${desc ? `<p style="margin:0 0 10px 0;font-size:11px;color:#9A9A9A;line-height:1.6;">${desc}</p>` : ''}`;

}


/* 2단 그리드 (모바일에서는 1단) */
function twoColGrid(cells) {

  const rows = [];

  for (let i = 0; i < cells.length; i += 2) {
    rows.push(`
      <tr>
        <td class="col" width="50%" style="width:50%;padding:6px 6px 6px 0;vertical-align:top;">${cells[i]}</td>
        <td class="col" width="50%" style="width:50%;padding:6px 0 6px 6px;vertical-align:top;">${cells[i + 1] || ''}</td>
      </tr>`);
  }

  return `<table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation">${rows.join('')}</table>`;

}


/* 카드 틀 */
function cardBox(inner, accent = C.red) {

  return `
    <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"
      style="background:#ffffff;border:1px solid ${C.line};border-top:3px solid ${accent};border-radius:8px;">
      <tr><td style="padding:13px 15px 12px 15px;">${inner}</td></tr>
    </table>`;

}


/* 상품유형별 신상품 카드 (축약형) */
function compactProductCard(item) {

  const variants = clean(item.상품형태 || '')
    .split('|').map(clean).filter(Boolean);

  const saving = ['연금', '저축', '교육'].includes(clean(item.카테고리));

  /* 주계약: 급부명칭·지급사유·지급금액 전문 표시 */
  const benefitRow = (label, value) => clean(value)
    ? `<tr>
         <td style="width:52px;padding:4px 6px 4px 0;vertical-align:top;font-size:10.5px;font-weight:800;color:${C.orange};white-space:nowrap;">${label}</td>
         <td style="padding:4px 0;vertical-align:top;font-size:11.5px;line-height:1.6;color:#3A424C;">${escapeHtml(value)}</td>
       </tr>`
    : '';

  const benefit = !saving && (clean(item.급부명칭) || clean(item.지급사유) || clean(item.지급금액))
    ? `<p style="margin:11px 0 3px 0;font-size:11px;font-weight:800;color:${C.redDark};">주계약</p>
       <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation" style="border-top:1px solid ${C.line};">
         ${benefitRow('급부명칭', item.급부명칭)}
         ${benefitRow('지급사유', item.지급사유)}
         ${benefitRow('지급금액', item.지급금액)}
       </table>`
    : '';

  const riders = (item.주요특약 || []).slice(0, 3);

  const riderHtml = riders.length
    ? `<p style="margin:10px 0 3px 0;font-size:11px;font-weight:800;color:${C.redDark};">주요 특약</p>
       <p style="margin:0;padding-top:4px;border-top:1px solid ${C.line};font-size:11.5px;line-height:1.75;color:#3A424C;">
         ${riders.map(r => `${r.신규 ? NEW_TAG : '· '}${escapeHtml(r.특약명)}`).join('<br>')}
       </p>`
    : '';

  /* 상품명 + 상품형태(해약환급금 미지급형 등)는 별도 블록 */
  const nameBlock = `
    <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"
      style="margin-top:8px;background:${C.tintSlate};border-left:3px solid ${C.gold};border-radius:4px;">
      <tr><td style="padding:9px 11px;">
        <p style="margin:0;font-size:13.5px;font-weight:800;line-height:1.45;color:${C.ink};">${escapeHtml(item.정리상품명 || item.상품명 || '')}</p>
        ${variants.length ? `<p style="margin:6px 0 0 0;line-height:1.9;">${variants.map(v => `<span style="display:inline-block;font-size:10.5px;color:${C.orange};background:#ffffff;border:1px solid #D5DEE8;border-radius:999px;padding:1px 7px;margin:0 3px 0 0;">${escapeHtml(v)}</span>`).join('')}</p>` : ''}
      </td></tr>
    </table>`;

  return cardBox(`
    <span style="display:inline-block;font-size:10px;font-weight:800;color:${C.redDark};background:${C.tintRed};border-radius:999px;padding:2px 8px;">${escapeHtml(item.카테고리)}</span>
    <span style="font-size:11px;font-weight:700;color:${C.gray};margin-left:4px;">${escapeHtml(item.보험회사명 || '')}</span>
    ${nameBlock}
    ${benefit}
    ${riderHtml}
  `);

}


/* 배타적 사용권 카드 */
function compactExclusiveCard(items, listUrl) {

  if (!items.length) {
    return cardBox(`
      ${sectionTitle('EXCLUSIVE RIGHT', '이달 배타적 사용권 획득', '')}
      <p style="margin:0;font-size:12px;color:#888888;">이달 부여된 배타적 사용권이 없습니다.</p>`, C.orange);
  }

  const list = items.map(r => `
    <p style="margin:0 0 11px 0;font-size:12px;line-height:1.6;color:#444444;">
      ${NEW_TAG}<b style="color:${C.ink};">${escapeHtml(r.상품명)}</b><br>
      <span style="color:${C.gray};font-size:11px;">${escapeHtml(r.보험회사명)} · ${escapeHtml(r.부여기간)}</span>
      ${r.기사요약 ? `<br><span style="font-size:11.5px;color:#555555;">${escapeHtml(cut(r.기사요약, 150))}</span>${r.기사URL ? ` <a href="${escapeHtml(r.기사URL)}" target="_blank" style="font-size:11px;color:${C.orange};">원문</a>` : ''}` : ''}
    </p>`).join('');

  return cardBox(`
    ${sectionTitle('EXCLUSIVE RIGHT', '이달 배타적 사용권 획득',
      `생명보험협회 신상품심의위원회가 이달 부여한 상품·특약 (${items.length}건)${listUrl ? ` · <a href="${escapeHtml(listUrl)}" target="_blank" style="color:${C.orange};">협회 목록</a>` : ''}`)}
    ${list}`, C.orange);

}


/* 보험신보 신상품 5선 카드 */
function compactNewsCard(articles) {

  const list = articles.map((a, i) => {
    const summary = summarizeArticle(a.body);
    return `
      <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation" style="margin:0 0 10px 0;"><tr>
        <td style="width:24px;vertical-align:top;font-size:13px;font-weight:800;color:${C.gold};">${String(i + 1).padStart(2, '0')}</td>
        <td style="vertical-align:top;font-size:12px;line-height:1.6;color:#444444;">
          <a href="${escapeHtml(a.url)}" target="_blank" style="color:${C.ink};font-weight:700;text-decoration:none;">${escapeHtml(a.title)}</a>
          <span style="color:#AAAAAA;font-size:10.5px;"> ${escapeHtml(a.articleDate)}</span>
          ${summary ? `<br><span style="font-size:11.5px;color:#666666;">${escapeHtml(cut(summary, 120))}</span>` : ''}
        </td>
      </tr></table>`;
  }).join('');

  return cardBox(`
    ${sectionTitle('NEWS PICK', articles.length >= 5 ? '보험신보 신상품 5선' : '보험신보 신상품 기사', '제목을 누르면 기사 원문으로 이동합니다.')}
    ${list || `<p style="margin:0;font-size:12px;line-height:1.7;color:#888888;">이번 조사기간에는 보험신보 <b>신상품</b> 코너에 생명보험사 신상품 기사가 없습니다. 생명보험 신상품 현황은 위 생명보험협회 공시 기준 내용을 참고해 주세요.<br><a href="${INSWEEK_URL}" target="_blank" style="color:${C.ink};font-weight:700;">보험신보 신상품 코너 바로가기 →</a></p>`}`, C.gold);

}


function buildHtml(
  meta,
  articles
) {

  const [year, month] = TARGET_MONTH.split('-');
  const monthNumber = Number(month);

  const samples =
    (meta.newsletterSamples || [])
      .filter(item =>
        Number(meta.categoryProductCounts?.[clean(item.카테고리)] || 0) > 0
      );

  const exclusives = meta.exclusiveRights || [];

  const categoryChips =
    CATEGORY_ORDER
      .map(c => [c, Number(meta.categoryProductCounts?.[c] || 0)])
      .filter(([, n]) => n > 0)
      .map(([c, n]) => `<span style="display:inline-block;font-size:11px;color:${C.ink};background:#ffffff;border:1px solid ${C.line};border-radius:999px;padding:3px 9px;margin:0 4px 6px 0;">${escapeHtml(c)} <b style="color:${C.red};">${n}</b></span>`)
      .join('');

  const kpi = (label, value, color) => `
    <td class="kpi" width="33%" style="width:33%;padding:0 4px;vertical-align:top;">
      <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation" style="background:#ffffff;border:1px solid ${C.line};border-radius:8px;">
        <tr><td style="padding:11px 12px;">
          <p style="margin:0;font-size:10.5px;color:${C.gray};">${label}</p>
          <p style="margin:2px 0 0 0;font-size:21px;font-weight:800;color:${color};">${value}</p>
        </td></tr>
      </table>
    </td>`;

  return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css">
<style>
@import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css');
body, table, td, p, div, span, a, b { font-family: Pretendard, "Pretendard Variable", -apple-system, "Apple SD Gothic Neo", "Malgun Gothic", "맑은 고딕", sans-serif !important; }
@media only screen and (max-width: 640px) {
  .col, .kpi { display:block !important; width:100% !important; padding:6px 0 !important; }
  .wrap { padding:16px 14px !important; }
}
</style>
</head>
<body style="margin:0;padding:0;background:${C.bg};font-family:Pretendard,'Apple SD Gothic Neo','Malgun Gothic',sans-serif;">

<table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation" style="background:${C.bg};">
<tr><td align="center" style="padding:24px 10px;">

<table width="760" cellpadding="0" cellspacing="0" border="0" role="presentation"
  style="width:100%;max-width:760px;background:${C.bg};border-collapse:collapse;">

<!-- LOGO BAR -->
<tr><td style="background:#ffffff;padding:16px 24px;border-radius:10px 10px 0 0;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"><tr>
    <td style="vertical-align:middle;font-size:17px;font-weight:800;color:${C.ink};letter-spacing:-0.3px;">
      <!-- 외부 이미지 차단 메일함에서도 보이도록 로고를 글자로 표시 -->
      <span style="color:${C.red};">●</span> 우체국금융개발원
    </td>
    <td style="vertical-align:middle;text-align:right;font-size:11px;color:${C.gray};line-height:1.6;">
      <b style="color:${C.ink};letter-spacing:1px;">PRODUCT TREND BRIEF</b><br>${year}. ${month}
    </td>
  </tr></table>
</td></tr>

<!-- HERO -->
<tr><td style="background:${C.ink};padding:0;">
  <!-- 외부 이미지 차단 메일함에서도 보이도록 제목을 HTML 글자로 표시 -->
  <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"><tr>
    <td style="padding:26px 28px 24px 28px;">
      <p style="margin:0;font-size:11px;font-weight:800;letter-spacing:2px;color:#FFB48A;">MONTHLY REPORT</p>
      <p style="margin:8px 0 0 0;font-size:26px;font-weight:800;line-height:1.35;color:#ffffff;letter-spacing:-0.5px;">${monthNumber}월 민영 생명보험사 신상품 동향${REPORT_LABEL}</p>
      <p style="margin:8px 0 0 0;font-size:12px;line-height:1.6;color:#C9D1DA;">생명보험협회 상품공시 · 배타적 사용권 · 보험신보 기사 기반 월간 브리프</p>
    </td>
  </tr></table>
</td></tr>
<tr><td style="font-size:0;line-height:0;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"><tr>
    <td width="40%" style="height:5px;background:${C.red};"></td>
    <td width="25%" style="height:5px;background:${C.gold};"></td>
    <td width="20%" style="height:5px;background:${C.mint};"></td>
    <td width="15%" style="height:5px;background:${C.yellow};"></td>
  </tr></table>
</td></tr>

<!-- KPI -->
<tr><td class="wrap" style="padding:18px 20px 6px 20px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"><tr>
    ${kpi('판매개시 상품', `${meta.productCount}<span style="font-size:12px;">건</span>${meta.newProductCount !== undefined ? `<div style="font-size:11px;font-weight:600;color:#666;margin-top:2px;">신상품 ${meta.newProductCount} · 개선 ${meta.revisedProductCount}</div>` : ''}`, C.red)}
    ${kpi('급부 항목', `${meta.benefitCount}<span style="font-size:12px;">건</span>`, C.orange)}
    ${kpi('배타적 사용권 획득', `${exclusives.length}<span style="font-size:12px;">건</span>`, C.redDark)}
  </tr></table>
  <p style="margin:12px 4px 0 4px;">${categoryChips}</p>
  <p style="margin:0 4px;font-size:10.5px;color:#A5A5A5;">${monthNumber}월 생명보험협회 판매일자 기준${REPORT_LABEL} · 보험기간·급부별 여러 행은 상품 1건으로 집계</p>
</td></tr>

<!-- PRODUCTS -->
<tr><td class="wrap" style="padding:18px 20px 6px 20px;">
  ${sectionTitle('KLIA DISCLOSURE', '상품유형별 신상품', '생명보험협회 판매상품이 확인된 상품유형별로 1개 상품을 선정했습니다. 배타적 사용권 특약은 NEW로 표시됩니다.')}
  ${twoColGrid(samples.map(compactProductCard))}
</td></tr>

<!-- EXCLUSIVE + NEWS -->
<tr><td class="wrap" style="padding:12px 20px 6px 20px;">
  ${twoColGrid([
    compactExclusiveCard(exclusives, meta.exclusiveListUrl),
    compactNewsCard(articles)
  ])}
</td></tr>

<!-- GUIDE -->
<tr><td class="wrap" style="padding:14px 24px 20px 24px;">
  <p style="margin:0;font-size:10.5px;line-height:1.7;color:#999999;">
    본 자료는 생명보험협회 상품공시·배타적사용권 공시 및 보험신보 공개자료를 기반으로 작성한 참고자료이며,
    실제 상품내용은 각 보험사의 상품요약서·약관 및 공시자료를 확인하시기 바랍니다.
  </p>
</td></tr>

<!-- FOOTER -->
<tr><td style="background:${C.ink};padding:16px 24px;border-radius:0 0 10px 10px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" role="presentation"><tr>
    <td style="font-size:11px;color:#C9D3DD;line-height:1.6;">우체국금융개발원 · 민영보험사 상품동향 조사자료</td>
    <td style="text-align:right;font-size:10px;letter-spacing:1px;color:${C.yellow};font-weight:700;">POSID</td>
  </tr></table>
</td></tr>

</table>
</td></tr>
</table>

</body>
</html>`;

}


/* =========================================================
   이전 디자인 (미사용, 참고용)
========================================================= */

function buildHtmlLegacy(
  meta,
  articles
) {

  const [
    year,
    month
  ] =
    TARGET_MONTH.split(
      '-'
    );


  const monthNumber =
    Number(
      month
    );


  const filteredDisclosureSamples =
    (meta.newsletterSamples || [])
      .filter(
        item =>
          Number(
            meta.categoryProductCounts?.[
              clean(item.카테고리)
            ] || 0
          ) > 0
      );


  const disclosureCards =
    buildDisclosureCards(
      filteredDisclosureSamples
    );


  const newsCards =
    buildNewsCards(
      articles
    );

  const categoryCountRows =
    buildCategoryCountRows(
      meta.categoryProductCounts || {}
    );


  return `<!DOCTYPE html>

<html lang="ko">

<head>

<meta charset="UTF-8">

<meta
  name="viewport"
  content="width=device-width, initial-scale=1.0"
>

<style>

@import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css');

body,
table,
td,
p,
div,
span,
a,
h1,
h2,
h3 {

  font-family:
    Pretendard,
    "Apple SD Gothic Neo",
    "Malgun Gothic",
    "맑은 고딕",
    Arial,
    sans-serif !important;

}

</style>

</head>


<body style="
  margin:0;
  padding:0;
  background:#f5f5f5;
">


<table
  width="100%"
  cellpadding="0"
  cellspacing="0"
  border="0"
  role="presentation"
  style="
    background:#f5f5f5;
  "
>


<tr>


<td
  align="center"
  style="
    padding:24px 12px;
  "
>


<table
  width="640"
  cellpadding="0"
  cellspacing="0"
  border="0"
  role="presentation"
  style="
    width:100%;
    max-width:640px;
    background:#ffffff;
    border:1px solid #eeeeee;
    border-collapse:collapse;
  "
>


<!-- HEADER -->

<tr>

<td style="
  background:#FF5E1F;
  color:#ffffff;
  padding:30px 28px 25px 28px;
">


<table
  width="100%"
  cellpadding="0"
  cellspacing="0"
  border="0"
  role="presentation"
>

<tr>

<td style="
  font-size:12px;
  font-weight:700;
  letter-spacing:2px;
  color:#FFE6DA;
">

PRODUCT TREND BRIEF

</td>


<td style="
  font-size:12px;
  color:#FFE6DA;
  text-align:right;
">

${year}. ${month}

</td>

</tr>

</table>


<h1 style="
  margin:17px 0 0 0;
  font-size:25px;
  font-weight:800;
  line-height:1.4;
  color:#ffffff;
">

${monthNumber}월 민영사 신상품 동향${REPORT_LABEL}

</h1>


<p style="
  margin:7px 0 0 0;
  font-size:13px;
  line-height:1.7;
  color:#FFE6DA;
">

이달의 민영 생명보험사 신상품

</p>


</td>

</tr>


<!-- SUMMARY -->

<tr>

<td style="
  padding:22px 28px;
  border-bottom:1px solid #eeeeee;
">


<p style="
  margin:0;
  font-size:14px;
  color:#444444;
  line-height:1.85;
">

${monthNumber}월 생명보험협회 판매일자 기준 <strong>상품 ${meta.productCount}건</strong>이 확인되었습니다.${meta.newProductCount !== undefined ? ` 이 중 완전 신상품은 <strong>${meta.newProductCount}건</strong>, 기존 상품의 개선(개정)은 ${meta.revisedProductCount}건입니다. (판매일자가 개선 시행일로 바뀐 기존 상품은 이전 공시 이력·상품명 개정코드로 구분)` : ''}

</p>

<p style="
  margin:10px 0 0 0;
  font-size:11px;
  color:#AAAAAA;
  line-height:1.7;
">
(동일 상품이 보험기간·급부 등에 따라 여러 행으로 구성된 경우 상품 수는 1건으로 계산했습니다.)
</p>

<table
  width="100%"
  cellpadding="0"
  cellspacing="0"
  border="0"
  role="presentation"
  style="margin-top:12px;border-top:1px solid #eeeeee;padding-top:8px;"
>

${categoryCountRows}

</table>


</td>

</tr>


<!-- KLIA -->

<tr>

<td style="
  padding:25px 28px 10px 28px;
">


<span style="
  display:inline-block;
  font-size:11px;
  font-weight:700;
  color:#ffffff;
  background:#FF5E1F;
  padding:4px 10px;
  border-radius:3px;
  letter-spacing:1px;
">

KLIA DISCLOSURE

</span>


<h2 style="
  font-size:18px;
  font-weight:800;
  color:#222222;
  margin:11px 0 4px 0;
">

상품유형별 신상품

</h2>


<p style="
  font-size:12px;
  color:#999999;
  margin:0;
">

생명보험협회 판매상품이 확인된 상품유형별로 각 1개 상품을 선정했습니다.

</p>


</td>

</tr>


${disclosureCards}


${buildExclusiveSection(meta.exclusiveRights || [], meta.exclusiveListUrl)}


<!-- INSURANCE NEWS -->

<tr>

<td style="
  padding:25px 28px 10px 28px;
">


<span style="
  display:inline-block;
  font-size:11px;
  font-weight:700;
  color:#ffffff;
  background:#FF5E1F;
  padding:4px 10px;
  border-radius:3px;
  letter-spacing:1px;
">

NEWS PICK

</span>


<h2 style="
  font-size:18px;
  font-weight:800;
  color:#222222;
  margin:11px 0 4px 0;
">

보험신보 신상품 5선

</h2>


<p style="
  font-size:12px;
  color:#999999;
  margin:0;
">

제목을 누르시면 바로 보험신보 신상품 기사 페이지로 이동합니다.

</p>


</td>

</tr>


${newsCards}


<!-- GUIDE -->

<tr>

<td style="
  padding:22px 28px;
  background:#FFF7F3;
  border-top:1px solid #FFD8C8;
">


<p style="
  font-size:13px;
  font-weight:700;
  color:#E84E12;
  margin:0 0 7px 0;
">

자료 이용 안내

</p>


<p style="
  font-size:12px;
  color:#666666;
  line-height:1.8;
  margin:0;
">

본 자료는 생명보험협회 상품공시 및 보험신보 공개자료를 기반으로 작성한 참고자료이며, 실제 상품내용은 각 보험사의 상품요약서·약관 및 공시자료를 확인하시기 바랍니다.

</p>


</td>

</tr>


<!-- FOOTER -->

<tr>

<td style="
  padding:18px 28px;
  background:#2B2B2B;
  color:#999999;
  text-align:center;
  font-size:11px;
  line-height:1.7;
">

AI 담당관 · 민영보험사 상품동향 조사자료

</td>

</tr>


</table>


</td>


</tr>


</table>


</body>

</html>`;

}


/* =========================================================
   Apps Script 메일 발송
========================================================= */

async function sendMail(
  html
) {

  if (
    !SEND_MAIL
  ) {

    console.log(
      '메일 발송 건너뜀: SEND_MAIL=false'
    );


    return;

  }


  if (
    !V5_MAIL_URL ||
    !V5_MAIL_SECRET
  ) {

    throw new Error(
      'SEND_MAIL=true인데 V5_MAIL_URL/V5_MAIL_SECRET이 없습니다.'
    );

  }


  const monthNumber =
    Number(
      TARGET_MONTH.slice(
        5,
        7
      )
    );


  const response =
    await fetch(
      V5_MAIL_URL,
      {

        method:
          'POST',

        headers: {

          'Content-Type':
            'application/json'

        },

        body:
          JSON.stringify({

            secret:
              V5_MAIL_SECRET,

            action:
              'sendNewsletterV5',

            targetMonth:
              TARGET_MONTH,

            subject:
              `[${REPORT_TYPE === 'mid' ? '중간' : '최종'}] ${monthNumber}월 민영사 신상품 동향`,

            htmlBody:
              html,

            attachmentFileName:
              path.basename(
                EXCEL_FILE
              )

          })

      }
    );


  const responseText =
    await response.text();


  let data;


  try {

    data =
      JSON.parse(
        responseText
      );

  } catch {

    throw new Error(
      'V5 Apps Script 응답이 JSON이 아닙니다: ' +
      responseText.slice(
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
      `V5 메일 발송 실패 HTTP ${response.status}`
    );

  }


  console.log(
    'V5 뉴스레터 메일 발송 완료'
  );

}


/* =========================================================
   MAIN
========================================================= */

async function main() {

  if (
    !fs.existsSync(
      META_FILE
    )
  ) {

    throw new Error(
      `메타파일 없음: ${META_FILE}`
    );

  }


  const meta =
    JSON.parse(
      fs.readFileSync(
        META_FILE,
        'utf8'
      )
    );


  console.log(
    `V5 뉴스레터 대상월: ${TARGET_MONTH}`
  );


  console.log(
    `생보협회 상품 수: ${meta.productCount}`
  );



  const browser =
    await chromium.launch({

      headless:
        true

    });


  let selected = [];


  try {

    /*
      1.
      보험신보 대상월 기사 목록
    */

    let list = [];

    /*
      1순위: 기사번호 역순 조회 ('신상품' 코너 + 제목 '출시' 기사)
      2순위: 신상품 코너 목록 직접 수집 → 기존 방식 → RSS
    */
    try {

      list =
        await collectInsweekByIdxno();

    } catch (idxError) {

      console.warn(
        `보험신보 기사번호 조회 실패 → 코너 목록 수집: ${idxError.message}`
      );

      try {

        list =
          await collectInsweekListDirect(
            browser
          );

      } catch (directError) {

        console.warn(
          `보험신보 직접 수집 실패 → 기존 방식 시도: ${directError.message}`
        );

        try {

          list =
            await collectInsweekList(
              browser
            );

        } catch (error) {

          console.warn(
            `보험신보 목록 수집 실패 → RSS로 대체: ${error.message}`
          );

          list =
            await collectInsweekRss();

        }

      }

    }

    /*
      기사 목록을 못 가져와도 메일은 발송한다
      (보험신보 섹션만 '불러오지 못함'으로 표시)
    */

    if (
      list.length === 0
    ) {

      console.warn(
        `보험신보 ${TARGET_MONTH} 대상월 기사를 찾지 못했습니다. 기사 섹션 없이 진행합니다.`
      );

    }


    /*
      2.
      대상월 기사 본문 수집
    */

    console.log(
      `보험신보 대상월 기사 본문 수집 시작: ${list.length}건`
    );


    const enriched =
      list.length
        ? await enrichArticles(
            browser,
            list
          )
        : [];


    /*
      배타적 사용권 항목 ↔ 보험신보 기사 매칭 → 기사 요약
    */

    await attachExclusiveArticles(
      browser,
      meta.exclusiveRights || [],
      enriched
    );


    /*
      3.
      생명보험 기사만
    */

    const lifeArticles =
      filterLifeInsuranceArticles(
        enriched
      );


    /*
      4.
      5건 선정
    */

    // 기사별 상품명·주요특징 3줄 (규칙형)
    for (const a of enriched) {
      const f = extractFeatures(a.title, a.body);
      a.productName = f.product;
      a.features = f.bullets;
      console.log(`기사특징 | ${a.title} | ${a.productName} | ${JSON.stringify(a.features)}`);
    }

    try {
      const lifeSet = new Set(lifeArticles.map(a => a.url));
      if (addArticleSheet(enriched, lifeSet)) {
        await reuploadExcel();
      }
    } catch (sheetError) {
      console.warn(`기사 엑셀 정리 실패(발송은 계속): ${sheetError.message}`);
    }

    // 뉴스레터 5선: 생명보험 신상품 기사 중 무작위 5건
    selected =
      lifeArticles.length
        ? pickRandomFive(
            lifeArticles
          )
        : [];


    console.log(
      `보험신보 최종 선정: ${selected.length}건`
    );


    for (
      const article
      of selected
    ) {

      console.log(
        `선정 | ${article.articleDate} | ${article.title}`
      );

    }


    if (
      selected.length === 0
    ) {

      console.warn(
        '보험신보 최종 선정 기사가 없습니다. 기사 섹션 없이 발송합니다.'
      );

    }

  } finally {

    await browser.close();

  }


  /* =======================================================
     AI 요약 미사용

     보험신보는 기사 제목 + 작성일 + 원문 링크만 표시
  ======================================================= */


  /* =======================================================
     HTML
  ======================================================= */

  const html =
    buildHtml(
      meta,
      selected
    );


  fs.writeFileSync(
    HTML_FILE,
    html,
    'utf8'
  );


  console.log(
    `V5 뉴스레터 HTML 생성: ${HTML_FILE}`
  );


  /* =======================================================
     JSON
  ======================================================= */

  fs.writeFileSync(

    JSON_FILE,

    JSON.stringify(
      {

        targetMonth:
          TARGET_MONTH,

        productCount:
          meta.productCount,

        benefitCount:
          meta.benefitCount,

        disclosureSamples:
          meta.newsletterSamples ||
          [],

        insweekArticles:
          selected

      },
      null,
      2
    ),

    'utf8'

  );


  console.log(
    `V5 뉴스레터 JSON 생성: ${JSON_FILE}`
  );


  /* =======================================================
     메일
  ======================================================= */

  await sendMail(
    html
  );


  console.log(
    ''
  );


  console.log(
    '=============================='
  );


  console.log(
    'V5 뉴스레터 처리 완료'
  );


  console.log(
    '=============================='
  );

}


/* =========================================================
   실행
========================================================= */

main().catch(
  err => {

    console.error(
      'newsletter_v5.js 실행 실패'
    );


    console.error(
      err
    );


    process.exit(
      1
    );

  }
);
