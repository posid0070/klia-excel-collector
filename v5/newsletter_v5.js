const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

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
   보험신보 신상품 페이지

   실제 신상품 URL 형식:

   https://www.insweek.co.kr/news/articleList.html
   ?page=2
   &total=2130
   &sc_sub_section_code=S2N19
   &view_type=sm

   total 값은 매번 달라질 수 있으므로
   보험신보 pagination에서 자동으로 읽는다.
========================================================= */

function insweekDiscoveryUrl() {

  return (
    'https://www.insweek.co.kr/news/articleList.html' +
    '?sc_sub_section_code=S2N19' +
    '&view_type=sm'
  );

}


/* =========================================================
   현재 신상품 pagination에서 total 값 자동 확인

   중요:
   - article#section-list 안으로 범위를 제한하지 않는다.
   - 페이지 전체의 ul.pagination을 확인한다.
   - 반드시 sc_sub_section_code=S2N19 링크만 사용한다.
========================================================= */

async function getInsweekTotal(
  page
) {

  const discoveryUrl =
    insweekDiscoveryUrl();


  console.log(
    `보험신보 pagination 확인용 접속: ${discoveryUrl}`
  );


  await page.goto(
    discoveryUrl,
    {
      waitUntil:
        'domcontentloaded',
      timeout:
        30000
    }
  );


  await page.waitForTimeout(
    800
  );


  await page
    .locator(
      'ul.pagination[aria-label="Pagination"]'
    )
    .first()
    .waitFor({
      state:
        'attached',
      timeout:
        7000
    })
    .catch(
      () => null
    );


  const paginationLinks =
    await page.evaluate(
      () => {

        return [
          ...document.querySelectorAll(
            'ul.pagination[aria-label="Pagination"] a.pagination-link[href*="page="]'
          )
        ]
          .map(
            a => {

              const rawHref =
                a.getAttribute(
                  'href'
                ) ||
                '';


              if (
                !rawHref
              ) {

                return null;

              }


              let url;


              try {

                url =
                  new URL(
                    rawHref,
                    document.baseURI
                  );

              } catch {

                return null;

              }


              return {

                href:
                  url.href,

                page:
                  Number(
                    url.searchParams.get(
                      'page'
                    )
                  ) || 0,

                total:
                  url.searchParams.get(
                    'total'
                  ) || '',

                subSection:
                  url.searchParams.get(
                    'sc_sub_section_code'
                  ) || '',

                viewType:
                  url.searchParams.get(
                    'view_type'
                  ) || ''

              };

            }
          )
          .filter(Boolean);

      }
    );


  /*
    여러 pagination이 있어도 반드시 S2N19만 사용
  */

  const newProductLinks =
    paginationLinks
      .filter(
        item =>
          item.subSection ===
          'S2N19'
      );


  console.log(
    `페이지 전체 pagination 링크: ${paginationLinks.length}개 / 신상품(S2N19) 링크: ${newProductLinks.length}개`
  );


  for (
    const item
    of newProductLinks.slice(
      0,
      5
    )
  ) {

    console.log(
      `  신상품 pagination | page=${item.page} | total=${item.total || '-'} | ${item.href}`
    );

  }


  const total =
    newProductLinks
      .map(
        item =>
          item.total
      )
      .find(
        value =>
          /^\d+$/.test(
            value
          )
      ) ||
    '';


  if (
    !total
  ) {

    throw new Error(
      '보험신보 신상품(S2N19) pagination에서 total 값을 찾지 못했습니다.'
    );

  }


  console.log(
    `보험신보 신상품 total 자동 확인: ${total}`
  );


  return total;

}


/* =========================================================
   신상품 페이지 URL 생성

   page와 total 외에는
   사용자가 확인한 신상품 조건만 사용한다.
========================================================= */

function buildInsweekPageUrl(
  pageNo,
  total
) {

  const params =
    new URLSearchParams();


  params.set(
    'page',
    String(
      pageNo
    )
  );


  params.set(
    'total',
    String(
      total
    )
  );


  params.set(
    'sc_sub_section_code',
    'S2N19'
  );


  params.set(
    'view_type',
    'sm'
  );


  return (
    'https://www.insweek.co.kr/news/articleList.html?' +
    params.toString()
  );

}


/* =========================================================
   현재 신상품 페이지 본문 기사목록 추출

   실제 사용자 제공 HTML 구조:

   <article id="section-list" class="altlist-body">
     <ul class="altlist-text">
       <li class="altlist-text-item">
         ...
       </li>
     </ul>

     <ul class="pagination" ...>
========================================================= */

async function extractCurrentList(
  page
) {

  return await page.evaluate(
    () => {

      /*
        동일 페이지 안에 article#section-list가 여러 개 있을 수 있으므로
        첫 번째 section-list를 사용하지 않는다.

        반드시 내부 pagination에
        sc_sub_section_code=S2N19
        가 포함된 section-list만 신상품 목록으로 인정한다.
      */

      const sections =
        [
          ...document.querySelectorAll(
            'article#section-list'
          )
        ];


      let targetSection =
        null;


      for (
        const section
        of sections
      ) {

        const paginationLinks =
          [
            ...section.querySelectorAll(
              'ul.pagination a.pagination-link[href*="articleList.html"]'
            )
          ];


        const isNewProductSection =
          paginationLinks.some(
            a => {

              try {

                const url =
                  new URL(
                    a.getAttribute('href') || '',
                    document.baseURI
                  );


                return (
                  url.searchParams.get(
                    'sc_sub_section_code'
                  ) ===
                    'S2N19'
                );

              } catch {

                return false;

              }

            }
          );


        if (
          isNewProductSection
        ) {

          targetSection =
            section;


          break;

        }

      }


      /*
        일부 페이지에서는 pagination이 section 바깥에 렌더링될 수 있으므로
        fallback으로 "신상품 pagination과 가장 가까운 section-list"를 찾는다.
      */

      if (
        !targetSection
      ) {

        const allPaginations =
          [
            ...document.querySelectorAll(
              'ul.pagination'
            )
          ];


        for (
          const pagination
          of allPaginations
        ) {

          const hasNewProductLink =
            [
              ...pagination.querySelectorAll(
                'a.pagination-link[href*="articleList.html"]'
              )
            ]
              .some(
                a => {

                  try {

                    const url =
                      new URL(
                        a.getAttribute('href') || '',
                        document.baseURI
                      );


                    return (
                      url.searchParams.get(
                        'sc_sub_section_code'
                      ) ===
                        'S2N19'
                    );

                  } catch {

                    return false;

                  }

                }
              );


          if (
            !hasNewProductLink
          ) {

            continue;

          }


          const previousArticle =
            pagination.closest(
              'article#section-list'
            );


          if (
            previousArticle
          ) {

            targetSection =
              previousArticle;


            break;

          }


          let sibling =
            pagination.previousElementSibling;


          while (
            sibling
          ) {

            if (
              sibling.matches &&
              sibling.matches(
                'article#section-list'
              )
            ) {

              targetSection =
                sibling;


              break;

            }


            sibling =
              sibling.previousElementSibling;

          }


          if (
            targetSection
          ) {

            break;

          }

        }

      }


      if (
        !targetSection
      ) {

        throw new Error(
          `보험신보 신상품(S2N19) section-list를 찾지 못했습니다. section-list 개수=${sections.length}`
        );

      }


      const list =
        targetSection.querySelector(
          'ul.altlist-text'
        );


      if (
        !list
      ) {

        throw new Error(
          '보험신보 신상품 section 안에서 ul.altlist-text를 찾지 못했습니다.'
        );

      }


      return [
        ...list.querySelectorAll(
          ':scope > li.altlist-text-item:not(.blind)'
        )
      ]
        .map(
          li => {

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
                        el.textContent ||
                        ''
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

          }
        )

        .filter(Boolean);

    }
  );

}


/* =========================================================
   보험신보 대상월 신상품 기사 수집

   1. pagination에서 현재 total 자동 확인
   2. 정확한 신상품 URL 생성
      page=N&total=...&sc_sub_section_code=S2N19&view_type=sm
   3. article#section-list의 신상품 목록만 추출
   4. 대상월 이전 기사까지 내려오면 종료
========================================================= */

async function collectInsweekList(
  browser
) {

  const page =
    await browser.newPage();


  const start =
    `${TARGET_MONTH}-01`;


  const [
    targetYear,
    targetMonth
  ] =
    TARGET_MONTH
      .split('-')
      .map(Number);


  const lastDay =
    new Date(
      targetYear,
      targetMonth,
      0
    )
      .getDate();


  const end =
    `${TARGET_MONTH}-${String(lastDay).padStart(2, '0')}`;


  const map =
    new Map();


  const signatures =
    new Set();


  try {

    /*
      1. 현재 신상품 pagination의 total 자동 확인
    */

    const total =
      await getInsweekTotal(
        page
      );


    /*
      충분한 안전 상한.
      날짜가 대상월 이전으로 내려가면 그 전에 종료한다.
    */

    const MAX_PAGES =
      30;


    for (
      let pageNo = 1;
      pageNo <= MAX_PAGES;
      pageNo++
    ) {

      const targetUrl =
        buildInsweekPageUrl(
          pageNo,
          total
        );


      console.log(
        `보험신보 신상품 ${pageNo}페이지 확인`
      );


      console.log(
        `이동 URL: ${targetUrl}`
      );


      const response =
        await page.goto(
          targetUrl,
          {
            waitUntil:
              'domcontentloaded',
            timeout:
              30000
          }
        );


      if (
        response &&
        !response.ok()
      ) {

        throw new Error(
          `보험신보 ${pageNo}페이지 HTTP ${response.status()}`
        );

      }


      /*
        첫 번째 section-list를 기다리지 않고,
        S2N19 pagination이 붙어있는 실제 신상품 section이 나타날 때까지 기다린다.
      */

      await page.waitForFunction(
        () => {

          const sections =
            [
              ...document.querySelectorAll(
                'article#section-list'
              )
            ];


          return sections.some(
            section => {

              const hasArticle =
                Boolean(
                  section.querySelector(
                    'ul.altlist-text > li.altlist-text-item:not(.blind)'
                  )
                );


              const hasNewProductPagination =
                [
                  ...section.querySelectorAll(
                    'ul.pagination a.pagination-link[href*="articleList.html"]'
                  )
                ]
                  .some(
                    a => {

                      try {

                        const url =
                          new URL(
                            a.getAttribute('href') || '',
                            document.baseURI
                          );


                        return (
                          url.searchParams.get(
                            'sc_sub_section_code'
                          ) ===
                            'S2N19'
                        );

                      } catch {

                        return false;

                      }

                    }
                  );


              return (
                hasArticle &&
                hasNewProductPagination
              );

            }
          );

        },
        {
          timeout:
            12000
        }
      )
        .catch(
          () => {

            console.warn(
              'S2N19 section 대기시간 초과 - 현재 DOM에서 직접 추출을 시도합니다.'
            );

          }
        );


      await page.waitForTimeout(
        500
      );


      const raw =
        await extractCurrentList(
          page
        );


      const signature =
        raw
          .map(
            item =>
              item.url
          )
          .join('|');


      if (
        raw.length === 0
      ) {

        throw new Error(
          `보험신보 신상품 ${pageNo}페이지 기사목록이 비어 있습니다.`
        );

      }


      if (
        signatures.has(
          signature
        )
      ) {

        throw new Error(
          `보험신보 신상품 ${pageNo}페이지가 앞 페이지와 동일합니다. 이동 URL=${targetUrl}`
        );

      }


      signatures.add(
        signature
      );


      console.log(
        `보험신보 신상품 ${pageNo}페이지 추출: ${raw.length}건`
      );


      console.log(
        `첫 기사: ${raw[0]?.dateText || '-'} | ${raw[0]?.title || '-'}`
      );


      const parsedDates =
        [];


      let targetMonthCountOnPage =
        0;


      for (
        const item
        of raw
      ) {

        const articleDate =
          parseInsweekDate(
            item.dateText
          );


        if (
          articleDate
        ) {

          parsedDates.push(
            articleDate
          );

        }


        if (
          !item.url ||
          !item.title ||
          !articleDate
        ) {

          continue;

        }


        console.log(
          `  ${articleDate} | ${item.title}`
        );


        if (
          articleDate >= start &&
          articleDate <= end
        ) {

          targetMonthCountOnPage++;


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
        `  대상월 기사: ${targetMonthCountOnPage}건 / 누적 ${map.size}건`
      );


      const oldestDate =
        parsedDates.length
          ? [
              ...parsedDates
            ]
              .sort()[0]
          : '';


      if (
        oldestDate
      ) {

        console.log(
          `  페이지 내 가장 이른 날짜: ${oldestDate}`
        );

      }


      /*
        이 페이지에서 이미 대상월 시작일보다 과거 기사까지 확인했다면
        다음 페이지는 더 오래된 기사이므로 종료한다.
      */

      if (
        oldestDate &&
        oldestDate < start
      ) {

        console.log(
          `대상월 이전 기사까지 확인되어 ${pageNo}페이지에서 수집 종료`
        );


        break;

      }

    }

  } finally {

    await page.close();

  }


  const results =
    [
      ...map.values()
    ]
      .sort(
        (a, b) =>
          a.articleDate.localeCompare(
            b.articleDate
          ) ||
          a.title.localeCompare(
            b.title,
            'ko'
          )
      );


  console.log(
    `보험신보 ${TARGET_MONTH} 대상월 신상품 기사: ${results.length}건`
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


        return true;

      }
    );


  console.log(
    `보험신보 생명보험 기사 필터 후: ${results.length}건`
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

        const benefitHtml = isSavingCategory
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

function buildHtml(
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

${monthNumber}월 민영사 신상품 동향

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

${monthNumber}월 생명보험협회 판매일자 기준 <strong>상품 ${meta.productCount}건</strong>이 확인되었습니다.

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
              `${monthNumber}월 민영사 신상품 동향`,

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

    const list =
      await collectInsweekList(
        browser
      );


    if (
      list.length === 0
    ) {

      throw new Error(
        `보험신보 ${TARGET_MONTH} 대상월 기사를 찾지 못했습니다.`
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
      await enrichArticles(
        browser,
        list
      );


    /*
      3.
      생명보험 기사만
    */

    const lifeArticles =
      filterLifeInsuranceArticles(
        enriched
      );


    if (
      lifeArticles.length === 0
    ) {

      throw new Error(
        `보험신보 ${TARGET_MONTH} 생명보험 신상품 후보가 0건입니다.`
      );

    }


    /*
      4.
      5건 선정
    */

    selected =
      selectFiveArticles(
        lifeArticles
      );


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

      throw new Error(
        '보험신보 최종 선정 기사가 없습니다.'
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
