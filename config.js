/* ==========================================================================
   카드·통장 내역 1초 자동 분류기 (spend-auto-classifier) — 사이트 설정
   --------------------------------------------------------------------------
   이 파일만 수정하면 사이트에 바로 반영됩니다. (빌드 과정 없음)

   1) 배포 주소 — siteUrl
      - canonical·og:url·og:image와 공유 링크가 절대 주소로 바뀝니다.

   2) AI 부수익 1분 진단기 배너 — aiFinderBanner
      - enabled: true + url 입력 시 결과 표 아래에 연결 배너가 표시됩니다.
      - 링크는 새 창(target="_blank", rel="noopener")으로 열립니다.

   3) 쿠팡 파트너스 슬롯 — coupangActive + coupangBanner
      - 지금은 coupangActive: false (비활성 플레이스홀더) 상태입니다.
      - 1팀이 전달한 쿠팡 파트너스 단축 링크를 coupangBanner.url 에 넣고
        coupangActive: true 로 바꾸면 결과 표 아래에 배너가 표시되며,
        공식 대가성 문구(disclosure)가 항상 함께 렌더링됩니다.
      - 링크는 새 창(target="_blank", rel="noopener sponsored")으로 열립니다.
      - coupangActive 가 false 거나 url 이 http(s) 주소가 아니면 배너를
        표시하지 않고 슬롯은 숨김 상태(data-slot-state="off")로 남습니다.

   4) 애드센스(AdSense) 준비 슬롯 — adsense
      - enabled: true + client(ca-pub-...) + slot 입력 시 결과 표 아래의
        깨끗한 광고 컨테이너(#ad-container)에 <ins class="adsbygoogle"> 가
        렌더링됩니다. 기본은 false(숨김)라 외부 스크립트를 불러오지 않습니다.

   5) 분류 기준·세무 힌트 수정
      - 카테고리·키워드 사전은 app.js 상단 CATEGORIES / RULES 에 모여 있습니다.
   ========================================================================== */

window.SPEND_CLASSIFIER_CONFIG = {
  siteName: '카드·통장 내역 1초 자동 분류기',
  publisherName: '내역분류기',

  /* 배포 주소 (canonical / OG / 공유 링크) */
  siteUrl: 'https://koreansumilim.github.io/spend-auto-classifier/',

  /* AI 부수익 1분 진단기 연결 배너 (첫 배포부터 라이브 활성) */
  aiFinderBanner: {
    enabled: true,
    badge: 'N잡·사업자 다음 스텝',
    title: '가계부 정리 끝났다면, 월 50만 원 AI 부수익 루트 1분 진단',
    description: '카드·통장 내역을 정리하다 보니 남는 시간이 고민된다면 — 얼굴·인스타 공개 없이 집에서 시작할 수 있는 AI 부수익 유형을 6문항 1분 진단으로 확인해 보세요.',
    bullets: [],
    priceLabel: '',
    priceNote: '',
    note: '무료 · 회원가입 없음 · 답변은 브라우저에만 저장',
    ctaLabel: '1분 무료 진단 해보기',
    url: 'https://koreansumilim.github.io/ai-income-finder/',
    rel: 'noopener'
  },

  /* 쿠팡 파트너스 슬롯 — 기본 비활성, 1팀 전달 링크 대기 */
  coupangActive: false,
  coupangBanner: {
    enabled: false,
    badge: '쿠팡 파트너스',
    title: '카드 내역 정리하면서 함께 보는 2027 가계부',
    description: '1년 날짜형 가계부로 카드·통장 지출을 한눈에 정리해 보세요. (1팀 전달 쿠팡 파트너스 링크 연결 대기 중)',
    imageUrl: '',
    ctaLabel: '쿠팡에서 보기',
    url: '',
    disclosure: '이 포스팅은 쿠팡 파트너스 활동의 일환으로, 이에 따른 일정액의 수수료를 제공받습니다.'
  },

  /* AdSense 준비 슬롯 — 기본 비활성(외부 스크립트 없음) */
  adsense: {
    enabled: false,
    client: '',
    slot: '',
    format: 'auto'
  }
};
