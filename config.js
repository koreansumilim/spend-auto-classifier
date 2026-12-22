/* ==========================================================================
   카드·통장 내역 1초 자동 분류기 (spend-auto-classifier) — 사이트 설정
   --------------------------------------------------------------------------
   이 파일만 수정하면 사이트에 바로 반영됩니다. (빌드 과정 없음)

   1) 배포 주소 — siteUrl
      - canonical·og:url·og:image와 공유 링크가 절대 주소로 바뀝니다.

   2) AI 부수익 1분 진단기 배너 — aiFinderBanner
      - enabled: true + url 입력 시 결과 표 아래에 연결 배너가 표시됩니다.
      - 링크는 새 창(target="_blank", rel="noopener")으로 열립니다.

   3) 쿠팡 파트너스 슬롯 — coupangActive + coupangMidBanner(중간) + coupangBanner(하단)
      - 1팀(@limsumi58)이 전달한 쿠팡 파트너스 단축 링크로 활성(coupangActive: true) 상태입니다.
      - coupangMidBanner — 업로드 카드 바로 아래에 첫 로드부터 항상 노출되는 팁 카드
        (사이트 팔레트에 맞춘 네이티브 카드 · 카드 전체가 링크 · 아래에 조용한 쿠팡 파트너스 고지 문구).
      - coupangBanner — 결과 표 아래(페이지 하단 슬롯)에 노출되는 배너.
      - 공식 대가성 문구(disclosure)가 항상 함께 렌더링됩니다.
      - 링크는 새 창(target="_blank", rel="noopener sponsored")으로 열립니다.
      - coupangActive 가 false 거나 url 이 http(s) 주소가 아니면 배너를
        표시하지 않고 슬롯은 숨김 상태(data-slot-state="off")로 남습니다.

   4) 함께 보면 좋은 실전 가이드 — ebookGuide (2팀 임출판 전자책)
      - 결과 영역 아래(결과 카드 바로 밑 · 광고 슬롯 위)에 사이트 팔레트의 에디터 가이드 카드로 노출됩니다.
      - 쿠팡 파트너스 슬롯·AI 진단기 배너와 분리된 자사 전자책 안내 카드이며,
        링크는 새 창(target="_blank", rel="noopener")으로 엽니다.
      - enabled: true + url 입력 시 노출됩니다.

   5) 애드센스(AdSense) 준비 슬롯 — adsense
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

  /* 함께 보면 좋은 실전 가이드 — 2팀 임출판(@limsumi71) 크티 PDF 워크북 (결과 영역 아래 · 카드형 에디터 가이드) */
  ebookGuide: {
    enabled: true,
    kicker: '함께 보면 좋은 실전 가이드',
    title: '2027년 1월 무지출 챌린지',
    description: '분류한 내역에서 줄일 곳을 찾았다면, 2027년 1월 한 달을 하루 한 칸씩 채우는 무지출 챌린지 워크북으로 이어가 보세요. 31일 스탬프 캘린더, 고정비·구독 점검표, 충동구매 72시간 보류함, 1월 결산·회고까지 담았어요. 굿노트에 불러 펜으로 쓰거나 A4로 인쇄해도 됩니다.',
    points: ['31일 무지출 스탬프 캘린더', '고정비·구독 점검표', '72시간 보류함·1월 결산'],
    price: '4,900원',
    priceNote: '크티 PDF 워크북 · A4 18쪽 · 굿노트·인쇄 겸용 · 구매 즉시 다운로드',
    ctaLabel: '워크북 살펴보기',
    url: 'https://ctee.kr/item/store/134192',
    rel: 'noopener',
    coverKicker: 'A4 PDF · 18쪽',
    coverTitle: '2027년 1월 무지출 챌린지',
    coverAuthor: 'KJI 출판'
  },

  /* 쿠팡 파트너스 슬롯 — 1팀(@limsumi58) 전달 링크로 활성 (중간·하단 공통 스위치) */
  coupangActive: true,

  /* 쿠팡 파트너스 중간 추천 카드 — 업로드 카드 바로 아래 · 첫 로드부터 항상 노출 · 네이티브 팁 카드, coupangActive로 함께 제어 */
  coupangMidBanner: {
    enabled: true,
    kicker: '📌 실무에서 많이 쓰는 참고 도서',
    title: '경비·공제 기준이 헷갈릴 때 옆에 두면 좋은 절세 입문서',
    description: '한 권으로 끝내는 개인사업자 절세 공부 (2025 개정판) — 사업 경비와 공제 항목을 정리할 때 같이 보기 좋은 책이에요.',
    ctaLabel: '도서 살펴보기',
    url: 'https://link.coupang.com/a/jDi9f0X2Ci',
    disclosure: '이 포스팅은 쿠팡 파트너스 활동의 일환으로, 이에 따른 일정액의 수수료를 제공받습니다.'
  },

  /* 쿠팡 파트너스 하단 배너 — 결과 표 아래 슬롯, coupangActive로 함께 제어 */
  coupangBanner: {
    enabled: true,
    badge: '쿠팡 파트너스',
    title: '정리한 카드·통장 내역, 종이 서류로 보관한다면',
    description: '무라 A4 서류 보관 아코디언 13분류 지퍼형 파일 + 라벨지 — 증빙·서류를 한 번에 분류 보관',
    imageUrl: '',
    ctaLabel: '쿠팡에서 보기',
    url: 'https://link.coupang.com/a/jDjbrUC93A',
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
