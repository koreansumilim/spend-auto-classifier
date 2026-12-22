/* ==========================================================================
   카드·통장 내역 1초 자동 분류기 (spend-auto-classifier)
   - 100% 브라우저 로컬 처리: 파일 읽기 · 컬럼 매핑 · 분류 · CSV 내보내기
     전부가 이 파일 안에서 실행되며 어떤 데이터도 서버로 전송하지 않습니다.
   - 외부 라이브러리/CDN 없음. xlsx 압축 해제는 브라우저 내장
     DecompressionStream('deflate-raw')을 사용합니다.
   ========================================================================== */
(function (global) {
  'use strict';

  var CONFIG = global.SPEND_CLASSIFIER_CONFIG || {};
  var CURRENT_YEAR = String(new Date().getFullYear());
  var EXPORT_FILENAME = '분류완료_가계부_세무정리.csv';

  /* ------------------------------------------------------------------------
     1. 카테고리 정의 (7종)
     ------------------------------------------------------------------------ */
  var CATEGORIES = [
    {
      key: 'food', name: '식비·카페', color: '#1FA898', tint: '#E1F6F2',
      tax: 'warn', taxLabel: '주의',
      taxNote: '사업 관련 식대만 경비 인정 · 접대성 식사는 접대비 한도 적용 · 3만 원 초과 시 적격증빙(카드·세금계산서) 필요'
    },
    {
      key: 'transport', name: '교통·주유·차량', color: '#3E6FA8', tint: '#E4EEF8',
      tax: 'ok', taxLabel: '공제 가능',
      taxNote: '업무용 차량 유류·통행료·주차비는 증빙(카드·세금계산서)을 갖추면 경비 가능 · 출퇴근 교통비는 원칙적으로 불가'
    },
    {
      key: 'telecom', name: '통신·구독·IT', color: '#6C6FD1', tint: '#EBEAFB',
      tax: 'ok', taxLabel: '공제 가능',
      taxNote: '사업용 휴대폰·인터넷·구독형 업무툴은 세금계산서·카드 증빙 시 경비 가능 (사적 사용분 제외)'
    },
    {
      key: 'supplies', name: '소모품·사무·쇼핑', color: '#2E9BC4', tint: '#E3F2F9',
      tax: 'ok', taxLabel: '공제 가능',
      taxNote: '사무용품·소모품은 사업 관련성 확인 · 3만 원 초과 간이영수증은 카드·세금계산서 필요'
    },
    {
      key: 'gathering', name: '접대·모임·경조사', color: '#D98E4A', tint: '#FBF0E5',
      tax: 'warn', taxLabel: '주의',
      taxNote: '접대비 한도(기본 1,200만 원·중소기업 등 3,600만 원) 적용 · 경조사비는 건당 20만 원까지 인정(청첩장 등 증빙)'
    },
    {
      key: 'bills', name: '공과금·세금·임대', color: '#55708F', tint: '#E7ECF2',
      tax: 'ok', taxLabel: '공제 가능',
      taxNote: '사업장 임차료·공과금·사업자 부담 4대보험은 경비 가능 · 세금계산서·납부영수증 보관'
    },
    {
      key: 'etc', name: '기타·미분류', color: '#94A3B8', tint: '#EEF2F7',
      tax: 'check', taxLabel: '확인 필요',
      taxNote: '사업 관련성을 확인한 뒤 분류를 지정하세요'
    }
  ];
  var CAT_MAP = {};
  CATEGORIES.forEach(function (c) { CAT_MAP[c.key] = c; });

  /* ------------------------------------------------------------------------
     2. 키워드 사전 (앞선 규칙이 우선 — 충돌하는 키워드는 구체적인 쪽을 먼저)
     ------------------------------------------------------------------------ */
  var RULES = [
    { cat: 'transport', words: [
      '카카오t', '카카오모빌리티', '티머니', 't머니', 'ktx', 'srt', '코레일', '한국철도', '버스', '지하철',
      '주유', '주유소', 'gs칼텍스', 'sk에너지', 's-oil', '에쓰오일', '오일뱅크', '알뜰주유', '하이패스',
      '도로공사', '통행료', '주차', '파킹', '택시', '쏘카', '그린카', '렌트카', '렌트', '정비', '세차',
      '전기차', '충전소', '공항버스', '고속버스', '시외버스', '따릉이', '카셰어링', '주차장'
    ] },
    { cat: 'telecom', words: [
      'skt', 'sk텔레콤', 'kt', 'lg u+', 'lgu+', '유플러스', '알뜰폰', '헬로모바일', '넷플릭스', 'netflix',
      '유튜브프리미엄', '유튜브', 'youtube', '디즈니+', '디즈니플러스', '왓챠', '티빙', '쿠팡플레이', '스포티파이',
      '멜론', '지니뮤직', '네이버플러스', '네이버 멤버십', '네이버멤버십', '네이버클라우드', '구글원', '구글드라이브',
      'icloud', '아이클라우드', '마이크로소프트', 'microsoft', 'adobe', '어도비', 'chatgpt', '챗gpt', '챗지피티',
      'openai', 'claude', '클로드', '미드저니', '캔바', 'canva', '노션', 'notion', '슬랙', 'slack', 'zoom',
      '깃허브', 'github', 'vercel', 'netlify', 'aws', '아마존웹서비스', 'cloudflare', '카페24', '통신요금',
      '휴대폰', '핸드폰', '인터넷', 'iptv', '스카이라이프', '와이파이', 'kt클라우드', 'gs클라우드'
    ] },
    { cat: 'gathering', words: [
      '회식', '접대', '선물', '화환', '축의', '조의', '경조', '호프', '주점', '포차', '이자카야', '노래방',
      '단란', '유흥', '연회', '뷔페', '동창회', '동호회', '모임', '스터디룸', '와인바', '주류', '한정식',
      '세미나', '컨퍼런스', '꽃집', '플라워', '답례품'
    ] },
    { cat: 'food', words: [
      '배달의민족', '배민', '요기요', '쿠팡이츠', '스타벅스', '투썸', '이디야', '커피빈', '메가커피', '컴포즈커피',
      '빽다방', '파리바게뜨', '뚜레쥬르', '김밥', '분식', '식당', '한식', '중식', '일식', '양식', '치킨', '피자',
      '버거', '맥도날드', '롯데리아', 'kfc', '서브웨이', '편의점', 'gs25', 'cu', '세븐일레븐', '이마트24',
      '미니스톱', '카페', '커피', '베이커리', '도시락', '푸드', '국수', '냉면', '부대찌개', '삼겹살', '초밥',
      '떡볶이', '샌드위치', '디저트', '빙수', '주스', '제과', '스시', '우동', '돈까스', '물회', '곱창', '족발',
      '보쌈', '찜닭', '마라탕', '샐러드', '브런치', '호떡', '붕어빵'
    ] },
    { cat: 'supplies', words: [
      '쿠팡', '다이소', '올리브영', '교보문고', '영풍문고', '알라딘', '예스24', '알파문구', '문구', '오피스디포',
      '토탈오피스', '무인양품', 'muji', '이케아', 'ikea', '네이버쇼핑', '지마켓', 'g마켓', '옥션', '11번가',
      'ssg', '롯데온', '위메프', '티몬', '무신사', '유니클로', '자라', 'h&m', '이마트', '홈플러스', '롯데마트',
      '코스트코', '트레이더스', '생활용품', '세탁', '복사', '인쇄', '프린트', '사무용품', '소모품', '배터리',
      '충전기', '케이블', '문구점', '잡화', '백화점', '롯데백화점', '신세계', '현대백화점', '왓슨스', '랄라블라',
      '미샤', '더샘'
    ] },
    { cat: 'bills', words: [
      '관리비', '아파트', '전기', '한국전력', 'kepco', '가스', '도시가스', '삼천리', '예스코', '대성에너지',
      '수도', '상수도', '수도요금', '건강보험', '국민건강보험', '건보', '국민연금', '고용보험', '산재보험',
      '4대보험', '국세', '국세청', '지방세', '세금', '재산세', '자동차세', '주민세', '등록면허세', '부가가치세',
      '법인세', '소득세', '임대료', '월세', '임대', '관리사무소', '공과금', '요금', 'lh', '한국토지주택공사',
      '코웨이', '정수기', '렌탈'
    ] }
  ];

  var FLAT_RULES = [];
  RULES.forEach(function (group) {
    group.words.forEach(function (kw) { FLAT_RULES.push({ cat: group.cat, kw: kw }); });
  });

  function normalizeText(s) {
    return String(s == null ? '' : s)
      .toLowerCase()
      .replace(/\s+/g, '')
      .replace(/[·•.,\-_/\\()\[\]{}'"]/g, '');
  }

  function isShortAscii(kw) {
    // 영문·숫자 위주 짧은 키워드(CU, KT, KTX 등)는 단어 경계로 매칭해 오탐을 막는다.
    return /^[a-z0-9+&.\- ]+$/.test(kw) && kw.replace(/[^a-z0-9]/g, '').length <= 5;
  }

  function keywordMatches(merchant, kw) {
    if (isShortAscii(kw)) {
      var esc = kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      var re = new RegExp('(^|[^a-z0-9])' + esc + '([^a-z0-9]|$)');
      return re.test(String(merchant || '').toLowerCase());
    }
    return normalizeText(merchant).indexOf(normalizeText(kw)) !== -1;
  }

  function classifyMerchant(merchant) {
    for (var i = 0; i < FLAT_RULES.length; i++) {
      if (keywordMatches(merchant, FLAT_RULES[i].kw)) {
        return { cat: FLAT_RULES[i].cat, keyword: FLAT_RULES[i].kw };
      }
    }
    return { cat: 'etc', keyword: '' };
  }

  /* ------------------------------------------------------------------------
     3. 파싱 유틸 — 금액 · 날짜 · 구분자 · CSV/TSV · 인코딩
     ------------------------------------------------------------------------ */
  function parseAmount(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var s = String(v == null ? '' : v).trim();
    if (!s || s === '-' || s === '—') return null;
    var neg = /^\(.*\)$/.test(s) || /^-/.test(s);
    s = s.replace(/[^0-9.]/g, '');
    if (!s) return null;
    var n = parseFloat(s);
    if (!isFinite(n)) return null;
    return neg ? -n : n;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function parseDate(v) {
    var s = String(v == null ? '' : v).trim();
    if (!s) return '';
    var m = s.match(/(\d{4})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/);
    if (!m) m = s.match(/^(\d{4})(\d{2})(\d{2})/);
    if (m) {
      var mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return m[1] + '-' + pad2(mo) + '-' + pad2(d);
    }
    var m2 = s.match(/^(\d{1,2})\s*[.\-\/]\s*(\d{1,2})/);
    if (m2) {
      var mo2 = parseInt(m2[1], 10), d2 = parseInt(m2[2], 10);
      if (mo2 >= 1 && mo2 <= 12 && d2 >= 1 && d2 <= 31) return CURRENT_YEAR + '-' + pad2(mo2) + '-' + pad2(d2);
    }
    return s;
  }

  function parseDelimited(text) {
    text = String(text == null ? '' : text).replace(/^\uFEFF/, '');
    var sampleLines = [];
    var probe = text.split(/\r\n|\n|\r/);
    for (var li = 0; li < probe.length && sampleLines.length < 12; li++) {
      if (probe[li].trim() !== '') sampleLines.push(probe[li]);
    }
    var sample = sampleLines.join('\n');
    var cTab = (sample.match(/\t/g) || []).length;
    var cComma = (sample.match(/,/g) || []).length;
    var cSemi = (sample.match(/;/g) || []).length;
    var delim = ',';
    if (cTab > cComma && cTab >= cSemi) delim = '\t';
    else if (cSemi > cComma && cSemi > cTab) delim = ';';

    var rows = [], row = [], field = '', inQ = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (inQ) {
        if (ch === '"') {
          if (text[i + 1] === '"') { field += '"'; i++; }
          else { inQ = false; }
        } else { field += ch; }
      } else if (ch === '"' && field === '') {
        inQ = true;
      } else if (ch === delim) {
        row.push(field); field = '';
      } else if (ch === '\n') {
        row.push(field); rows.push(row); row = []; field = '';
      } else if (ch === '\r') {
        if (text[i + 1] === '\n') { /* skip, \n will close the row */ }
        else { row.push(field); rows.push(row); row = []; field = ''; }
      } else {
        field += ch;
      }
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    // 완전 빈 행 제거
    return rows.filter(function (r) {
      return r.some(function (c) { return String(c == null ? '' : c).trim() !== ''; });
    });
  }

  function decodeText(buffer) {
    var bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
      return new TextDecoder('utf-8').decode(bytes);
    }
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) return new TextDecoder('utf-16le').decode(bytes);
    if (bytes[0] === 0xFE && bytes[1] === 0xFF) return new TextDecoder('utf-16be').decode(bytes);
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      try { return new TextDecoder('euc-kr').decode(bytes); }
      catch (e2) { return new TextDecoder('utf-8').decode(bytes); }
    }
  }

  /* ------------------------------------------------------------------------
     4. 컬럼 자동 인식 (+ 수동 매핑 폴백)
     ------------------------------------------------------------------------ */
  var HEADER_KEYWORDS = {
    date: ['거래일시', '거래일자', '거래일', '이용일시', '이용일자', '이용일', '승인일시', '승인일자', '승인일',
      '결제일', '매출일자', '사용일자', '사용일', '거래날짜', '날짜', '일자'],
    merchant: ['가맹점명', '가맹점', '적요', '거래내용', '사용처', '상호명', '상호', '이용하신곳', '이용처',
      '거래처', '업체명', '내용', '내역'],
    amount: ['출금금액', '출금액', '출금', '결제금액', '승인금액', '이용금액', '사용금액', '거래금액', '청구금액',
      '결제액', '승인액', '금액'],
    deposit: ['입금금액', '입금액', '입금', '예치금', '수입금액', '수입'],
    memo: ['메모', '비고', '카테고리', '분류', '결제구분', '매입구분', '카드종류', '결제방법']
  };
  var HEADER_EXCLUDE = {
    date: ['생년월일'],
    merchant: ['번호', '사업자', '코드'],
    amount: ['입금', '잔액', '누계', '한도', '잔여', '포인트', '수수료', '번호', '건수'],
    deposit: ['번호', '잔액'],
    memo: ['번호']
  };

  function normalizeHeader(h) {
    return String(h == null ? '' : h).toLowerCase().replace(/\s+/g, '').replace(/\(.*?\)/g, '');
  }

  function matchHeader(header, field) {
    var h = normalizeHeader(header);
    if (!h) return '';
    var excludes = HEADER_EXCLUDE[field] || [];
    for (var x = 0; x < excludes.length; x++) {
      if (h.indexOf(excludes[x]) !== -1) return '';
    }
    var kws = HEADER_KEYWORDS[field];
    for (var k = 0; k < kws.length; k++) {
      if (h.indexOf(kws[k].replace(/\s+/g, '')) !== -1) return kws[k];
    }
    return '';
  }

  function mapRow(row) {
    var map = { date: null, merchant: null, amount: null, deposit: null, memo: null };
    var hits = { date: '', merchant: '', amount: '', deposit: '', memo: '' };
    // 입금 컬럼을 먼저 잡아 금액(출금) 컬럼과 겹치지 않게 한다.
    var order = ['deposit', 'date', 'merchant', 'amount', 'memo'];
    order.forEach(function (field) {
      for (var j = 0; j < row.length; j++) {
        if (map[field] !== null) continue;
        // 이미 다른 필드에 배정된 컬럼은 건너뛴다.
        var taken = Object.keys(map).some(function (f) { return f !== field && map[f] === j; });
        if (taken) continue;
        var hit = matchHeader(row[j], field);
        if (hit) { map[field] = j; hits[field] = hit; }
      }
    });
    var score = Object.keys(map).filter(function (f) { return map[f] !== null; }).length;
    return { map: map, hits: hits, score: score };
  }

  function detectMapping(grid) {
    var best = { idx: 0, map: { date: null, merchant: null, amount: null, deposit: null, memo: null }, hits: {}, score: 0 };
    var limit = Math.min(grid.length, 12);
    for (var i = 0; i < limit; i++) {
      var res = mapRow(grid[i] || []);
      if (res.score > best.score) {
        best = { idx: i, map: res.map, hits: res.hits, score: res.score };
      }
    }
    var usable = best.score >= 2 && best.map.date !== null &&
      ((best.map.merchant !== null) || (best.map.amount !== null) || (best.map.deposit !== null));
    if (!usable) {
      // 헤더 행을 못 찾음 → 첫 행을 헤더로 보고 부분 매핑만 적용
      var first = mapRow(grid[0] || []);
      return { headerIdx: 0, map: first.map, hits: first.hits, auto: false, score: first.score };
    }
    return { headerIdx: best.idx, map: best.map, hits: best.hits, auto: true, score: best.score };
  }

  function cleanMerchant(s) {
    return String(s == null ? '' : s).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function buildTransactions(grid, headerIdx, mapping, sourceFile) {
    var txs = [];
    var m = mapping || {};
    var src = sourceFile || '';
    for (var r = headerIdx + 1; r < grid.length; r++) {
      var row = grid[r] || [];
      var get = function (idx) {
        if (idx === null || idx === undefined || idx < 0) return '';
        var v = row[idx];
        return String(v == null ? '' : v).trim();
      };
      var rawDate = get(m.date);
      var merchant = cleanMerchant(get(m.merchant));
      var memo = cleanMerchant(get(m.memo));
      var amountRaw = get(m.amount);
      var depositRaw = get(m.deposit);
      if (!rawDate && !merchant && !amountRaw && !depositRaw) continue;
      var flat = merchant.replace(/\s+/g, '');
      if (/^(합계|총계|소계|계|total)$/i.test(flat)) continue;
      if (!merchant && memo) merchant = memo;
      if (!merchant) merchant = '(가맹점 없음)';

      var amt = parseAmount(amountRaw);
      var dep = parseAmount(depositRaw);
      var kind = 'expense';
      var amount = null;
      if (amt !== null && amt !== 0) {
        if (amt < 0) { kind = 'income'; amount = Math.abs(amt); }
        else { kind = 'expense'; amount = amt; }
      } else if (dep !== null && dep !== 0) {
        kind = 'income'; amount = Math.abs(dep);
      } else {
        continue;
      }

      var tx = {
        id: 'tx-' + txs.length,
        sourceFile: src,
        index: r,
        date: parseDate(rawDate),
        dateRaw: rawDate,
        merchant: merchant,
        memo: memo,
        amount: amount,
        kind: kind,
        category: null,
        autoCategory: null,
        keyword: '',
        overridden: false
      };
      if (kind === 'expense') {
        var cls = classifyMerchant(merchant);
        tx.category = cls.cat;
        tx.autoCategory = cls.cat;
        tx.keyword = cls.keyword;
      }
      txs.push(tx);
    }
    return txs;
  }

  /* ------------------------------------------------------------------------
     5. 집계
     ------------------------------------------------------------------------ */
  function aggregate(txs) {
    var total = 0, count = 0, incomeCount = 0, incomeTotal = 0;
    var byKey = {};
    CATEGORIES.forEach(function (c) { byKey[c.key] = { key: c.key, name: c.name, color: c.color, tint: c.tint, amount: 0, count: 0 }; });
    var biggest = null;
    txs.forEach(function (t) {
      if (t.kind === 'income') { incomeCount++; incomeTotal += t.amount; return; }
      count++;
      total += t.amount;
      var bucket = byKey[t.category] || byKey.etc;
      bucket.amount += t.amount;
      bucket.count++;
      if (!biggest || t.amount > biggest.amount) biggest = t;
    });
    var cats = CATEGORIES.map(function (c) {
      var b = byKey[c.key];
      return {
        key: b.key, name: b.name, color: b.color, tint: b.tint, amount: b.amount, count: b.count,
        pct: total > 0 ? (b.amount / total) * 100 : 0
      };
    });
    var sortedActive = cats.filter(function (c) { return c.amount > 0; }).sort(function (a, b) { return b.amount - a.amount; });
    var deductibleTotal = 0;
    txs.forEach(function (t) {
      if (t.kind !== 'expense') return;
      var meta = CAT_MAP[t.category];
      if (meta && meta.tax === 'ok') deductibleTotal += t.amount;
    });
    return {
      total: total,
      count: count,
      incomeCount: incomeCount,
      incomeTotal: incomeTotal,
      cats: cats,
      sortedActive: sortedActive,
      topCat: sortedActive[0] || null,
      deductibleTotal: deductibleTotal,
      biggest: biggest
    };
  }

  /* ------------------------------------------------------------------------
     6. CSV 내보내기 (UTF-8 BOM은 다운로드 시 Blob 앞에 붙임)
     ------------------------------------------------------------------------ */
  function csvCell(v) {
    var s = String(v == null ? '' : v);
    if (/[",\r\n]/.test(s) || /^\s|\s$/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function toCSV(txs) {
    var header = ['날짜', '출처', '가맹점', '금액(원)', '분류', '세무 힌트', '매칭 키워드', '직접 수정', '메모'];
    var lines = [header.map(csvCell).join(',')];
    txs.forEach(function (t) {
      var isIncome = t.kind === 'income';
      var meta = CAT_MAP[t.category] || CAT_MAP.etc;
      lines.push([
        t.date || t.dateRaw || '',
        t.sourceFile || '',
        t.merchant,
        t.amount,
        isIncome ? '수입(지출제외)' : meta.name,
        isIncome ? '-' : meta.taxLabel,
        isIncome ? '' : (t.keyword || ''),
        t.overridden ? 'Y' : 'N',
        t.memo || ''
      ].map(csvCell).join(','));
    });
    return lines.join('\r\n');
  }

  /* ------------------------------------------------------------------------
     7. 예시 내역 (카카오뱅크 통장 + 카드 혼합 스타일, 실제와 유사한 25건)
        지출 24건 합계 995,000원 · 입금 1건 3,200,000원
     ------------------------------------------------------------------------ */
  var SAMPLE_CSV = [
    '거래일시,적요,출금,입금,잔액',
    '2026-12-01 08:12:40,스타벅스 코리아,"5,600",,"2,145,300"',
    '2026-12-01 12:40:10,배달의민족,"23,500",,"2,121,800"',
    '2026-12-02 07:55:02,카카오T 택시,"9,200",,"2,112,600"',
    '2026-12-02 18:10:33,GS25 편의점,"4,300",,"2,108,300"',
    '2026-12-03 09:00:00,SKT 통신요금,"55,000",,"2,053,300"',
    '2026-12-03 09:05:12,넷플릭스,"13,500",,"2,039,800"',
    '2026-12-04 11:20:44,쿠팡,"32,900",,"2,006,900"',
    '2026-12-05 14:02:18,다이소,"8,000",,"1,998,900"',
    '2026-12-05 19:30:27,올리브영,"21,400",,"1,977,500"',
    '2026-12-06 20:15:55,김밥천국,"7,500",,"1,970,000"',
    '2026-12-07 13:00:11,교보문고,"16,800",,"1,953,200"',
    '2026-12-08 10:00:00,급여,,3200000,"5,153,200"',
    '2026-12-09 10:30:00,한국전력공사,"42,600",,"5,110,600"',
    '2026-12-09 10:31:20,서울도시가스,"28,400",,"5,082,200"',
    '2026-12-10 12:00:00,국민건강보험공단,"138,000",,"4,944,200"',
    '2026-12-11 19:00:00,"2차 회식 (을지로 호프)","64,000",,"4,880,200"',
    '2026-12-12 15:00:00,삼성꽃집 화환,"120,000",,"4,760,200"',
    '2026-12-14 08:30:00,하이패스,"3,200",,"4,757,000"',
    '2026-12-14 09:10:00,GS칼텍스 주유소,"70,000",,"4,687,000"',
    '2026-12-15 11:00:00,아파트 관리비,"210,000",,"4,477,000"',
    '2026-12-16 13:25:00,ChatGPT Plus (OpenAI),"29,000",,"4,448,000"',
    '2026-12-17 16:40:00,알파문구,"12,400",,"4,435,600"',
    '2026-12-18 10:00:00,네이버플러스 멤버십,"4,900",,"4,430,700"',
    '2026-12-19 20:10:00,동네 철물점,"15,000",,"4,415,700"',
    '2026-12-20 12:20:00,KTX 예매 (코레일),"59,800",,"4,355,900"'
  ].join('\n');

  /* ------------------------------------------------------------------------
     8. 최소 XLSX 리더 (ZIP 중앙 디렉터리 + DecompressionStream('deflate-raw'))
     ------------------------------------------------------------------------ */
  function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') {
      return Promise.reject(new Error('이 브라우저는 xlsx 압축 해제를 지원하지 않아요. CSV로 저장해서 올려 주세요.'));
    }
    try {
      var ds = new DecompressionStream('deflate-raw');
      var stream = new Blob([bytes]).stream().pipeThrough(ds);
      return new Response(stream).arrayBuffer().then(function (ab) { return new Uint8Array(ab); });
    } catch (e) {
      return Promise.reject(e);
    }
  }

  function unzipEntries(buffer) {
    var bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var eocd = -1;
    for (var i = bytes.length - 22; i >= Math.max(0, bytes.length - 66000); i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) { eocd = i; break; }
    }
    if (eocd < 0) return Promise.reject(new Error('ZIP(xlsx) 형식이 아니에요.'));
    var count = view.getUint16(eocd + 10, true);
    var cdOffset = view.getUint32(eocd + 16, true);
    var p = cdOffset;
    var entries = {};
    var pending = [];
    for (var n = 0; n < count; n++) {
      if (view.getUint32(p, true) !== 0x02014b50) break;
      var method = view.getUint16(p + 10, true);
      var compSize = view.getUint32(p + 20, true);
      var nameLen = view.getUint16(p + 28, true);
      var extraLen = view.getUint16(p + 30, true);
      var commentLen = view.getUint16(p + 32, true);
      var localOffset = view.getUint32(p + 42, true);
      var name = new TextDecoder('utf-8').decode(bytes.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      var lNameLen = view.getUint16(localOffset + 26, true);
      var lExtraLen = view.getUint16(localOffset + 28, true);
      var dataStart = localOffset + 30 + lNameLen + lExtraLen;
      var data = bytes.subarray(dataStart, dataStart + compSize);
      if (method === 0) {
        entries[name] = data.slice();
      } else if (method === 8) {
        pending.push((function (nm, d) {
          return inflateRaw(d).then(function (out) { entries[nm] = out; });
        })(name, data));
      }
    }
    return Promise.all(pending).then(function () { return entries; });
  }

  function utf8Decode(bytes) { return new TextDecoder('utf-8').decode(bytes); }

  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) return out;
    var doc = new DOMParser().parseFromString(xml, 'application/xml');
    var sis = doc.getElementsByTagNameNS('*', 'si');
    for (var i = 0; i < sis.length; i++) {
      var text = '';
      var ts = sis[i].getElementsByTagNameNS('*', 't');
      for (var j = 0; j < ts.length; j++) {
        // 발음 기호(rPh) 안의 t는 제외
        var parent = ts[j].parentNode;
        if (parent && parent.localName === 'rPh') continue;
        text += ts[j].textContent || '';
      }
      out.push(text);
    }
    return out;
  }

  function colIndexFromRef(ref) {
    var letters = String(ref || '').replace(/[^A-Z]/gi, '').toUpperCase();
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  function parseSheetXml(xml, shared) {
    var doc = new DOMParser().parseFromString(xml, 'application/xml');
    var rowNodes = doc.getElementsByTagNameNS('*', 'row');
    var grid = [];
    var seqRow = 0;
    for (var i = 0; i < rowNodes.length; i++) {
      var rowNode = rowNodes[i];
      var rAttr = parseInt(rowNode.getAttribute('r'), 10);
      var rIdx = isFinite(rAttr) && rAttr > 0 ? rAttr - 1 : seqRow;
      seqRow = rIdx + 1;
      var cells = rowNode.getElementsByTagNameNS('*', 'c');
      var arr = [];
      var seqCol = 0;
      for (var j = 0; j < cells.length; j++) {
        var c = cells[j];
        var ref = c.getAttribute('r');
        var cIdx = ref ? colIndexFromRef(ref) : seqCol;
        seqCol = cIdx + 1;
        var type = c.getAttribute('t') || '';
        var val = '';
        if (type === 's') {
          var vNode = c.getElementsByTagNameNS('*', 'v')[0];
          var si = vNode ? parseInt(vNode.textContent, 10) : -1;
          val = shared[si] != null ? shared[si] : '';
        } else if (type === 'inlineStr') {
          var isNode = c.getElementsByTagNameNS('*', 'is')[0];
          val = isNode ? isNode.textContent : '';
        } else {
          var v2 = c.getElementsByTagNameNS('*', 'v')[0];
          val = v2 ? v2.textContent : '';
        }
        arr[cIdx] = val;
      }
      for (var k = 0; k < arr.length; k++) if (arr[k] === undefined) arr[k] = '';
      grid[rIdx] = arr;
    }
    var out = [];
    for (var r = 0; r < grid.length; r++) out.push(grid[r] || []);
    return out.filter(function (row) {
      return row.some(function (c) { return String(c == null ? '' : c).trim() !== ''; });
    });
  }

  function parseXlsxBuffer(buffer) {
    return unzipEntries(buffer).then(function (files) {
      var sheetKeys = Object.keys(files).filter(function (k) { return /^xl\/worksheets\/sheet\d+\.xml$/i.test(k); })
        .sort(function (a, b) {
          var na = parseInt((a.match(/sheet(\d+)/i) || [0, 0])[1], 10);
          var nb = parseInt((b.match(/sheet(\d+)/i) || [0, 0])[1], 10);
          return na - nb;
        });
      if (!sheetKeys.length) throw new Error('엑셀 시트를 찾지 못했어요.');
      var shared = files['xl/sharedStrings.xml'] ? parseSharedStrings(utf8Decode(files['xl/sharedStrings.xml'])) : [];
      var sheetXml = utf8Decode(files[sheetKeys[0]]);
      return parseSheetXml(sheetXml, shared);
    });
  }

  /* ------------------------------------------------------------------------
     9. UI
     ------------------------------------------------------------------------ */
  if (typeof document === 'undefined') {
    // 테스트(Node 등)에서 순수 함수만 쓸 때
    global.SpendClassifier = {
      CATEGORIES: CATEGORIES, RULES: FLAT_RULES, classifyMerchant: classifyMerchant,
      parseAmount: parseAmount, parseDate: parseDate, parseDelimited: parseDelimited,
      detectMapping: detectMapping, buildTransactions: buildTransactions, aggregate: aggregate,
      toCSV: toCSV, sampleCsv: SAMPLE_CSV, decodeText: decodeText
    };
    return;
  }

  var $ = function (sel) { return document.querySelector(sel); };
  var $$ = function (sel) { return Array.prototype.slice.call(document.querySelectorAll(sel)); };

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function fmtWon(n) {
    var num = Number(n) || 0;
    return num.toLocaleString('ko-KR') + '원';
  }

  function fmtPct(p) {
    if (!isFinite(p)) return '0%';
    return (Math.round(p * 10) / 10).toFixed(1).replace(/\.0$/, '') + '%';
  }

  var state = {
    files: [],
    pendingFiles: [],
    mappingFileId: null,
    fileSeq: 0,
    fileName: '',
    source: '',
    grid: null,
    headerIdx: 0,
    headers: [],
    mapping: null,
    mappingHits: {},
    autoMapping: true,
    txs: [],
    mode: 'tax',
    search: '',
    filterCat: 'all',
    view: []
  };

  var toastTimer = null;
  function showToast(msg) {
    var el = $('#toast');
    if (!el) return;
    el.textContent = msg;
    el.hidden = false;
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.hidden = true; }, 2600);
  }

  /* ---- config 슬롯 렌더 ---- */
  function renderSlots() {
    /* 함께 보면 좋은 실전 가이드 — 2팀 전자책 (결과 영역 아래 · 자사 전자책 안내 카드) */
    var eg = CONFIG.ebookGuide || {};
    var egSlot = document.getElementById('ebook-guide-slot');
    if (egSlot) {
      var egUrl = String(eg.url || '');
      if (eg.enabled && /^https?:\/\//.test(egUrl)) {
        egSlot.hidden = false;
        egSlot.setAttribute('data-slot-state', 'active');
        var egPoints = Array.isArray(eg.points) && eg.points.length
          ? '<ul class="book-guide-points" aria-label="핵심 구성">' + eg.points.map(function (pt) { return '<li>' + escapeHtml(pt) + '</li>'; }).join('') + '</ul>'
          : '';
        egSlot.innerHTML =
          '<article class="book-guide" id="ebook-guide-card" aria-labelledby="ebook-guide-title">' +
            '<div class="book-guide-cover" aria-hidden="true">' +
              (eg.coverKicker ? '<span class="book-guide-cover-kicker">' + escapeHtml(eg.coverKicker) + '</span>' : '') +
              '<strong class="book-guide-cover-title">' + escapeHtml(eg.coverTitle || eg.title || '') + '</strong>' +
              (eg.coverAuthor ? '<span class="book-guide-cover-author">' + escapeHtml(eg.coverAuthor) + '</span>' : '') +
            '</div>' +
            '<div class="book-guide-body">' +
              '<span class="book-guide-kicker">' + escapeHtml(eg.kicker || '함께 보면 좋은 실전 가이드') + '</span>' +
              '<h2 class="book-guide-title" id="ebook-guide-title">' + escapeHtml(eg.title || '') + '</h2>' +
              '<p class="book-guide-desc">' + escapeHtml(eg.description || '') + '</p>' +
              egPoints +
              '<div class="book-guide-foot">' +
                '<p class="book-guide-meta">' +
                  (eg.price ? '<strong class="book-guide-price">' + escapeHtml(eg.price) + '</strong>' : '') +
                  (eg.priceNote ? '<span class="book-guide-note">' + escapeHtml(eg.priceNote) + '</span>' : '') +
                '</p>' +
                '<a class="btn btn-primary" id="ebook-guide-cta" href="' + escapeHtml(egUrl) + '" target="_blank" rel="' + escapeHtml(eg.rel || 'noopener') + '">' +
                  escapeHtml(eg.ctaLabel || '살펴보기') +
                '</a>' +
              '</div>' +
            '</div>' +
          '</article>';
      } else {
        egSlot.hidden = true;
        egSlot.setAttribute('data-slot-state', 'off');
        egSlot.innerHTML = '';
      }
    }

    /* AI 부수익 1분 진단기 배너 */
    var ai = CONFIG.aiFinderBanner || {};
    var aiSlot = document.getElementById('ai-finder-slot');
    if (aiSlot) {
      var aiUrl = String(ai.url || '');
      if (ai.enabled && /^https?:\/\//.test(aiUrl)) {
        aiSlot.hidden = false;
        aiSlot.setAttribute('data-slot-state', 'active');
        var bullets = Array.isArray(ai.bullets) && ai.bullets.length
          ? '<ul class="promo-bullets">' + ai.bullets.map(function (b) { return '<li>' + escapeHtml(b) + '</li>'; }).join('') + '</ul>'
          : '';
        aiSlot.innerHTML =
          '<aside class="promo-card promo-ai" id="ai-finder-card" aria-label="' + escapeHtml(ai.title || '연결 배너') + '">' +
            '<div class="promo-body">' +
              '<span class="promo-badge">' + escapeHtml(ai.badge || '추천') + '</span>' +
              '<h3 class="promo-title">' + escapeHtml(ai.title || '') + '</h3>' +
              '<p class="promo-desc">' + escapeHtml(ai.description || '') + '</p>' +
              bullets +
              (ai.note ? '<p class="promo-note">' + escapeHtml(ai.note) + '</p>' : '') +
            '</div>' +
            '<div class="promo-action">' +
              (ai.priceLabel ? '<p class="promo-price"><span>' + escapeHtml(ai.priceLabel) + '</span></p>' : '') +
              '<a class="btn btn-primary" id="ai-finder-cta" href="' + escapeHtml(aiUrl) + '" target="_blank" rel="' + escapeHtml(ai.rel || 'noopener') + '">' +
                escapeHtml(ai.ctaLabel || '보러 가기') + '</a>' +
            '</div>' +
          '</aside>';
      } else {
        aiSlot.hidden = true;
        aiSlot.setAttribute('data-slot-state', 'off');
        aiSlot.innerHTML = '';
      }
    }

    /* 쿠팡 파트너스 슬롯 — coupangActive: false 기본 (준비된 플레이스홀더) */
    var cp = CONFIG.coupangBanner || {};
    var cpSlot = document.getElementById('coupang-banner-slot');
    if (cpSlot) {
      var cpUrl = String(cp.url || '');
      var coupangOn = CONFIG.coupangActive === true && cp.enabled !== false && /^https?:\/\//.test(cpUrl);
      if (coupangOn) {
        cpSlot.hidden = false;
        cpSlot.setAttribute('data-slot-state', 'active');
        cpSlot.innerHTML =
          '<aside class="promo-card promo-coupang" id="coupang-banner" aria-label="' + escapeHtml(cp.title || '쿠팡 파트너스 배너') + '">' +
            (cp.imageUrl ? '<img class="promo-image" src="' + escapeHtml(cp.imageUrl) + '" alt="" loading="lazy">' : '') +
            '<div class="promo-body">' +
              '<span class="promo-badge promo-badge-coupang">' + escapeHtml(cp.badge || '쿠팡 파트너스') + '</span>' +
              '<h3 class="promo-title">' + escapeHtml(cp.title || '') + '</h3>' +
              '<p class="promo-desc">' + escapeHtml(cp.description || '') + '</p>' +
              '<p class="promo-disclosure" id="coupang-disclosure">' + escapeHtml(cp.disclosure || '') + '</p>' +
            '</div>' +
            '<div class="promo-action">' +
              '<a class="btn btn-primary" id="coupang-cta" href="' + escapeHtml(cpUrl) + '" target="_blank" rel="noopener sponsored">' +
                escapeHtml(cp.ctaLabel || '보러 가기') + '</a>' +
            '</div>' +
          '</aside>';
      } else {
        cpSlot.hidden = true;
        cpSlot.setAttribute('data-slot-state', 'off');
        cpSlot.innerHTML = '';
      }
    }

    /* 쿠팡 파트너스 중간 추천 카드 — 업로드 카드 바로 아래 · 첫 로드부터 항상 노출(네이티브 팁 카드), coupangActive로 함께 제어 */
    var cm = CONFIG.coupangMidBanner || {};
    var cmSlot = document.getElementById('coupang-mid-slot');
    if (cmSlot) {
      var cmUrl = String(cm.url || '');
      var coupangMidOn = CONFIG.coupangActive === true && cm.enabled !== false && /^https?:\/\//.test(cmUrl);
      if (coupangMidOn) {
        cmSlot.hidden = false;
        cmSlot.setAttribute('data-slot-state', 'active');
        cmSlot.innerHTML =
          '<a class="tip-pick" id="coupang-mid-card" href="' + escapeHtml(cmUrl) + '" target="_blank" rel="noopener sponsored">' +
            (cm.kicker ? '<span class="tip-pick-kicker">' + escapeHtml(cm.kicker) + '</span>' : '') +
            '<span class="tip-pick-title">' + escapeHtml(cm.title || '') + '</span>' +
            '<span class="tip-pick-desc">' + escapeHtml(cm.description || '') + '</span>' +
            '<span class="tip-pick-more" id="coupang-mid-cta">' + escapeHtml(cm.ctaLabel || '자세히 보기') + ' <span aria-hidden="true">→</span></span>' +
            '<span class="tip-pick-foot"><span class="tip-pick-partner">쿠팡 파트너스</span><span id="coupang-mid-disclosure">' + escapeHtml(cm.disclosure || '') + '</span></span>' +
          '</a>';
      } else {
        cmSlot.hidden = true;
        cmSlot.setAttribute('data-slot-state', 'off');
        cmSlot.innerHTML = '';
      }
    }

    /* AdSense 준비 컨테이너 — adsense.enabled 일 때만 외부 스크립트 로드 */
    var ad = CONFIG.adsense || {};
    var adContainer = document.getElementById('ad-container');
    if (adContainer) {
      if (ad.enabled && ad.client && ad.slot) {
        adContainer.hidden = false;
        adContainer.innerHTML = '<ins class="adsbygoogle" style="display:block" data-ad-client="' + escapeHtml(ad.client) +
          '" data-ad-slot="' + escapeHtml(ad.slot) + '" data-ad-format="' + escapeHtml(ad.format || 'auto') +
          '" data-full-width-responsive="true"></ins>';
        var s = document.createElement('script');
        s.async = true;
        s.src = 'https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=' + encodeURIComponent(ad.client);
        s.crossOrigin = 'anonymous';
        s.onload = function () {
          try { (window.adsbygoogle = window.adsbygoogle || []).push({}); } catch (e) { /* ignore */ }
        };
        document.head.appendChild(s);
      } else {
        adContainer.hidden = true;
        adContainer.innerHTML = '';
      }
    }
  }

  function applyConfiguredUrls() {
    var base = String(CONFIG.siteUrl || '').trim();
    if (!base) return;
    if (!/\/$/.test(base)) base += '/';
    var canonical = document.querySelector('link[rel="canonical"]');
    if (canonical) canonical.setAttribute('href', base);
    var ogUrl = document.querySelector('meta[property="og:url"]');
    if (ogUrl) ogUrl.setAttribute('content', base);
    var ogImg = document.querySelector('meta[property="og:image"]');
    if (ogImg) ogImg.setAttribute('content', base + 'previews/og.png');
    var twImg = document.querySelector('meta[name="twitter:image"]');
    if (twImg) twImg.setAttribute('content', base + 'previews/og.png');
    $$('script[type="application/ld+json"]').forEach(function (s) {
      try {
        var data = JSON.parse(s.textContent);
        if (data && data['@type'] === 'WebApplication') { data.url = base; s.textContent = JSON.stringify(data); }
      } catch (e) { /* ignore */ }
    });
  }

  /* ---- 컬럼 매핑 UI ---- */
  function columnLabel(headers, j) {
    var h = headers[j];
    var name = String(h == null ? '' : h).trim();
    return (j + 1) + '. ' + (name || '(빈 헤더)');
  }

  function fillMappingSelects(headers, mapping) {
    var fields = ['date', 'merchant', 'amount', 'deposit', 'memo'];
    fields.forEach(function (f) {
      var sel = document.getElementById('map-' + f);
      if (!sel) return;
      var html = '<option value="-1">(없음)</option>';
      for (var j = 0; j < headers.length; j++) {
        html += '<option value="' + j + '">' + escapeHtml(columnLabel(headers, j)) + '</option>';
      }
      sel.innerHTML = html;
      var idx = mapping && mapping[f] !== null && mapping[f] !== undefined ? mapping[f] : -1;
      sel.value = String(idx);
    });
  }

  function mappingSummaryTextFor(file) {
    var m = (file && file.mapping) || {};
    var headers = (file && file.headers) || [];
    var names = { date: '날짜', merchant: '가맹점', amount: '금액', deposit: '입금', memo: '메모' };
    var parts = [];
    ['date', 'merchant', 'amount', 'deposit'].forEach(function (f) {
      if (m[f] !== null && m[f] !== undefined && headers[m[f]] !== undefined) {
        parts.push(names[f] + '=' + (String(headers[m[f]] || '').trim() || ('컬럼' + (m[f] + 1))));
      }
    });
    return parts.join(' · ');
  }

  function openMappingPanelFor(fileEntry, statusText, expanded) {
    var panel = $('#mapping-panel');
    if (!panel) return;
    panel.hidden = false;
    state.mappingFileId = fileEntry ? fileEntry.id : null;
    fillMappingSelects(fileEntry ? fileEntry.headers : [], fileEntry ? fileEntry.mapping : null);
    var status = $('#mapping-status');
    if (status && statusText) status.textContent = statusText;
    var fileEl = $('#mapping-file');
    if (fileEl) fileEl.textContent = fileEntry ? ('대상: ' + fileEntry.fileName + ' (' + fileEntry.grid.length + '행)') : '';
    setMappingBodyVisible(expanded !== false);
  }

  function setMappingBodyVisible(visible) {
    var body = $('#mapping-body');
    var btn = $('#mapping-toggle');
    if (body) body.hidden = !visible;
    if (btn) {
      btn.textContent = visible ? '접기' : '펼치기';
      btn.setAttribute('aria-expanded', visible ? 'true' : 'false');
    }
  }

  function closeMappingPanel() {
    var panel = $('#mapping-panel');
    if (panel) panel.hidden = true;
    state.mappingFileId = null;
  }

  /* ---- 다중 파일 데이터 수집 ---- */
  function deriveSourceLabel(fileName) {
    var name = String(fileName == null ? '' : fileName).trim();
    if (!name) return '내역';
    var m = name.match(/^(.*)\.[A-Za-z0-9]{2,5}$/);
    var base = m && m[1].trim() ? m[1].trim() : name;
    return base || name;
  }

  function nextFileId() {
    state.fileSeq += 1;
    return 'f-' + state.fileSeq;
  }

  function makeFileEntry(grid, fileName, sourceLabel, source) {
    var det = detectMapping(grid);
    return {
      id: nextFileId(),
      fileName: fileName || sourceLabel || '내역',
      sourceFile: sourceLabel || deriveSourceLabel(fileName || '내역'),
      source: source || 'file',
      grid: grid,
      headerIdx: det.headerIdx,
      headers: (grid[det.headerIdx] || []).slice(),
      mapping: det.map,
      mappingHits: det.hits || {},
      autoMapping: det.auto,
      txs: []
    };
  }

  function mappingUsable(entry) {
    var m = entry.mapping || {};
    return m.date !== null && (m.merchant !== null || m.amount !== null || m.deposit !== null);
  }

  function addGridEntry(grid, fileName, sourceLabel, source) {
    if (!grid || !grid.length) return 'empty';
    var entry = makeFileEntry(grid, fileName, sourceLabel, source);
    if (mappingUsable(entry)) {
      entry.txs = buildTransactions(entry.grid, entry.headerIdx, entry.mapping, entry.sourceFile);
      if (entry.txs.length) {
        state.files.push(entry);
        return 'added';
      }
    }
    state.pendingFiles.push(entry);
    return 'pending';
  }

  function pendingStatusText(entry) {
    var m = entry.mapping || {};
    var hasDate = m.date !== null && m.date !== undefined;
    var hasOther = m.merchant !== null || m.amount !== null || m.deposit !== null;
    if (!hasDate || !hasOther) {
      return '헤더를 자동으로 찾지 못했어요. 날짜·가맹점·금액 컬럼을 직접 골라 주세요.';
    }
    if (!entry.autoMapping) {
      return '헤더를 일부만 인식했어요. 컬럼이 맞는지 확인하고 필요하면 바꿔 주세요.';
    }
    return '금액이 있는 거래를 찾지 못했어요. 출금·결제금액 컬럼을 직접 지정해 주세요.';
  }

  function openPendingMapping() {
    if (!state.pendingFiles.length) { closeMappingPanel(); return; }
    var entry = state.pendingFiles[0];
    openMappingPanelFor(entry, pendingStatusText(entry), true);
  }

  function combineFiles() {
    var combined = [];
    state.files.forEach(function (f) {
      f.txs.forEach(function (t) { combined.push(t); });
    });
    combined.forEach(function (t, i) { t.id = 'tx-' + i; });
    state.txs = combined;
    if (state.files.length === 1) {
      var f = state.files[0];
      state.grid = f.grid;
      state.headerIdx = f.headerIdx;
      state.headers = f.headers;
      state.mapping = f.mapping;
      state.mappingHits = f.mappingHits;
      state.autoMapping = f.autoMapping;
      state.fileName = f.fileName;
      state.source = f.source;
    } else if (state.files.length > 1) {
      state.grid = null;
      state.headerIdx = state.files[0].headerIdx;
      state.headers = state.files[0].headers;
      state.mapping = state.files[0].mapping;
      state.mappingHits = state.files[0].mappingHits;
      state.autoMapping = state.files.every(function (x) { return x.autoMapping; });
      state.fileName = state.files[0].fileName + ' 외 ' + (state.files.length - 1) + '개 파일';
      state.source = 'merged';
    } else {
      state.grid = null;
      state.headerIdx = 0;
      state.headers = [];
      state.mapping = null;
      state.mappingHits = {};
      state.autoMapping = true;
      state.fileName = '';
      state.source = '';
    }
  }

  function resetSearchFilter() {
    state.search = '';
    state.filterCat = 'all';
    var searchEl = $('#search-input'); if (searchEl) searchEl.value = '';
    var filterEl = $('#filter-category'); if (filterEl) filterEl.value = 'all';
  }

  function readFileGrid(file) {
    var name = (file && file.name) || '내역';
    var ext = (name.split('.').pop() || '').toLowerCase();
    return file.arrayBuffer().then(function (buf) {
      if (ext === 'xlsx') return parseXlsxBuffer(buf);
      return parseDelimited(decodeText(buf));
    });
  }

  function handleFiles(fileList) {
    var arr = [];
    for (var i = 0; i < (fileList ? fileList.length : 0); i++) arr.push(fileList[i]);
    if (!arr.length) return;
    showToast(arr.length > 1 ? (arr.length + '개 파일을 읽는 중…') : '파일을 읽는 중…');
    Promise.all(arr.map(function (f) {
      return readFileGrid(f).then(function (grid) {
        return { file: f, name: (f && f.name) || '내역', grid: grid };
      }).catch(function (err) {
        showToast('파일을 읽지 못했어요: ' + ((f && f.name) || '파일') + ' — ' + (err && err.message ? err.message : '형식을 확인해 주세요'));
        return null;
      });
    })).then(function (parsedList) {
      var added = 0;
      var anyGrid = false;
      parsedList.forEach(function (r) {
        if (!r || !r.grid || !r.grid.length) return;
        anyGrid = true;
        var label = deriveSourceLabel(r.name);
        var status = addGridEntry(r.grid, r.name, label, 'file');
        if (status === 'added') added++;
      });
      if (added > 0) {
        resetSearchFilter();
        combineFiles();
        var result = $('#result');
        if (result) {
          result.hidden = false;
          renderAll();
          try { result.scrollIntoView({ block: 'start' }); } catch (e) { /* ignore */ }
        }
      }
      if (state.pendingFiles.length) {
        openPendingMapping();
      } else if (added > 0) {
        closeMappingPanel();
        showToast(state.files.length > 1
          ? (state.files.length + '개 파일을 합산했어요 · 총 ' + state.txs.length + '건')
          : '파일을 100% 브라우저에서 읽어 분류했어요');
      } else if (!anyGrid) {
        showToast('읽을 수 있는 내역이 없어요. 파일 내용을 확인해 주세요.');
      }
    });
  }

  function removeFile(fileId) {
    var idx = -1;
    for (var i = 0; i < state.files.length; i++) {
      if (state.files[i].id === fileId) { idx = i; break; }
    }
    if (idx < 0) return;
    var removed = state.files.splice(idx, 1)[0];
    combineFiles();
    if (!state.files.length && !state.pendingFiles.length) {
      clearAllState();
      var result = $('#result'); if (result) result.hidden = true;
      closeMappingPanel();
      renderFileBar();
      showToast('불러온 파일을 모두 제거했어요. 브라우저 메모리에서도 사라졌습니다.');
      return;
    }
    if (state.files.length) {
      var res = $('#result'); if (res) res.hidden = false;
      renderAll();
    } else {
      var res2 = $('#result'); if (res2) res2.hidden = true;
    }
    if (state.pendingFiles.length) openPendingMapping();
    showToast(removed.fileName + ' 파일을 빼고 합계를 다시 계산했어요');
  }

  /* ---- 렌더 ---- */
  function updateModeUI() {
    var result = $('#result');
    var isHousehold = state.mode === 'household';
    result.classList.toggle('mode-household', isHousehold);
    var note = $('#mode-note');
    if (note) {
      note.textContent = isHousehold
        ? '생활 가계부 모드 — 세무 힌트는 숨기고 총지출·카테고리 비중·최대 지출 1건 중심으로 간결하게 보여드려요.'
        : '세무 경비 모드 — 거래마다 공제 가능·주의 힌트와 세무 증빙 참고 합계를 함께 보여드려요.';
    }
    var taxCard = $('#sum-tax-card');
    if (taxCard) taxCard.classList.toggle('is-household', isHousehold);
  }

  function renderMeta() {
    var nameEl = $('#result-file-name');
    var files = state.files;
    if (nameEl) {
      if (!files.length) nameEl.textContent = '내역';
      else if (files.length === 1) nameEl.textContent = files[0].fileName;
      else nameEl.textContent = files[0].fileName + ' 외 ' + (files.length - 1) + '개 파일 (총 ' + files.length + '개 합산)';
    }
    var metaEl = $('#result-meta');
    var agg = aggregate(state.txs);
    if (metaEl) {
      if (files.length > 1) {
        var allAuto = files.every(function (x) { return x.autoMapping; });
        metaEl.textContent = '총 ' + state.txs.length + '건 · 지출 ' + agg.count + '건 · 입금 ' + agg.incomeCount +
          '건 · 파일 ' + files.length + '개 합산 · ' + (allAuto ? '컬럼 자동 인식' : '컬럼 직접 지정 포함');
      } else {
        var f = files[0] || null;
        var how = f && f.autoMapping ? '컬럼 자동 인식' : '컬럼 직접 지정';
        var detail = f ? mappingSummaryTextFor(f) : '';
        metaEl.textContent = '총 ' + state.txs.length + '건 · 지출 ' + agg.count + '건 · 입금 ' + agg.incomeCount +
          '건 · ' + how + (detail ? ' (' + detail + ')' : '');
      }
    }
  }

  function renderFileBar() {
    var bar = $('#file-bar');
    var list = $('#loaded-files');
    var cnt = $('#file-count');
    if (bar) bar.hidden = !state.files.length;
    if (cnt) cnt.textContent = String(state.files.length);
    if (list) {
      list.innerHTML = state.files.map(function (f) {
        return '<li class="file-chip" data-file-id="' + escapeHtml(f.id) + '">' +
          '<span class="file-chip-name" title="' + escapeHtml(f.fileName) + '">' + escapeHtml(f.fileName) + '</span>' +
          '<span class="file-chip-count">(' + f.txs.length + '건)</span>' +
          '<button type="button" class="file-chip-remove" data-file-id="' + escapeHtml(f.id) + '" aria-label="' + escapeHtml(f.fileName) + ' 제거">×</button>' +
        '</li>';
      }).join('');
    }
  }

  function renderSummary(agg) {
    var totalEl = $('#sum-total');
    if (totalEl) totalEl.textContent = fmtWon(agg.total);
    var totalSub = $('#sum-total-sub');
    if (totalSub) totalSub.textContent = '지출 ' + agg.count + '건 · 입금 제외';

    var countEl = $('#sum-count');
    if (countEl) countEl.textContent = agg.count + '건';
    var countSub = $('#sum-count-sub');
    if (countSub) countSub.textContent = '입금 ' + agg.incomeCount + '건 별도 (' + fmtWon(agg.incomeTotal) + ')';

    var topEl = $('#sum-topcat');
    var topSub = $('#sum-topcat-sub');
    if (topEl) topEl.textContent = agg.topCat ? agg.topCat.name : '-';
    if (topSub) {
      topSub.textContent = agg.topCat
        ? fmtWon(agg.topCat.amount) + ' · ' + fmtPct(agg.topCat.pct)
        : '지출 내역 없음';
    }

    var isHousehold = state.mode === 'household';
    var labelEl = $('#sum-tax-label');
    var taxEl = $('#sum-tax');
    var taxSub = $('#sum-tax-sub');
    var taxCard = $('#sum-tax-card');
    if (isHousehold) {
      if (labelEl) labelEl.textContent = '최대 지출 1건';
      if (taxEl) taxEl.textContent = agg.biggest ? fmtWon(agg.biggest.amount) : '—';
      if (taxSub) taxSub.textContent = agg.biggest ? (agg.biggest.merchant + ' · ' + (CAT_MAP[agg.biggest.category] || CAT_MAP.etc).name) : '지출 내역 없음';
      if (taxCard) taxCard.setAttribute('data-mode', 'household');
    } else {
      if (labelEl) labelEl.textContent = '세무 증빙 참고 합계';
      if (taxEl) taxEl.textContent = fmtWon(agg.deductibleTotal);
      if (taxSub) taxSub.textContent = '공제 가능 항목 합계 · 증빙 보관 기준';
      if (taxCard) taxCard.setAttribute('data-mode', 'tax');
    }
  }

  function renderDonut(agg) {
    var svg = $('#donut');
    if (!svg) return;
    var R = 70;
    var C = 2 * Math.PI * R;
    var html = '<circle cx="100" cy="100" r="' + R + '" fill="none" stroke="#EDF3F9" stroke-width="26"></circle>';
    var offset = 0;
    agg.sortedActive.forEach(function (c) {
      var dash = (c.pct / 100) * C;
      if (dash <= 0) return;
      html += '<circle cx="100" cy="100" r="' + R + '" fill="none" stroke="' + c.color + '" stroke-width="26" ' +
        'stroke-dasharray="' + Math.max(dash - 1.2, 0.5).toFixed(2) + ' ' + C.toFixed(2) + '" ' +
        'stroke-dashoffset="' + (-offset).toFixed(2) + '" data-cat="' + c.key + '"><title>' +
        escapeHtml(c.name) + ' ' + fmtPct(c.pct) + '</title></circle>';
      offset += dash;
    });
    svg.innerHTML = html;
    var totalEl = $('#donut-total');
    if (totalEl) totalEl.textContent = fmtWon(agg.total);
    svg.setAttribute('aria-label', '카테고리별 지출 비중 도넛 차트 · 총 ' + fmtWon(agg.total));
  }

  function renderBars(agg) {
    var list = $('#bar-list');
    if (!list) return;
    if (!agg.sortedActive.length) {
      list.innerHTML = '<li class="bar-empty">지출 내역이 없어요.</li>';
      return;
    }
    var active = agg.sortedActive.slice();
    var zeros = agg.cats.filter(function (c) { return c.amount === 0; });
    var all = active.concat(zeros);
    list.innerHTML = all.map(function (c) {
      var isZero = c.amount === 0;
      return '<li class="bar-item' + (isZero ? ' is-zero' : '') + '" data-cat="' + c.key + '">' +
        '<span class="bar-name"><span class="bar-dot" style="background:' + c.color + '"></span>' + escapeHtml(c.name) + '</span>' +
        '<span class="bar-track"><span class="bar-fill" style="width:' + Math.max(c.pct, 0).toFixed(1) + '%;background:' + c.color + '"></span></span>' +
        '<span class="bar-amt">' + fmtWon(c.amount) + '</span>' +
        '<span class="bar-pct">' + fmtPct(c.pct) + '</span>' +
      '</li>';
    }).join('');
  }

  function rowMatchesFilter(t, q) {
    if (state.filterCat === 'income') {
      if (t.kind !== 'income') return false;
    } else if (state.filterCat !== 'all') {
      if (t.kind === 'income') return false;
      if (t.category !== state.filterCat) return false;
    }
    if (!q) return true;
    var meta = CAT_MAP[t.category];
    var hay = [
      t.date, t.dateRaw, t.sourceFile, t.merchant, t.memo, t.keyword,
      meta ? meta.name : '수입', meta ? meta.taxLabel : '',
      String(t.amount)
    ].join(' ').toLowerCase();
    return hay.indexOf(q) !== -1;
  }

  function renderTable() {
    var tbody = $('#tx-body');
    var table = $('#ledger-table');
    var empty = $('#table-empty');
    if (!tbody) return;
    var q = String(state.search || '').trim().toLowerCase();
    var filtered = state.txs.filter(function (t) { return rowMatchesFilter(t, q); });
    state.view = filtered;

    var countPill = $('#table-count');
    if (countPill) {
      countPill.textContent = (q || state.filterCat !== 'all')
        ? ('표시 ' + filtered.length + ' / ' + state.txs.length + '건')
        : (state.txs.length + '건');
    }

    if (!filtered.length) {
      tbody.innerHTML = '';
      if (table) table.hidden = true;
      if (empty) empty.hidden = false;
    } else {
      if (table) table.hidden = false;
      if (empty) empty.hidden = true;
      tbody.innerHTML = filtered.map(function (t) {
        var isIncome = t.kind === 'income';
        var meta = CAT_MAP[t.category] || CAT_MAP.etc;
        var dateText = t.date || t.dateRaw || '-';
        var sourceText = t.sourceFile || '-';
        var memoHtml = t.memo ? '<span class="tx-memo">' + escapeHtml(t.memo) + '</span>' : '';
        var amountText = (isIncome ? '+' : '') + fmtWon(t.amount);

        var evidenceHtml;
        if (isIncome) {
          evidenceHtml = '<span class="income-badge">수입 · 지출 제외</span>';
        } else if (t.keyword) {
          evidenceHtml = '<span class="tx-keyword">매칭: ' + escapeHtml(t.keyword) + '</span>' +
            (t.overridden ? '<span class="override-badge">직접 지정</span>' : '');
        } else {
          evidenceHtml = '<span class="tx-keyword is-none">키워드 없음</span>' +
            (t.overridden ? '<span class="override-badge">직접 지정</span>' : '');
        }

        var catHtml;
        if (isIncome) {
          catHtml = '<span class="income-badge">수입(지출제외)</span>';
        } else {
          var opts = CATEGORIES.map(function (c) {
            return '<option value="' + c.key + '"' + (c.key === t.category ? ' selected' : '') + '>' + escapeHtml(c.name) + '</option>';
          }).join('');
          catHtml = '<select class="cat-select" data-idx="' + t.id + '" aria-label="' + escapeHtml(t.merchant) + ' 분류 수정" ' +
            'style="border-color:' + meta.color + ';background-color:' + meta.tint + '">' + opts + '</select>';
        }

        var taxHtml = isIncome
          ? '<span class="tax-badge tax-check">—</span>'
          : '<span class="tax-badge tax-' + meta.tax + '">' + escapeHtml(meta.taxLabel) + '</span>';

        return '<tr class="' + (isIncome ? 'row-income' : 'row-expense') + '" data-tx="' + t.id + '">' +
          '<td class="tx-date" data-label="날짜">' + escapeHtml(dateText) + '</td>' +
          '<td class="tx-source" data-label="출처"><span class="source-badge" title="' + escapeHtml(sourceText) + '">' + escapeHtml(sourceText) + '</span></td>' +
          '<td class="tx-merchant-wrap" data-label="가맹점·적요"><span class="tx-merchant">' + escapeHtml(t.merchant) + '</span>' + memoHtml + '</td>' +
          '<td class="num tx-amount' + (isIncome ? ' is-income' : '') + '" data-label="금액">' + amountText + '</td>' +
          '<td class="tx-evidence" data-label="자동 분류 근거">' + evidenceHtml + '</td>' +
          '<td class="tx-cat" data-label="분류">' + catHtml + '</td>' +
          '<td class="col-tax" data-label="세무 힌트">' + taxHtml + '</td>' +
        '</tr>';
      }).join('');
    }

    var foot = $('#table-foot-note');
    if (foot) {
      var parts = [];
      var agg = aggregate(state.txs);
      if (agg.incomeCount > 0) {
        parts.push('입금 ' + agg.incomeCount + '건 · 합계 ' + fmtWon(agg.incomeTotal) + '은 지출 합계와 카테고리 비중에서 제외됩니다.');
      }
      parts.push('분류 결과는 키워드 기반 참고용입니다. 셀렉트에서 분류를 바꾸면 합계·차트·CSV에 바로 반영됩니다.');
      foot.textContent = parts.join(' ');
    }
  }

  function renderAll() {
    var agg = aggregate(state.txs);
    updateModeUI();
    renderMeta();
    renderFileBar();
    renderSummary(agg);
    renderDonut(agg);
    renderBars(agg);
    renderTable();
  }

  function renderSummaryOnly() {
    var agg = aggregate(state.txs);
    updateModeUI();
    renderSummary(agg);
  }

  /* ---- 이벤트 핸들러 ---- */
  function handleCategoryChange(el) {
    var idx = el.getAttribute('data-idx');
    var tx = null;
    for (var i = 0; i < state.txs.length; i++) { if (state.txs[i].id === idx) { tx = state.txs[i]; break; } }
    if (!tx) return;
    var next = el.value;
    if (!CAT_MAP[next]) return;
    tx.category = next;
    tx.overridden = next !== tx.autoCategory;
    var agg = aggregate(state.txs);
    renderSummary(agg);
    renderDonut(agg);
    renderBars(agg);
    renderTable();
    showToast('분류를 「' + CAT_MAP[next].name + '」로 바꿨어요' + (tx.overridden ? ' (직접 지정)' : ' (자동 분류와 동일)'));
  }

  function exportCsv() {
    if (!state.txs.length) return;
    var csv = toCSV(state.txs);
    var blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = EXPORT_FILENAME;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
    showToast('CSV 파일을 내려받았어요 · ' + EXPORT_FILENAME + ' (UTF-8 BOM · 엑셀 호환)');
  }

  function clearAllState() {
    state.files = [];
    state.pendingFiles = [];
    state.mappingFileId = null;
    state.grid = null; state.headers = []; state.mapping = null; state.mappingHits = {};
    state.txs = []; state.fileName = ''; state.source = ''; state.search = ''; state.filterCat = 'all';
    state.autoMapping = true; state.view = [];
  }

  function resetAll() {
    clearAllState();
    var result = $('#result'); if (result) result.hidden = true;
    var panel = $('#mapping-panel'); if (panel) panel.hidden = true;
    var pastePanel = $('#paste-panel'); if (pastePanel) pastePanel.hidden = true;
    var pasteToggle = $('#paste-toggle'); if (pasteToggle) pasteToggle.setAttribute('aria-expanded', 'false');
    var fileInput = $('#file-input'); if (fileInput) fileInput.value = '';
    var pasteArea = $('#paste-area'); if (pasteArea) pasteArea.value = '';
    var searchEl = $('#search-input'); if (searchEl) searchEl.value = '';
    var filterEl = $('#filter-category'); if (filterEl) filterEl.value = 'all';
    renderFileBar();
    var cls = $('#classifier'); if (cls) { try { cls.scrollIntoView({ block: 'start' }); } catch (e) { /* ignore */ } }
    showToast('내역을 모두 지웠어요. 브라우저 메모리에서도 사라졌습니다.');
  }

  function loadSample() {
    clearAllState();
    var grid = parseDelimited(SAMPLE_CSV);
    var entry = makeFileEntry(grid, '예시 내역 (카카오뱅크·카드 혼합 25건)', '예시 내역', 'sample');
    entry.txs = buildTransactions(grid, entry.headerIdx, entry.mapping, entry.sourceFile);
    state.files.push(entry);
    resetSearchFilter();
    combineFiles();
    closeMappingPanel();
    var result = $('#result');
    if (result) result.hidden = false;
    renderAll();
    try { if (result) result.scrollIntoView({ block: 'start' }); } catch (e) { /* ignore */ }
    showToast('예시 내역 25건을 자동 분류했어요');
  }

  function bindEvents() {
    var dropzone = $('#dropzone');
    var fileInput = $('#file-input');
    if (dropzone && fileInput) {
      dropzone.addEventListener('click', function () { fileInput.click(); });
      dropzone.addEventListener('keydown', function (e) {
        if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); }
      });
      ['dragenter', 'dragover'].forEach(function (ev) {
        dropzone.addEventListener(ev, function (e) { e.preventDefault(); dropzone.classList.add('dragover'); });
      });
      ['dragleave', 'drop'].forEach(function (ev) {
        dropzone.addEventListener(ev, function (e) { e.preventDefault(); dropzone.classList.remove('dragover'); });
      });
      dropzone.addEventListener('drop', function (e) {
        var files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) handleFiles(files);
      });
      fileInput.addEventListener('change', function () {
        var picked = [];
        if (fileInput.files) {
          for (var i = 0; i < fileInput.files.length; i++) picked.push(fileInput.files[i]);
        }
        fileInput.value = '';
        if (picked.length) handleFiles(picked);
      });
    }

    var addFileBtn = $('#add-file-btn');
    if (addFileBtn && fileInput) {
      addFileBtn.addEventListener('click', function () { fileInput.click(); });
    }

    var loadedFiles = $('#loaded-files');
    if (loadedFiles) {
      loadedFiles.addEventListener('click', function (e) {
        var target = e.target;
        while (target && target !== loadedFiles && !(target.classList && target.classList.contains('file-chip-remove'))) {
          target = target.parentNode;
        }
        if (target && target !== loadedFiles && target.classList) {
          var fid = target.getAttribute('data-file-id');
          if (fid) removeFile(fid);
        }
      });
    }

    var resultEl = $('#result');
    if (resultEl) {
      ['dragenter', 'dragover'].forEach(function (ev) {
        resultEl.addEventListener(ev, function (e) {
          if (e.dataTransfer && e.dataTransfer.types && Array.prototype.indexOf.call(e.dataTransfer.types, 'Files') !== -1) {
            e.preventDefault();
            resultEl.classList.add('dragover');
          }
        });
      });
      ['dragleave', 'drop'].forEach(function (ev) {
        resultEl.addEventListener(ev, function (e) {
          e.preventDefault();
          resultEl.classList.remove('dragover');
        });
      });
      resultEl.addEventListener('drop', function (e) {
        var files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) handleFiles(files);
      });
    }

    var pasteToggle = $('#paste-toggle');
    var pastePanel = $('#paste-panel');
    if (pasteToggle && pastePanel) {
      pasteToggle.addEventListener('click', function () {
        pastePanel.hidden = !pastePanel.hidden;
        pasteToggle.setAttribute('aria-expanded', pastePanel.hidden ? 'false' : 'true');
        if (!pastePanel.hidden) { var ta = $('#paste-area'); if (ta) ta.focus(); }
      });
    }
    var pasteCancel = $('#paste-cancel');
    if (pasteCancel && pastePanel) {
      pasteCancel.addEventListener('click', function () {
        pastePanel.hidden = true;
        if (pasteToggle) pasteToggle.setAttribute('aria-expanded', 'false');
      });
    }
    var pasteRun = $('#paste-run');
    if (pasteRun) {
      pasteRun.addEventListener('click', function () {
        var ta = $('#paste-area');
        var text = ta ? ta.value : '';
        if (!text || !text.trim()) { showToast('붙여넣을 내역을 입력해 주세요'); return; }
        var grid = parseDelimited(text);
        if (pastePanel) pastePanel.hidden = true;
        if (pasteToggle) pasteToggle.setAttribute('aria-expanded', 'false');
        var status = addGridEntry(grid, '엑셀에서 붙여넣은 내역', '엑셀 붙여넣기', 'paste');
        if (status === 'added') {
          resetSearchFilter();
          combineFiles();
          var pasteResult = $('#result');
          if (pasteResult) { pasteResult.hidden = false; renderAll(); }
          showToast(state.files.length > 1
            ? '붙여넣은 내역을 기존 합산에 이어 붙였어요 · 총 ' + state.txs.length + '건'
            : '붙여넣은 내역을 분류했어요');
        } else if (status === 'pending') {
          openPendingMapping();
        }
      });
    }

    var sampleBtn = $('#sample-btn');
    if (sampleBtn) sampleBtn.addEventListener('click', loadSample);
    var heroSampleBtn = $('#hero-sample-btn');
    if (heroSampleBtn) heroSampleBtn.addEventListener('click', loadSample);

    var mappingToggle = $('#mapping-toggle');
    if (mappingToggle) {
      mappingToggle.addEventListener('click', function () {
        var body = $('#mapping-body');
        setMappingBodyVisible(body ? body.hidden : false);
      });
    }
    var mappingApply = $('#mapping-apply');
    if (mappingApply) {
      mappingApply.addEventListener('click', function () {
        var readSel = function (f) {
          var el = document.getElementById('map-' + f);
          if (!el) return null;
          var v = parseInt(el.value, 10);
          return isFinite(v) && v >= 0 ? v : null;
        };
        var mapping = {
          date: readSel('date'), merchant: readSel('merchant'), amount: readSel('amount'),
          deposit: readSel('deposit'), memo: readSel('memo')
        };
        var pendingIdx = -1;
        for (var i = 0; i < state.pendingFiles.length; i++) {
          if (state.pendingFiles[i].id === state.mappingFileId) { pendingIdx = i; break; }
        }
        if (pendingIdx >= 0) {
          var entry = state.pendingFiles[pendingIdx];
          var txs = buildTransactions(entry.grid, entry.headerIdx, mapping, entry.sourceFile);
          if (!txs.length) { showToast('이 매핑에서는 거래를 찾지 못했어요. 컬럼을 다시 확인해 주세요.'); return; }
          entry.mapping = mapping;
          entry.autoMapping = false;
          entry.txs = txs;
          state.files.push(entry);
          state.pendingFiles.splice(pendingIdx, 1);
          resetSearchFilter();
          combineFiles();
          var resultP = $('#result');
          if (resultP) { resultP.hidden = false; renderAll(); }
          if (state.pendingFiles.length) {
            openPendingMapping();
          } else {
            closeMappingPanel();
            showToast('직접 지정한 매핑으로 분류했어요 · 총 ' + state.txs.length + '건');
          }
          return;
        }
        var target = null;
        for (var j = 0; j < state.files.length; j++) {
          if (state.files[j].id === state.mappingFileId) { target = state.files[j]; break; }
        }
        if (!target && state.files.length) target = state.files[state.files.length - 1];
        if (!target) return;
        var rebuilt = buildTransactions(target.grid, target.headerIdx, mapping, target.sourceFile);
        if (!rebuilt.length) { showToast('이 매핑에서는 거래를 찾지 못했어요. 컬럼을 다시 확인해 주세요.'); return; }
        target.mapping = mapping;
        target.autoMapping = false;
        target.txs = rebuilt;
        combineFiles();
        var result = $('#result');
        if (result) result.hidden = false;
        renderAll();
        closeMappingPanel();
        showToast('직접 지정한 매핑으로 다시 분류했어요');
      });
    }

    var openMappingBtn = $('#open-mapping-btn');
    if (openMappingBtn) {
      openMappingBtn.addEventListener('click', function () {
        var target = state.files.length ? state.files[state.files.length - 1] : null;
        if (!target && state.pendingFiles.length) target = state.pendingFiles[0];
        if (!target) return;
        openMappingPanelFor(target, '자동 인식된 컬럼입니다. 필요하면 바꿔서 다시 분류하세요.', true);
        var panel = $('#mapping-panel');
        if (panel) { try { panel.scrollIntoView({ block: 'center' }); } catch (e) { /* ignore */ } }
      });
    }

    var resetBtn = $('#reset-btn');
    if (resetBtn) resetBtn.addEventListener('click', resetAll);

    var exportBtn = $('#export-btn');
    if (exportBtn) exportBtn.addEventListener('click', exportCsv);

    var searchInput = $('#search-input');
    if (searchInput) {
      searchInput.addEventListener('input', function () {
        state.search = searchInput.value;
        renderTable();
      });
    }
    var filterSel = $('#filter-category');
    if (filterSel) {
      filterSel.addEventListener('change', function () {
        state.filterCat = filterSel.value;
        renderTable();
      });
    }

    var tbody = $('#tx-body');
    if (tbody) {
      tbody.addEventListener('change', function (e) {
        var target = e.target;
        if (target && target.classList && target.classList.contains('cat-select')) handleCategoryChange(target);
      });
    }

    $$('input[name="mode"]').forEach(function (radio) {
      radio.addEventListener('change', function () {
        if (!radio.checked) return;
        state.mode = radio.value === 'household' ? 'household' : 'tax';
        renderSummaryOnly();
        // 표의 세무 힌트 열 표시 전환 (모드별 안내)
        showToast(state.mode === 'household' ? '생활 가계부 모드로 전환했어요' : '프리랜서·사업자 세무 경비 모드로 전환했어요');
      });
    });
  }

  function init() {
    applyConfiguredUrls();
    renderSlots();
    bindEvents();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

  /* 테스트·디버그용 공개 API */
  global.SpendClassifier = {
    CATEGORIES: CATEGORIES,
    RULES: FLAT_RULES,
    classifyMerchant: classifyMerchant,
    parseAmount: parseAmount,
    parseDate: parseDate,
    parseDelimited: parseDelimited,
    decodeText: decodeText,
    detectMapping: detectMapping,
    buildTransactions: buildTransactions,
    aggregate: aggregate,
    toCSV: toCSV,
    sampleCsv: SAMPLE_CSV,
    exportFilename: EXPORT_FILENAME,
    parseXlsxBuffer: parseXlsxBuffer,
    deriveSourceLabel: deriveSourceLabel,
    getState: function () { return state; }
  };
})(typeof window !== 'undefined' ? window : globalThis);
