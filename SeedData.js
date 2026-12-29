/**
 * 여행 플래너 정적 참조 모듈
 * - 초기 엑셀 마이그레이션 완료로 개인 여행 일정·숙소·예약번호 시드는 소스에서 제거되었습니다.
 * - 실제 여행 데이터는 Google 스프레드시트에서만 관리됩니다.
 */

function getInitialHoneymoonSeed_() {
  return null;
}

/**
 * 스위스 교통권 구간별 참고 비교표 (UI 비교표 표시용)
 */
function getSwissPassComparisonTable_() {
  return {
    title: '스위스 교통권·산악열차 비용 비교 (7일 기준, 2등석 성인)',
    rateNote: '기준 환율 참고: 1 CHF ≈ 1,545원 · 일반 기차 5구간은 SBB 표준 정가 추정치(슈퍼세이버 적용 시 더 저렴)',
    recommendation: '스위스 하프페어 카드 (2인 약 CHF 989 / 약 152.9만 원) — 트래블 패스 8일권 대비 2인 약 57만 원(CHF 369) 절약',
    caution: '내국인용 Half Fare Travelcard 말고 관광객용 Swiss Half Fare Card(CHF 150) 구매 · 검표 시 여권 원본 필수',
    officialUrl: 'https://www.sbb.ch/en/offers/swiss-half-fare-card',
    rate: 1545,
    rows: [
      { route: '바젤 SBB → 그린델발트 터미널', date: '1일차', full: 70.00, half: 35.00, stp: 0.00, note: 'SBB 표준 추정' },
      { route: '그린델발트 터미널 → 체르마트', date: '4일차', full: 97.80, half: 48.90, stp: 0.00, note: 'SBB 표준 추정' },
      { route: '체르마트 → 루체른', date: '5일차', full: 100.00, half: 50.00, stp: 0.00, note: 'SBB 표준 추정' },
      { route: '루체른 → 취리히 HB', date: '6일차', full: 26.00, half: 13.00, stp: 0.00, note: 'SBB 직통' },
      { route: '취리히 시내·공항(S16 등)', date: '6~7일차', full: 16.00, half: 8.00, stp: 0.00, note: '트램·공항철도 추정' },
      { route: '융프라우요흐 왕복(터미널 출발)', date: '2일차', full: 201.60, half: 100.80, stp: 151.20, note: '겨울 비수기 · 하프페어 50% / STP 25%' },
      { route: '피르스트 곤돌라 왕복', date: '3일차', full: 76.00, half: 38.00, stp: 38.00, note: '겨울 비수기 · 50% 할인' },
      { route: '고르너그라트 왕복', date: '4일차', full: 102.00, half: 51.00, stp: 51.00, note: '겨울 비수기 · 50% 할인' },
      { route: '패스/카드 자체 비용', date: '-', full: 0.00, half: 150.00, stp: 439.00, note: '1개월 유효 / 8일 연속권' }
    ]
  };
}
