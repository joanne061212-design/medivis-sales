// 설정 - 배포할 때 이 파일만 고칩니다.
window.APP_CONFIG = {
  // 'sample' = 시험 데이터(data/sample.js), 'graph' = 회사 M365 로그인 후 공유 엑셀을 직접 읽음
  mode: 'graph',
  // 공유 엑셀을 Excel 웹에서 여는 주소(위쪽 "엑셀에서 입력" 버튼). 비우면 버튼을 숨깁니다.
  excelUrl: 'https://medivis0901.sharepoint.com/:x:/r/sites/Medivis/_layouts/15/Doc.aspx?sourcedoc=%7B5B5E2D5F-AB2E-4A03-B6EF-748B2A4CD9AC%7D&file=MEDIVIS%20%EC%98%81%EC%97%85%20%ED%98%84%ED%99%A9%20(%EA%B3%B5%EC%9C%A0).xlsx&action=default&mobileredirect=true',
  // 몇 초마다 엑셀을 다시 읽을지 (graph 모드)
  refreshSec: 60,
  // graph 모드 설정 - Microsoft Entra 앱 등록 후 채웁니다 (README.md 참고)
  graph: {
    clientId: '9fb1bd1e-e8da-460c-8f8b-25e29b353413',      // 애플리케이션(클라이언트) ID
    tenantId: '3c7c8d37-5487-4319-b032-9ad7358b8d08',      // 디렉터리(테넌트) ID
    // 공유 엑셀 위치. 위에서부터 차례로 시도하고 처음 열리는 것을 씁니다.
    //  1) SharePoint "링크 복사" 주소  2) 파일 직접 주소 (사이트 Medivis > 문서 > 영업 현황)
    shareUrl: [
      'https://medivis0901.sharepoint.com/:x:/r/sites/Medivis/_layouts/15/Doc.aspx?sourcedoc=%7B5B5E2D5F-AB2E-4A03-B6EF-748B2A4CD9AC%7D&file=MEDIVIS%20%EC%98%81%EC%97%85%20%ED%98%84%ED%99%A9%20(%EA%B3%B5%EC%9C%A0).xlsx&action=default&mobileredirect=true',
      'https://medivis0901.sharepoint.com/sites/Medivis/Shared Documents/영업 현황/MEDIVIS 영업 현황 (공유).xlsx'
    ]
  }
};
