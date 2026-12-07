// 인근 시세 조회: 국토교통부 아파트 매매 실거래가(공공데이터포털)를 시트에 채웁니다.
// 설정 탭의 지역, 기간, 면적을 읽고 실거래 탭을 새로 채웁니다. 요약 탭은 수식으로 계산됩니다.
// API 키는 코드에 적지 않고 스크립트 속성 API_KEY에 넣습니다. (일반 인증키 Decoding 값)

const ENDPOINT = 'https://apis.data.go.kr/1613000/RTMSDataSvcAptTrade/getRTMSDataSvcAptTrade';
const PAGE_SIZE = 1000;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('시세')
    .addItem('실거래가 가져오기', 'fetchTrades')
    .addToUi();
}

function fetchTrades() {
  const ss = SpreadsheetApp.getActive();
  const settings = ss.getSheetByName('설정');
  const out = ss.getSheetByName('실거래');

  const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!key) throw new Error('스크립트 속성에 API_KEY를 먼저 넣으세요.');

  const months = Number(settings.getRange('B3').getValue());
  const minArea = Number(settings.getRange('B4').getValue());
  const maxArea = Number(settings.getRange('B5').getValue());
  const regions = settings.getRange('A9:B28').getValues()
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) { return { name: String(r[0]).trim(), code: String(r[1]).trim() }; });
  if (!regions.length) throw new Error('설정 탭에 지역을 적으세요.');

  const yms = recentMonths_(months);
  const rows = [];

  regions.forEach(function (region) {
    yms.forEach(function (ym) {
      fetchMonth_(key, region.code, ym).forEach(function (item) {
        const area = Number(t_(item, 'excluUseAr', '전용면적'));
        if (area < minArea || area > maxArea) return;
        const amount = Number(t_(item, 'dealAmount', '거래금액').replace(/,/g, ''));
        const year = t_(item, 'dealYear', '년');
        const month = t_(item, 'dealMonth', '월');
        rows.push([
          region.name,
          "'" + region.code,
          Number(year) * 100 + Number(month),
          Number(t_(item, 'dealDay', '일')),
          t_(item, 'umdNm', '법정동'),
          t_(item, 'aptNm', '아파트'),
          area,
          Number(t_(item, 'floor', '층')),
          amount,
          Number(t_(item, 'buildYear', '건축년도'))
        ]);
      });
    });
  });

  const lastRow = out.getLastRow();
  if (lastRow > 1) out.getRange(2, 1, lastRow - 1, 10).clearContent();
  if (rows.length) out.getRange(2, 1, rows.length, 10).setValues(rows);
  SpreadsheetApp.getActive().toast(rows.length + '건을 가져왔습니다.', '시세', 5);
}

function recentMonths_(count) {
  const result = [];
  const now = new Date();
  for (let i = 0; i < count; i++) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    result.push(Utilities.formatDate(d, 'Asia/Seoul', 'yyyyMM'));
  }
  return result;
}

function fetchMonth_(key, lawdCd, ym) {
  const items = [];
  let page = 1;
  let total = 0;
  do {
    const url = ENDPOINT +
      '?serviceKey=' + encodeURIComponent(key) +
      '&LAWD_CD=' + encodeURIComponent(lawdCd) +
      '&DEAL_YMD=' + ym +
      '&pageNo=' + page +
      '&numOfRows=' + PAGE_SIZE;
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const body = res.getContentText();
    if (res.getResponseCode() !== 200) {
      throw new Error('API 오류 ' + res.getResponseCode() + ': ' + body.slice(0, 200));
    }
    const root = XmlService.parse(body).getRootElement();
    const header = root.getChild('header');
    const code = header ? header.getChildText('resultCode') : null;
    if (code && code !== '00' && code !== '000') {
      throw new Error('API 응답 오류 ' + code + ': ' + header.getChildText('resultMsg'));
    }
    const bodyEl = root.getChild('body');
    total = Number(bodyEl.getChildText('totalCount')) || 0;
    const itemsEl = bodyEl.getChild('items');
    const list = itemsEl ? itemsEl.getChildren('item') : [];
    list.forEach(function (it) { items.push(it); });
    page++;
  } while (items.length < total);
  return items;
}

// 같은 값을 영문 태그와 한글 태그 중 있는 쪽에서 읽습니다.
function t_(item) {
  for (let i = 1; i < arguments.length; i++) {
    const v = item.getChildText(arguments[i]);
    if (v !== null && v !== undefined) return String(v).trim();
  }
  return '';
}
