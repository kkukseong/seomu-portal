// ============================================================
// 서무업무 지원 포털 공통 모듈 (common.js)
// - 계좌 마스터 암호화 복호화 및 기존 마스터 + 신규 입력 인원 병합 다운로드
// - e호조 표준 은행코드 및 공통 날짜/금액/파일 유틸리티
// ============================================================

const EHOJO_BANK_CODES = [
  '001:한국은행', '002:산업은행', '003:기업은행', '004:국민은행', '005:외환은행',
  '007:수협은행', '008:수출입은행', '011:농협은행', '012:지역농축협', '020:우리은행',
  '023:SC제일은행', '027:한국씨티은행', '031:대구은행', '032:부산은행', '034:광주은행',
  '035:제주은행', '037:전북은행', '039:경남은행', '045:새마을금고', '048:신협',
  '050:상호저축은행', '052:모건스탠리은행', '054:HSBC은행', '055:도이치은행', '057:제이피모간체이스은행',
  '058:미즈호은행', '059:엠유에프지은행', '060:BOA은행', '061:비엔피파리바은행', '062:중국공상은행',
  '063:중국은행', '064:산림조합중앙회', '065:대화은행', '067:중국건설은행', '071:우체국',
  '081:하나은행', '088:신한은행', '089:케이뱅크', '090:카카오뱅크', '092:토스뱅크',
  '102:대신저축은행', '103:에스비아이저축은행', '104:에이치케이저축은행', '105:웰컴저축은행', '106:신한저축은행',
  '209:유안타증권', '218:KB증권', '221:상상인증권', '224:BNK투자증권', '225:IBK투자증권',
  '227:다올투자증권', '238:미래에셋증권', '240:삼성증권', '243:한국투자증권', '247:NH투자증권',
  '261:교보증권', '262:하이투자증권', '263:현대차증권', '264:키움증권', '265:이베스트투자증권',
  '266:SK증권', '267:대신증권', '268:메리츠종합금융증권', '269:한화투자증권', '270:하나증권',
  '271:토스증권', '278:신한투자증권', '279:DB금융투자', '280:유진투자증권', '287:메리츠증권',
  '288:카카오페이증권', '289:NH농협선물', '290:부국증권', '291:신영증권', '292:케이프투자증권',
  '293:한국증권금융', '294:한국포스증권'
];

// 세션 메모리 내 상태 (창을 닫으면 즉시 소멸)
let uploadedMasterRecords = []; // 업로드된 마스터 파일의 전체 직원 목록
const masterById = new Map();
const masterByName = new Map();
const sessionAccountEdits = new Map(); // 화면에서 사용자가 직접 입력·수정한 계좌 정보

let pendingEncryptedBuffer = null;
let pendingDecryptCallback = null;

// 은행명이나 코드만 적혀 있어도 e호조 표준 코드(예: "011:농협은행")로 정규화
function normalizeBankCode(rawBank) {
  const val = String(rawBank || '').trim();
  if (!val) return '';
  if (EHOJO_BANK_CODES.includes(val)) return val;

  const codeMatch = val.match(/^(\d{3})/);
  if (codeMatch) {
    const foundByCode = EHOJO_BANK_CODES.find(item => item.startsWith(codeMatch[1] + ':'));
    if (foundByCode) return foundByCode;
  }

  const cleanName = val.replace(/은행$/, '');
  const foundByName = EHOJO_BANK_CODES.find(item => item.includes(cleanName));
  return foundByName || val;
}

function rebuildMasterIndexes() {
  masterById.clear();
  masterByName.clear();
  uploadedMasterRecords.forEach(rec => {
    if (rec.empId) masterById.set(rec.empId, rec);
    if (rec.name) masterByName.set(rec.name, rec);
  });
}

// 특정 출장자의 계좌 조회 (화면 직접 입력·수정값 최우선 -> 마스터 파일 매칭값 차순위)
function getPersonAccount(person) {
  const edited = sessionAccountEdits.get(person.personKey);
  const master = (person.empId && masterById.get(person.empId)) || masterByName.get(person.name) || {};

  const bank = (edited && edited.bank !== undefined && edited.bank !== '')
    ? edited.bank
    : (edited && edited.bank === '' && master.bank === undefined ? '' : (edited?.bank ?? master.bank ?? ''));

  const accountNum = (edited && edited.accountNum !== undefined)
    ? edited.accountNum
    : (master.accountNum || '');

  return { bank, accountNum };
}

// OLE2 암호화 엑셀 파일 여부 판별
function isOleEncryptedFile(uint8Arr) {
  if (!uint8Arr || uint8Arr.length < 8) return false;
  const sig = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
  for (let i = 0; i < 8; i++) {
    if (uint8Arr[i] !== sig[i]) return false;
  }
  return true;
}

function openPasswordModal(arrayBuffer) {
  pendingEncryptedBuffer = arrayBuffer;
  const modal = document.getElementById('pw-modal');
  const input = document.getElementById('excel-password-input');
  const errEl = document.getElementById('pw-modal-error');
  if (errEl) errEl.textContent = '';
  if (input) input.value = '';
  if (modal) {
    modal.style.display = 'flex';
    setTimeout(() => input && input.focus(), 50);
  }
}

function closePasswordModal() {
  pendingEncryptedBuffer = null;
  const modal = document.getElementById('pw-modal');
  if (modal) modal.style.display = 'none';
}

async function submitExcelPassword(onSuccessCallback) {
  const input = document.getElementById('excel-password-input');
  const errEl = document.getElementById('pw-modal-error');
  const password = input ? input.value : '';

  if (!password) {
    if (errEl) errEl.textContent = '비밀번호를 입력해 주세요.';
    return;
  }
  if (!pendingEncryptedBuffer) {
    closePasswordModal();
    return;
  }

  try {
    const workbook = await XlsxPopulate.fromDataAsync(pendingEncryptedBuffer, { password });
    const sheet = workbook.sheet(0);
    const usedRange = sheet.usedRange();
    const rows = usedRange ? usedRange.value() : [];

    closePasswordModal();
    parseMasterWorkbookRows(rows, onSuccessCallback);
  } catch (err) {
    console.error(err);
    if (errEl) errEl.textContent = '비밀번호가 올바르지 않거나 파일을 열 수 없습니다.';
  }
}

// 마스터 엑셀 행 파싱 및 메모리 적재
function parseMasterWorkbookRows(rows, onSuccessCallback) {
  if (!Array.isArray(rows) || rows.length === 0) {
    alert('마스터 파일에 읽을 수 있는 데이터가 없습니다.');
    return;
  }

  let headerRowIdx = rows.findIndex(r =>
    Array.isArray(r) &&
    r.some(c => ['성명', '출장자', '이름'].includes(String(c || '').trim())) &&
    r.some(c => ['계좌번호', '은행', '은행코드'].includes(String(c || '').trim()))
  );

  if (headerRowIdx === -1) headerRowIdx = 0;

  const headers = rows[headerRowIdx].map(h => String(h || '').trim());
  const idxName = headers.findIndex(h => ['성명', '출장자', '이름'].includes(h));
  const idxId = headers.findIndex(h => ['식별번호', '사번', '직원번호'].includes(h));
  const idxBank = headers.findIndex(h => ['은행', '은행코드', '은행명'].includes(h));
  const idxAcct = headers.findIndex(h => ['계좌번호', '계좌'].includes(h));

  if (idxName === -1 || idxAcct === -1) {
    alert('마스터 엑셀에서 성명 또는 계좌번호 열을 찾지 못했습니다.');
    return;
  }

  const parsedRecords = [];
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    if (!Array.isArray(r)) continue;

    const name = String(r[idxName] || '').trim();
    if (!name) continue;

    const empId = idxId !== -1 ? String(r[idxId] || '').trim() : '';
    const bank = idxBank !== -1 ? normalizeBankCode(r[idxBank]) : '';
    const accountNum = String(r[idxAcct] || '').replace(/[^0-9]/g, '');

    parsedRecords.push({ name, empId, bank, accountNum });
  }

  uploadedMasterRecords = parsedRecords;
  rebuildMasterIndexes();

  const statusBadge = document.getElementById('master-status');
  if (statusBadge) {
    statusBadge.style.display = 'inline-block';
    statusBadge.textContent = `✅ 마스터 ${uploadedMasterRecords.length}명 로드됨`;
  }

  if (typeof onSuccessCallback === 'function') {
    onSuccessCallback();
  }
}

// 기존 업로드된 마스터 목록 + 현재 화면에서 새로 입력/수정한 인원 병합 후 엑셀 다운로드
function downloadMasterTemplate(currentAggregatedList) {
  try {
    // 1. 기존 마스터 파일의 전체 인원을 순서대로 복사하여 기준 목록 구성
    const mergedList = uploadedMasterRecords.map(rec => ({
      name: rec.name,
      empId: rec.empId || '',
      bank: rec.bank || '',
      accountNum: rec.accountNum || ''
    }));

    // 2. 현재 화면의 정산 대상자 목록을 순회하며 신규 인원 추가 및 수정 사항 반영
    const screenList = Array.isArray(currentAggregatedList) ? currentAggregatedList : [];
    let addedCount = 0;
    let updatedCount = 0;

    screenList.forEach(p => {
      const currentInfo = getPersonAccount(p);
      const bankVal = currentInfo.bank || '';
      const acctVal = (currentInfo.accountNum || '').replace(/[^0-9]/g, '');

      // 식별번호(1순위) 또는 성명(2순위)으로 기존 마스터 인원 탐색
      let existing = null;
      if (p.empId) {
        existing = mergedList.find(m => m.empId && m.empId === p.empId);
      }
      if (!existing && p.name) {
        existing = mergedList.find(m => m.name === p.name && (!m.empId || !p.empId || m.empId === p.empId));
      }

      if (existing) {
        let changed = false;
        if (p.empId && !existing.empId) {
          existing.empId = p.empId;
          changed = true;
        }
        if (bankVal && existing.bank !== bankVal) {
          existing.bank = bankVal;
          changed = true;
        }
        if (acctVal && existing.accountNum !== acctVal) {
          existing.accountNum = acctVal;
          changed = true;
        }
        if (changed) updatedCount++;
      } else {
        // 마스터에 없던 신규 직원 추가
        mergedList.push({
          name: p.name,
          empId: p.empId || '',
          bank: bankVal,
          accountNum: acctVal
        });
        addedCount++;
      }
    });

    if (mergedList.length === 0) {
      alert('다운로드할 직원 계좌 데이터가 없습니다.');
      return;
    }

    // 메모리상의 마스터 목록도 최신 병합 상태로 동기화
    uploadedMasterRecords = mergedList.map(item => ({ ...item }));
    rebuildMasterIndexes();

    const statusBadge = document.getElementById('master-status');
    if (statusBadge && uploadedMasterRecords.length > 0) {
      statusBadge.style.display = 'inline-block';
      statusBadge.textContent = `✅ 마스터 ${uploadedMasterRecords.length}명 통합됨 (신규 +${addedCount}명)`;
    }

    // 3. 엑셀 워크북 생성 (시트1: 계좌마스터, 시트2: 은행코드목록)
    const aoa = [['성명', '식별번호', '은행', '계좌번호']];
    mergedList.forEach(item => {
      aoa.push([item.name, item.empId, item.bank, item.accountNum]);
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(aoa);

    ws['!cols'] = [
      { wch: 14 },
      { wch: 16 },
      { wch: 22 },
      { wch: 24 }
    ];

    const lastRow = aoa.length;
    for (let r = 2; r <= lastRow; r++) {
      if (ws[`B${r}`]) ws[`B${r}`].z = '@';
      if (ws[`D${r}`]) ws[`D${r}`].z = '@';
    }

    // 은행 드롭다운 참조용 보조 시트 생성 (255자 제한 회피)
    const bankAoa = EHOJO_BANK_CODES.map(code => [code]);
    const wsBanks = XLSX.utils.aoa_to_sheet(bankAoa);
    wsBanks['!cols'] = [{ wch: 24 }];

    ws['!dataValidation'] = [
      { sqref: `C2:C${Math.max(lastRow, 50)}`, type: 'list', formula1: `=은행코드목록!$A$1:$A$${EHOJO_BANK_CODES.length}` }
    ];

    XLSX.utils.book_append_sheet(wb, ws, '계좌마스터');
    XLSX.utils.book_append_sheet(wb, wsBanks, '은행코드목록');

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

    const todayStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
    triggerBlobDownload(blob, `직원계좌_마스터_${todayStr}.xlsx`);
  } catch (err) {
    console.error(err);
    alert('계좌 마스터 엑셀 생성 중 오류가 발생했습니다: ' + err.message);
  }
}

// ============================================================
// 공통 날짜·금액·복사·다운로드 유틸리티
// ============================================================
function formatExcelDateTime(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    const yyyy = val.getFullYear();
    const mm = String(val.getMonth() + 1).padStart(2, '0');
    const dd = String(val.getDate()).padStart(2, '0');
    const hh = String(val.getHours()).padStart(2, '0');
    const mi = String(val.getMinutes()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd} ${hh}:${mi}`;
  }
  if (typeof val === 'number') {
    const parsed = XLSX.SSF.parse_date_code(val);
    if (parsed) {
      const yyyy = parsed.y;
      const mm = String(parsed.m).padStart(2, '0');
      const dd = String(parsed.d).padStart(2, '0');
      const hh = String(parsed.H || 0).padStart(2, '0');
      const mi = String(parsed.M || 0).padStart(2, '0');
      return `${yyyy}-${mm}-${dd} ${hh}:${mi}`;
    }
  }
  return String(val).trim().replace(/\./g, '-').replace(/\//g, '-');
}

function getLastDayOfMonth(year, month) {
  return new Date(Number(year), Number(month), 0).getDate();
}

function numberToKoreanStrict(num) {
  const n = Math.floor(Math.abs(Number(num) || 0));
  if (n === 0) return '영';

  const digits = ['', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'];
  const smallUnits = ['', '십', '백', '천'];
  const bigUnits = ['', '만', '억', '조'];

  const str = String(n);
  const groups = [];
  for (let i = str.length; i > 0; i -= 4) {
    groups.unshift(str.slice(Math.max(0, i - 4), i));
  }

  let result = '';
  groups.forEach((group, gIdx) => {
    const bigUnitIdx = groups.length - 1 - gIdx;
    let groupText = '';
    for (let i = 0; i < group.length; i++) {
      const d = Number(group[i]);
      if (d === 0) continue;
      const unitIdx = group.length - 1 - i;
      const digitText = (d === 1 && unitIdx > 0) ? '' : digits[d];
      groupText += digitText + smallUnits[unitIdx];
    }
    if (groupText) {
      result += groupText + bigUnits[bigUnitIdx];
    }
  });

  return result;
}

function copyElementText(elementId, btnEl) {
  const el = document.getElementById(elementId);
  if (!el) return;
  navigator.clipboard.writeText(el.value).then(() => {
    if (btnEl) {
      const orig = btnEl.textContent;
      btnEl.textContent = '✅ 복사됨';
      setTimeout(() => { btnEl.textContent = orig; }, 1500);
    }
  });
}

function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
