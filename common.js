// CustForm_2.0 표준 은행코드 목록 (77개)
const EHOJO_BANK_CODES = [
  '001:한국은행', '002:산업은행', '003:기업은행', '004:국민은행', '007:수협은행',
  '008:수출입은행', '011:농협은행', '012:지역 농축협', '020:우리은행', '023:SC제일은행',
  '027:한국씨티은행', '031:iM뱅크(구)대구은행', '032:부산은행', '034:광주은행', '035:제주은행',
  '037:전북은행', '039:경남은행', '045:새마을금고중앙회', '048:신협', '050:상호저축은행',
  '051:기타 외국계은행(중국 교통은행 등)', '052:모간스탠리은행', '054:HSBC은행', '055:도이치은행',
  '057:제이피모간체이스은행', '058:미즈호은행', '059:미쓰비시도쿄UFJ은행', '060:BOA은행',
  '061:비엔피파리바은행', '062:중국공상은행', '063:중국은행', '064:산림조합중앙회',
  '065:대화은행', '067:중국건설은행', '071:우체국', '076:신용보증기금', '077:기술보증기금',
  '081:KEB하나은행', '088:신한은행', '089:케이뱅크', '090:카카오뱅크', '092:토스뱅크',
  '093:한국주택금융공사', '094:서울보증보험', '209:유안타증권', '218:KB증권', '221:상상인증권',
  '223:리딩투자증권', '224:BNK투자증권', '225:IBK투자증권', '226:KB증권', '227:KTB투자증권',
  '238:미래에셋증권', '240:삼성증권', '243:한국투자증권', '247:NH투자증권', '261:교보증권',
  '262:하이투자증권', '263:현대차투자증권', '264:키움증권', '265:이베스트투자증권', '266:SK증권',
  '267:대신증권', '268:메리츠종합금융증권', '269:한화투자증권', '270:하나금융투자', '271:토스증권',
  '278:신한금융투자', '279:DB금융투자', '280:유진투자증권', '287:메리츠종합금융증권',
  '288:카카오페이증권', '289:NH투자증권', '290:부국증권', '291:신영증권', '292:케이프투자증권',
  '294:우리투자증권'
];

// 메모리 전용 계좌 저장소 (브라우저 저장소 미사용)
let memoryAccountById = new Map();
let memoryAccountByName = new Map();
let sessionAccountEdits = new Map();
let pendingEncryptedBuffer = null;

function normalizeBankCode(rawBank) {
  const clean = String(rawBank || '').trim();
  if (!clean) return '';
  if (EHOJO_BANK_CODES.includes(clean)) return clean;

  const byPrefix = EHOJO_BANK_CODES.find(item => item.startsWith(clean + ':'));
  if (byPrefix) return byPrefix;

  const keyword = clean.replace(/은행$/, '');
  const byName = EHOJO_BANK_CODES.find(item => item.split(':')[1].includes(keyword));
  return byName || '';
}

function getPersonAccount(person) {
  if (sessionAccountEdits.has(person.personKey)) {
    return sessionAccountEdits.get(person.personKey);
  }
  if (person.empId && memoryAccountById.has(person.empId)) {
    return memoryAccountById.get(person.empId);
  }
  if (person.name && memoryAccountByName.has(person.name)) {
    return memoryAccountByName.get(person.name);
  }
  return { bank: '', accountNum: '' };
}

function isOleEncryptedFile(uint8Arr) {
  if (!uint8Arr || uint8Arr.length < 8) return false;
  return uint8Arr[0] === 0xD0 && uint8Arr[1] === 0xCF &&
         uint8Arr[2] === 0x11 && uint8Arr[3] === 0xE0;
}

function parseMasterWorkbookRows(rows, onCompleteCallback) {
  const headerIdx = rows.findIndex(r =>
    Array.isArray(r) &&
    r.some(c => ['출장자명', '성명', '이름', '출장자'].includes(String(c).trim())) &&
    r.some(c => ['계좌번호', '계좌'].includes(String(c).trim()))
  );

  if (headerIdx === -1) {
    alert('계좌 마스터 양식을 인식하지 못했습니다. [출장자명, 식별번호, 은행, 계좌번호] 열이 포함되어 있는지 확인해 주세요.');
    return;
  }

  const headers = rows[headerIdx].map(h => String(h).trim());
  const idxName = headers.findIndex(h => ['출장자명', '성명', '이름', '출장자'].includes(h));
  const idxId = headers.findIndex(h => ['식별번호', '사번'].includes(h));
  const idxBank = headers.findIndex(h => ['은행', '은행명', '은행코드'].includes(h));
  const idxAcct = headers.findIndex(h => ['계좌번호', '계좌'].includes(h));

  memoryAccountById.clear();
  memoryAccountByName.clear();
  sessionAccountEdits.clear();

  let loadedCount = 0;
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const name = String(r[idxName] || '').trim();
    const empId = idxId !== -1 ? String(r[idxId] || '').trim() : '';
    const bank = idxBank !== -1 ? normalizeBankCode(r[idxBank]) : '';
    const accountNum = String(r[idxAcct] || '').replace(/[^0-9]/g, '');

    if (!name && !empId) continue;
    if (!bank && !accountNum) continue;

    const record = { bank, accountNum };
    if (empId) memoryAccountById.set(empId, record);
    if (name) memoryAccountByName.set(name, record);
    loadedCount++;
  }

  const statusEl = document.getElementById('master-status');
  if (statusEl) {
    statusEl.textContent = `✅ 마스터 ${loadedCount}명 로드 완료 (메모리 전용)`;
    statusEl.style.display = 'inline-block';
  }

  if (typeof onCompleteCallback === 'function') {
    onCompleteCallback();
  }
}

function openPasswordModal(arrayBuffer) {
  pendingEncryptedBuffer = arrayBuffer;
  document.getElementById('excel-password-input').value = '';
  document.getElementById('pw-modal-error').textContent = '';
  document.getElementById('pw-modal').classList.add('show');
  setTimeout(() => document.getElementById('excel-password-input').focus(), 50);
}

function closePasswordModal() {
  pendingEncryptedBuffer = null;
  document.getElementById('excel-password-input').value = '';
  document.getElementById('pw-modal').classList.remove('show');
}

async function submitExcelPassword(onCompleteCallback) {
  const pw = document.getElementById('excel-password-input').value;
  const errEl = document.getElementById('pw-modal-error');
  if (!pw) {
    errEl.textContent = '비밀번호를 입력해 주세요.';
    return;
  }
  if (!pendingEncryptedBuffer) return;

  try {
    if (typeof XlsxPopulate === 'undefined') {
      errEl.textContent = '복호화 모듈을 불러오지 못했습니다. 인터넷 연결을 확인해 주세요.';
      return;
    }
    const workbook = await XlsxPopulate.fromDataAsync(pendingEncryptedBuffer, { password: pw });
    const sheet = workbook.sheet(0);
    const usedRange = sheet.usedRange();
    const rows = usedRange ? usedRange.value() : [];

    closePasswordModal();
    parseMasterWorkbookRows(rows, onCompleteCallback);
  } catch (err) {
    console.error(err);
    errEl.textContent = '비밀번호가 일치하지 않거나 지원하지 않는 암호화 방식입니다.';
    document.getElementById('excel-password-input').select();
  }
}

function numberToKoreanStrict(num) {
  if (!num || num === 0) return '영';
  const digits = ['', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'];
  const smallUnits = ['', '십', '백', '천'];
  const bigUnits = ['', '만', '억', '조'];

  let str = String(Math.floor(num));
  let result = '';
  let bigUnitIdx = 0;

  while (str.length > 0) {
    const chunk = str.slice(-4);
    str = str.slice(0, -4);

    let chunkKor = '';
    for (let i = 0; i < chunk.length; i++) {
      const digit = Number(chunk[chunk.length - 1 - i]);
      if (digit > 0) {
        chunkKor = digits[digit] + smallUnits[i] + chunkKor;
      }
    }

    if (chunkKor !== '') {
      result = chunkKor + bigUnits[bigUnitIdx] + result;
    }
    bigUnitIdx++;
  }
  return result;
}

function getLastDayOfMonth(year, month) {
  return new Date(Number(year), Number(month), 0).getDate();
}

function formatExcelDateTime(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val)) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    const hh = String(val.getHours()).padStart(2, '0');
    const mm = String(val.getMinutes()).padStart(2, '0');
    return `${y}-${m}-${d} ${hh}:${mm}`;
  }
  return String(val).trim();
}

function copyElementText(elementId, btnEl) {
  const textarea = document.getElementById(elementId);
  if (!textarea || !textarea.value) return;
  navigator.clipboard.writeText(textarea.value).then(() => {
    const origText = btnEl.textContent;
    btnEl.textContent = '✅ 복사 완료!';
    setTimeout(() => { btnEl.textContent = origText; }, 1600);
  }).catch(() => {
    textarea.select();
    document.execCommand('copy');
  });
}

function triggerBlobDownload(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.style.display = 'none';
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 200);
}

function downloadMasterTemplate(currentList) {
  const headers = ['출장자명', '식별번호', '은행', '계좌번호'];
  const aoa = [headers];

  if (currentList && currentList.length > 0) {
    currentList.forEach(p => {
      const acct = getPersonAccount(p);
      aoa.push([p.name, p.empId, acct.bank || '', acct.accountNum || '']);
    });
  } else {
    aoa.push(
      ['홍길동', 'A1234567', '011:농협은행', '3021234567890'],
      ['김영희', 'B7654321', '004:국민은행', '12345601123456']
    );
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);

  const lastRow = Math.max(20, aoa.length + 10);
  for (let r = 2; r <= lastRow; r++) {
    if (ws[`D${r}`]) ws[`D${r}`].z = '@';
  }

  const bankSheetData = [['은행코드'], ...EHOJO_BANK_CODES.map(b => [b])];
  const wsBank = XLSX.utils.aoa_to_sheet(bankSheetData);

  ws['!dataValidation'] = [
    {
      sqref: `C2:C${lastRow}`,
      type: 'list',
      formula1: `은행코드_참고!$A$2:$A$${EHOJO_BANK_CODES.length + 1}`
    }
  ];

  XLSX.utils.book_append_sheet(wb, ws, '직원계좌마스터');
  XLSX.utils.book_append_sheet(wb, wsBank, '은행코드_참고');

  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  triggerBlobDownload(blob, '직원계좌_마스터양식.xlsx');
}
