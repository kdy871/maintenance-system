/**
 * ONE PLANT 예방점검 - 보일러전기 EP SMPS 전용 사진인식 통합 모듈
 * - 보일러전기(주간) 시트 선택 시에만 노출되는 [EP 사진인식] 전용 워크플로우
 * - 1280px 압축 + 7장 배치 Gemini 추출(gemini-3.6-flash / 3.8-flash) + 실패 시 클릭 재시도
 * - 병렬 모듈 자동 계산(전압/온도/T-lim 최댓값, 전류 합산, 소수점 버림), 고정값 프리셋,
 *   전주 스파크 자동 로드, 외부 PNL 상태 시트(#3(3)) 자동 연동
 * - 추출·검토 후 [보일러전기(주간)] 시트의 5개 전기집진기 블록(총 446항목)에 1:1 원클릭 바로 저장
 */
(function (global) {
  'use strict';

  const TARGET_WIDTH = 1280;
  const JPEG_QUALITY = 0.75;
  const BATCH_SIZE = 7;

  const PANELS_3 = ['A11', 'A12', 'A21', 'A22', 'A31', 'A32', 'B11', 'B12', 'B21', 'B22', 'B31', 'B32'];
  const PANELS_4 = ['A11', 'A12', 'A21', 'A22', 'A31', 'A32', 'B11', 'B12', 'B21', 'B22', 'B31', 'B32'];

  // 구글 시트 데이터 유효성 검사(~ 기호)와 100% 일치하는 냉각수 레벨 프리셋/옵션
  const COOLANT_3_PRESET = {
    A11: '50% ~ 25%',
    A12: '~75%',
    A21: '75% ~ 50%',
    A22: '75% ~ 50%',
    A31: '75% ~ 50%',
    A32: '75% ~ 50%',
    B21: '~75%',
    B22: '50% ~ 25%',
    B31: '75% ~ 50%',
    B32: '75% ~ 50%'
  };

  const COOLANT_OPTIONS = ['선택', '~75%', '75% ~ 50%', '50% ~ 25%', '25% ~'];
  const OIL_LEAK_OPTIONS = ['선택', '양호', '불량', 'N/A'];
  const PNL_MOD_OPTIONS = ['선택', '양호', '불량', '공백'];

  const PAGE_TABS = [
    { key: '#3(1)', label: '#3(1)', blockHint: '#3 전기집진기(1)' },
    { key: '#3(2)', label: '#3(2)', blockHint: '#3 전기집진기(2)' },
    { key: '#3(3)', label: '#3(3)', blockHint: '#3 전기집진기(3)' },
    { key: '#4(1)', label: '#4(1)', blockHint: '#4 전기집진기(1)' },
    { key: '#4(2)', label: '#4(2)', blockHint: '#4 전기집진기(2)' }
  ];

  const state = {
    isOpen: false,
    stage: 1, // 1: 사진 업로드/추출, 2: 5탭 검수/시트 저장
    rawFilesQueue: [],
    compressedQueue: [],
    compressCursor: 0,
    extractCursor: 0,
    failedPhase: null, // 'compress' | 'extract' | null
    isProcessing: false,
    isSaving: false,
    bundleLoaded: false,
    pnlStatusOk: false,
    pnlStatusNote: '',
    lastModelUsed: '',
    currentPage: '#3(1)',
    overwriteExisting: true,
    prevSpark3: {},
    pagesData: {
      '#3(1)': [],
      '#3(2)': [],
      '#3(3)': [],
      '#4(1)': [],
      '#4(2)': []
    },
    progressSub: '사진을 선택하면 자동으로 1280px 압축 후 EP 전용 AI 추출을 진행합니다.',
    progressPct: 0,
    progressError: ''
  };

  function getHostBridge() {
    return global.__ONEPLANT_PI_BRIDGE__ || null;
  }

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function floorInt(val) {
    const n = Number(val);
    return Number.isFinite(n) ? Math.floor(n) : null;
  }

  function floor1(val) {
    const n = Number(val);
    return Number.isFinite(n) ? (Math.floor(n * 10) / 10).toFixed(1) : null;
  }

  function toNumArray(val) {
    if (val === null || val === undefined || val === '') return [];
    const arr = Array.isArray(val) ? val : [val];
    const out = [];
    arr.forEach((v) => {
      if (v === null || v === undefined || v === '') return;
      if (typeof v === 'number') {
        if (Number.isFinite(v)) out.push(v);
        return;
      }
      const s = String(v).trim();
      if (!s) return;
      // "38/41" 같은 복수 온도 표기도 모두 숫자로 분해
      const parts = s.split(/[\/,\s]+/);
      parts.forEach((p) => {
        const cleaned = p.replace(/[^0-9.\-]/g, '');
        if (!cleaned) return;
        const n = Number(cleaned);
        if (Number.isFinite(n)) out.push(n);
      });
    });
    return out;
  }

  function maxNum(arr) {
    const nums = toNumArray(arr);
    return nums.length ? Math.max.apply(null, nums) : null;
  }

  function sumNum(arr) {
    const nums = toNumArray(arr);
    return nums.length ? nums.reduce((a, b) => a + b, 0) : null;
  }

  // A11 / 11A / A11(11A) 모두 A11 로 통일
  function normalizePanelCode(rawPanel) {
    const s = String(rawPanel || '').trim().toUpperCase().replace(/\s+/g, '');
    const m1 = s.match(/([AB]\d{2})/);
    if (m1) return m1[1];
    const m2 = s.match(/(\d{2})([AB])/);
    if (m2) return m2[2] + m2[1];
    return s;
  }

  // A11 -> 11A (시트 #3 전기집진기(3) 표기 확인용)
  function toDigitFirstPanel(code) {
    const p = normalizePanelCode(code);
    const m = p.match(/^([AB])(\d{2})$/);
    return m ? (m[2] + m[1]) : p;
  }

  function getBoilerEpSheetItemsByBlock() {
    const bridge = getHostBridge();
    const sheetData = bridge ? bridge.getSheetData() : null;
    const byTab = { '#3(1)': [], '#3(2)': [], '#3(3)': [], '#4(1)': [], '#4(2)': [] };
    if (!sheetData || !Array.isArray(sheetData.blocks) || !Array.isArray(sheetData.items)) return byTab;

    const blockMap = {};
    sheetData.blocks.forEach((b) => {
      const t = String(b.title || '').replace(/\s+/g, '');
      if (t.indexOf('#3전기집진기(1)') !== -1) blockMap[b.id] = '#3(1)';
      else if (t.indexOf('#3전기집진기(2)') !== -1) blockMap[b.id] = '#3(2)';
      else if (t.indexOf('#3전기집진기(3)') !== -1) blockMap[b.id] = '#3(3)';
      else if (t.indexOf('#4전기집진기(1)') !== -1) blockMap[b.id] = '#4(1)';
      else if (t.indexOf('#4전기집진기(2)') !== -1) blockMap[b.id] = '#4(2)';
    });

    sheetData.items.forEach((it) => {
      const tab = blockMap[it.blockId];
      if (tab) byTab[tab].push(it);
    });
    return byTab;
  }

  // 시트 행 -> 내부 식별 키(matchKey) 계산 (446개 전 항목 1:1 정밀 매핑)
  function computeSheetItemMatchKey(tabKey, item) {
    const meta = Array.isArray(item.meta) ? item.meta : [];
    const equip = String(meta[1] || item.label || '').trim();
    const check = String(meta[2] || item.label || '').trim();
    const normCheck = check.replace(/\s+/g, '').toLowerCase();
    const normEquip = equip.replace(/\s+/g, '').toLowerCase();

    if (tabKey === '#3(1)' || tabKey === '#4(1)') {
      if (normEquip.indexOf('dust') !== -1 || normCheck.indexOf('dust') !== -1 || normCheck.indexOf('먼지') !== -1) {
        return tabKey === '#3(1)' ? '3_dust' : '4_dust';
      }
      const panel = normalizePanelCode(equip);
      if (!/^[AB]\d{2}$/.test(panel)) return '';
      const prefix = (tabKey === '#3(1)' ? '3_' : '4_') + panel + '_';
      if (normCheck.indexOf('1차전압') !== -1) return prefix + 'pri_v';
      if (normCheck.indexOf('1차전류') !== -1) return prefix + 'pri_a';
      if (normCheck.indexOf('2차전압') !== -1) return prefix + 'sec_kv';
      if (normCheck.indexOf('2차전류') !== -1) return prefix + 'sec_ma';
      if (normCheck.indexOf('냉각수') !== -1) return prefix + 'coolant';
      if (normCheck.indexOf('절연유') !== -1) return prefix + 'oil';
      if (normCheck.indexOf('hvmodule') !== -1 || normCheck.indexOf('hv온도') !== -1 || normCheck.indexOf('tankt') !== -1) return prefix + 'hv_temp';
      if (normCheck.indexOf('drivermodule') !== -1 || normCheck.indexOf('driv온도') !== -1 || normCheck.indexOf('igbtt') !== -1) return prefix + 'driv_temp';
      if (normCheck.indexOf('t-lim') !== -1 || normCheck.indexOf('tlim') !== -1) return prefix + 't_lim';
      if (normCheck.indexOf('스파크') !== -1 && normCheck.indexOf('전주') !== -1) return prefix + 'spark_prev';
      if (normCheck.indexOf('스파크') !== -1 && normCheck.indexOf('금주') !== -1) return prefix + 'spark_curr';
      if (normCheck.indexOf('spm') !== -1 || normCheck.indexOf('분당스파크') !== -1) return prefix + 'spm';
      return '';
    }

    if (tabKey === '#3(2)' || tabKey === '#4(2)') {
      const unitPfx = tabKey === '#3(2)' ? '3_' : '4_';
      const mtrMatch = equip.toUpperCase().match(/\b(\d{2}[AB])\b/);
      if (mtrMatch) {
        if (normEquip.indexOf('de') !== -1) return unitPfx + 'DE_' + mtrMatch[1];
        if (normEquip.indexOf('ce') !== -1) return unitPfx + 'CE_' + mtrMatch[1];
        if (normEquip.indexOf('gas') !== -1 || normEquip.indexOf('gds') !== -1) return unitPfx + 'GDS_' + mtrMatch[1];
        if (normEquip.indexOf('meep') !== -1) return unitPfx + 'MEEP_' + mtrMatch[1];
      }
      if (/purge\s+[ab]ir\s+blower/i.test(equip)) {
        if (/-\s*b\b|\bb$/i.test(equip)) return unitPfx + 'PAB_B';
        return unitPfx + 'PAB_A';
      }
      if (normEquip.indexOf('하전실') !== -1 || normCheck.indexOf('tt-26') !== -1 || normCheck.indexOf('tt-27') !== -1) {
        if (normEquip.indexOf('bside') !== -1 || normCheck.indexOf('tt-27') !== -1) return unitPfx + 'CHAMBER_B';
        return unitPfx + 'CHAMBER_A';
      }
      return '';
    }

    if (tabKey === '#3(3)') {
      const pnlMatch = equip.toUpperCase().match(/(\d{2}[AB]|[AB]\d{2})/);
      const modMatch = equip.match(/#\s*(\d+)/);
      if (pnlMatch && modMatch) {
        const panel = normalizePanelCode(pnlMatch[1]);
        const kind = normEquip.indexOf('hv') !== -1 ? 'hv' : 'driver';
        return '3_PNL_' + panel + '_' + kind + '_' + modMatch[1];
      }
      return '';
    }

    return '';
  }

  function buildSheetMatchIndex() {
    const byTab = getBoilerEpSheetItemsByBlock();
    const index = {};
    Object.keys(byTab).forEach((tabKey) => {
      byTab[tabKey].forEach((item) => {
        const mk = computeSheetItemMatchKey(tabKey, item);
        if (mk && !index[mk]) {
          index[mk] = item;
        }
      });
    });
    return { byTab, index };
  }

  function readLocalPrevSparkFromSheet() {
    const out = {};
    const bridge = getHostBridge();
    const sheetData = bridge ? bridge.getSheetData() : null;
    if (!sheetData || !Array.isArray(sheetData.blocks) || !Array.isArray(sheetData.items)) return out;

    const blk31 = sheetData.blocks.find((b) => String(b.title || '').replace(/\s+/g, '').indexOf('#3전기집진기(1)') !== -1);
    if (!blk31) return out;

    const prevDateObj = Array.isArray(blk31.dates) && blk31.dates.length > 1 ? blk31.dates[1] : null;
    sheetData.items.forEach((it) => {
      if (it.blockId !== blk31.id) return;
      const meta = Array.isArray(it.meta) ? it.meta : [];
      const equip = String(meta[1] || it.label || '').trim();
      const check = String(meta[2] || it.label || '').trim();
      if (check.indexOf('스파크') === -1) return;
      const panel = normalizePanelCode(equip);
      if (!/^[AB]\d{2}$/.test(panel)) return;

      if (check.indexOf('금주') !== -1 && prevDateObj && it.valuesByDate && it.valuesByDate[prevDateObj.label]) {
        const pv = String(it.valuesByDate[prevDateObj.label].value || '').trim();
        if (pv !== '') out[panel] = pv;
      } else if (check.indexOf('전주') !== -1 && out[panel] === undefined) {
        const cv = String(it.currentValue || '').trim();
        if (cv !== '') out[panel] = cv;
      }
    });
    return out;
  }

  function buildDefaultPages(bundle) {
    const { byTab, index: sheetIndex } = buildSheetMatchIndex();
    const localPrev = readLocalPrevSparkFromSheet();
    const mergedPrev = Object.assign({}, localPrev, (bundle && bundle.prevSpark3) || {});
    state.prevSpark3 = mergedPrev;

    // #3(1)
    const p31 = [];
    p31.push({ matchKey: '3_dust', label: '3호기 TMS Dust (먼지배출농도)', value: '-', locked: false, edited: false, extracted: false });
    PANELS_3.forEach((p) => {
      p31.push({ matchKey: `3_${p}_pri_v`, label: `${p} 1차전압(V)`, value: '-', locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_pri_a`, label: `${p} 1차전류(A)`, value: '-', locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_sec_kv`, label: `${p} 2차전압(kV)`, value: '-', locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_sec_ma`, label: `${p} 2차전류(mA)`, value: '-', locked: false, edited: false, extracted: false });
      const sheetCool = sheetIndex[`3_${p}_coolant`] && String(sheetIndex[`3_${p}_coolant`].currentValue || '').trim();
      const coolDef = COOLANT_3_PRESET[p] || (COOLANT_OPTIONS.includes(sheetCool) ? sheetCool : '선택');
      p31.push({ matchKey: `3_${p}_coolant`, label: `${p} 냉각수 레벨`, value: coolDef, locked: false, edited: false, extracted: false, selectType: 'coolant' });
      p31.push({ matchKey: `3_${p}_oil`, label: `${p} 절연유 누유 상태`, value: '양호', locked: false, edited: false, extracted: false, selectType: 'oil' });
      p31.push({ matchKey: `3_${p}_hv_temp`, label: `${p} HV온도`, value: '-', locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_driv_temp`, label: `${p} Driv온도`, value: '-', locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_t_lim`, label: `${p} T-lim`, value: '-', locked: false, edited: false, extracted: false });
      const prevVal = mergedPrev[p] != null && String(mergedPrev[p]).trim() !== '' ? String(mergedPrev[p]).trim() : '0';
      p31.push({ matchKey: `3_${p}_spark_prev`, label: `${p} 전주 스파크`, value: prevVal, locked: false, edited: false, extracted: false });
      p31.push({ matchKey: `3_${p}_spark_curr`, label: `${p} 금주 스파크`, value: '-', locked: false, edited: false, extracted: false });
    });

    // #3(2)
    const p32 = [];
    const buildUnit2Rows = (unitNum, deVal, meepVal) => {
      const list = [];
      const u = String(unitNum);
      ['11A', '12A', '13A', '14A', '21A', '22A', '23A', '24A', '31A', '32A', '33A', '34A'].forEach((id) => {
        list.push({ matchKey: `${u}_DE_${id}`, label: `DE ${id}`, value: deVal, locked: false, edited: false, extracted: false });
      });
      [41, 42, 43, 44].forEach((n) => list.push({ matchKey: `${u}_CE_${n}A`, label: `CE ${n}A`, value: 'N/A', locked: false, edited: false, extracted: false }));
      [51, 52, 53, 54].forEach((n) => list.push({ matchKey: `${u}_GDS_${n}A`, label: `GDS ${n}A`, value: 'N/A', locked: false, edited: false, extracted: false }));
      ['61A', '62A', '63A', '64A'].forEach((id) => {
        list.push({ matchKey: `${u}_MEEP_${id}`, label: `MEEP ${id}`, value: meepVal, locked: false, edited: false, extracted: false });
      });
      list.push({ matchKey: `${u}_PAB_A`, label: 'PAB A', value: 'N/A', locked: false, edited: false, extracted: false });
      list.push({ matchKey: `${u}_CHAMBER_A`, label: 'A 하전실 온도 (TT-26)', value: '-', locked: false, edited: false, extracted: false });

      ['11B', '12B', '13B', '14B', '21B', '22B', '23B', '24B', '31B', '32B', '33B', '34B'].forEach((id) => {
        list.push({ matchKey: `${u}_DE_${id}`, label: `DE ${id}`, value: deVal, locked: false, edited: false, extracted: false });
      });
      [41, 42, 43, 44].forEach((n) => list.push({ matchKey: `${u}_CE_${n}B`, label: `CE ${n}B`, value: 'N/A', locked: false, edited: false, extracted: false }));
      [51, 52, 53, 54].forEach((n) => list.push({ matchKey: `${u}_GDS_${n}B`, label: `GDS ${n}B`, value: 'N/A', locked: false, edited: false, extracted: false }));
      ['61B', '62B', '63B', '64B'].forEach((id) => {
        list.push({ matchKey: `${u}_MEEP_${id}`, label: `MEEP ${id}`, value: meepVal, locked: false, edited: false, extracted: false });
      });
      list.push({ matchKey: `${u}_PAB_B`, label: 'PAB B', value: 'N/A', locked: false, edited: false, extracted: false });
      list.push({ matchKey: `${u}_CHAMBER_B`, label: 'B 하전실 온도 (TT-27)', value: '-', locked: false, edited: false, extracted: false });
      return list;
    };
    p32.push.apply(p32, buildUnit2Rows(3, '0.3', '1.1'));

    // #3(3): 실제 시트 112개 항목을 기준으로 구성하고, 외부 PNL 상태 시트 결과를 1:1 자동 덮어쓰기
    const pnlLookup = {};
    if (bundle && Array.isArray(bundle.page3_3)) {
      bundle.page3_3.forEach((entry) => {
        const panel = normalizePanelCode(entry.pnl || entry.device);
        const modMatch = String(entry.modNo || entry.device || '').match(/(\d+)$/);
        const kind = entry.kind || (String(entry.device || '').toLowerCase().indexOf('hv') !== -1 ? 'hv' : 'driver');
        if (panel && modMatch) {
          pnlLookup[`3_PNL_${panel}_${kind}_${modMatch[1]}`] = entry.value || '공백';
        }
      });
    }

    const p33 = [];
    const sheet33Items = byTab['#3(3)'] || [];
    if (sheet33Items.length > 0) {
      sheet33Items.forEach((it) => {
        const mk = computeSheetItemMatchKey('#3(3)', it);
        const meta = Array.isArray(it.meta) ? it.meta : [];
        const dispName = String(meta[1] || it.label || '').trim();
        const fromPnl = mk && pnlLookup[mk] ? pnlLookup[mk] : '';
        const curVal = String(it.currentValue || '').trim();
        // 이전 주 데이터는 절대 자동 계승하지 않음 (이번 주 시트 입력값 또는 PNL 연동값만 사용, 없으면 '선택' 미입력 유지)
        const val = fromPnl
          || (curVal && curVal !== '선택' && PNL_MOD_OPTIONS.includes(curVal) ? curVal : '선택');
        p33.push({
          matchKey: mk,
          label: dispName,
          value: val,
          locked: false,
          edited: false,
          extracted: Boolean(fromPnl),
          selectType: 'pnl'
        });
      });
    } else if (bundle && Array.isArray(bundle.page3_3)) {
      bundle.page3_3.forEach((entry) => {
        const panel = normalizePanelCode(entry.pnl || entry.device);
        const modNo = String(entry.modNo || '').trim();
        const kind = entry.kind || 'driver';
        p33.push({
          matchKey: panel && modNo ? `3_PNL_${panel}_${kind}_${modNo}` : '',
          label: entry.device || `${toDigitFirstPanel(panel)} ${kind === 'hv' ? 'HV' : 'Driver'} Module #${modNo}`,
          value: entry.value || '공백',
          locked: false,
          edited: false,
          extracted: true,
          selectType: 'pnl'
        });
      });
    }

    // #4(1)
    const p41 = [];
    p41.push({ matchKey: '4_dust', label: '4호기 TMS Dust (먼지배출농도)', value: '-', locked: false, edited: false, extracted: false });
    PANELS_4.forEach((p) => {
      p41.push({ matchKey: `4_${p}_pri_v`, label: `${p} 1차전압(V)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_pri_a`, label: `${p} 1차전류(A)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_sec_kv`, label: `${p} 2차전압(kV)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_sec_ma`, label: `${p} 2차전류(mA)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_oil`, label: `${p} 절연유 누유 상태`, value: '양호', locked: false, edited: false, extracted: false, selectType: 'oil' });
      p41.push({ matchKey: `4_${p}_hv_temp`, label: `${p} HV온도 (Tank T)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_driv_temp`, label: `${p} Driv온도 (IGBT T)`, value: '-', locked: false, edited: false, extracted: false });
      p41.push({ matchKey: `4_${p}_spm`, label: `${p} SPM`, value: '-', locked: false, edited: false, extracted: false });
    });

    // #4(2)
    const p42 = buildUnit2Rows(4, '0.5', '0.7');

    state.pagesData = {
      '#3(1)': p31,
      '#3(2)': p32,
      '#3(3)': p33,
      '#4(1)': p41,
      '#4(2)': p42
    };
  }

  function setItemByMatchKey(pageKey, matchKey, newVal) {
    if (newVal === null || newVal === undefined || newVal === '') return;
    const list = state.pagesData[pageKey] || [];
    const found = list.find((it) => it.matchKey === matchKey);
    if (found && !found.locked) {
      found.value = String(newVal);
      found.extracted = true;
    }
  }

  function mergeExtractedData(payload) {
    if (!payload) return;

    (payload.panels || []).forEach((p) => {
      const unit = String(p.unit || '').trim();
      const panel = normalizePanelCode(p.panel);
      if (unit.indexOf('3') !== -1 && PANELS_3.includes(panel)) {
        const v1 = floorInt(maxNum(p.pri_v));
        const a1 = floorInt(sumNum(p.pri_a));
        const v2 = floorInt(maxNum(p.sec_kv));
        const a2 = floorInt(sumNum(p.sec_ma));
        const rawHv = p.hv_temp !== undefined ? p.hv_temp : (p.oil_temp !== undefined ? p.oil_temp : p.temp_oil);
        const rawDr = p.drive_temp !== undefined ? p.drive_temp : (p.driver_temp !== undefined ? p.driver_temp : (p.driv_temp !== undefined ? p.driv_temp : (p.main_temp !== undefined ? p.main_temp : p.temp_main)));
        const rawTl = p.t_lim !== undefined ? p.t_lim : (p.tlim !== undefined ? p.tlim : p.dynamic_t_lim);
        const hv = floorInt(maxNum(rawHv));
        const dr = floorInt(maxNum(rawDr));
        const tl = floorInt(maxNum(rawTl));
        const sp = p.spark_cum != null ? floorInt(maxNum(p.spark_cum)) : null;

        if (v1 !== null) setItemByMatchKey('#3(1)', `3_${panel}_pri_v`, v1);
        if (a1 !== null) setItemByMatchKey('#3(1)', `3_${panel}_pri_a`, a1);
        if (v2 !== null) setItemByMatchKey('#3(1)', `3_${panel}_sec_kv`, v2);
        if (a2 !== null) setItemByMatchKey('#3(1)', `3_${panel}_sec_ma`, a2);
        if (hv !== null) setItemByMatchKey('#3(1)', `3_${panel}_hv_temp`, hv);
        if (dr !== null) setItemByMatchKey('#3(1)', `3_${panel}_driv_temp`, dr);
        if (tl !== null) setItemByMatchKey('#3(1)', `3_${panel}_t_lim`, tl);
        if (sp !== null) setItemByMatchKey('#3(1)', `3_${panel}_spark_curr`, sp);
      } else if (unit.indexOf('4') !== -1 && PANELS_4.includes(panel)) {
        const v1 = floorInt(maxNum(p.pri_v));
        const a1 = floorInt(sumNum(p.pri_a));
        const v2 = floorInt(maxNum(p.sec_kv));
        const a2 = floorInt(sumNum(p.sec_ma));
        const rawHv = p.hv_temp !== undefined ? p.hv_temp : p.tank_temp;
        const rawDr = p.drive_temp !== undefined ? p.drive_temp : (p.driver_temp !== undefined ? p.driver_temp : (p.driv_temp !== undefined ? p.driv_temp : p.igbt_temp));
        const hv = floorInt(maxNum(rawHv));
        const dr = floorInt(maxNum(rawDr));
        const spm = p.spark_spm != null ? floorInt(maxNum(p.spark_spm)) : null;

        if (v1 !== null) setItemByMatchKey('#4(1)', `4_${panel}_pri_v`, v1);
        if (a1 !== null) setItemByMatchKey('#4(1)', `4_${panel}_pri_a`, a1);
        if (v2 !== null) setItemByMatchKey('#4(1)', `4_${panel}_sec_kv`, v2);
        if (a2 !== null) setItemByMatchKey('#4(1)', `4_${panel}_sec_ma`, a2);
        if (hv !== null) setItemByMatchKey('#4(1)', `4_${panel}_hv_temp`, hv);
        if (dr !== null) setItemByMatchKey('#4(1)', `4_${panel}_driv_temp`, dr);
        if (spm !== null) setItemByMatchKey('#4(1)', `4_${panel}_spm`, spm);
      }
    });

    (payload.chamber_dust || []).forEach((c) => {
      const unit = String(c.unit || '').trim();
      const valA = c.tt_a != null ? c.tt_a : c.tt26;
      const valB = c.tt_b != null ? c.tt_b : c.tt27;
      if (unit.indexOf('3') !== -1) {
        if (valA != null) setItemByMatchKey('#3(2)', '3_CHAMBER_A', floorInt(valA));
        if (valB != null) setItemByMatchKey('#3(2)', '3_CHAMBER_B', floorInt(valB));
        if (c.dust != null) setItemByMatchKey('#3(1)', '3_dust', floor1(c.dust));
      } else if (unit.indexOf('4') !== -1) {
        if (valA != null) setItemByMatchKey('#4(2)', '4_CHAMBER_A', floorInt(valA));
        if (valB != null) setItemByMatchKey('#4(2)', '4_CHAMBER_B', floorInt(valB));
        if (c.dust != null) setItemByMatchKey('#4(1)', '4_dust', floor1(c.dust));
      }
    });

    // 고정 모터(11~34, 40~59, 61~64) 제외, PAB만 반영
    (payload.motors || []).forEach((m) => {
      const num = parseInt(String(m.code || '').replace(/\D/g, ''), 10);
      if (!Number.isNaN(num)) {
        const isFixed = (num >= 11 && num <= 34) || (num >= 61 && num <= 64) || (num >= 40 && num <= 59);
        if (isFixed) return;
      }
      const unit = String(m.unit || '').trim();
      const side = String(m.side || '').toUpperCase().indexOf('B') !== -1 ? 'B' : 'A';
      const u = unit.indexOf('4') !== -1 ? '4' : '3';
      const pageKey = u === '4' ? '#4(2)' : '#3(2)';
      const val = floor1(m.current);
      if (val !== null && String(m.group || '').toUpperCase() === 'PAB') {
        setItemByMatchKey(pageKey, `${u}_PAB_${side}`, val);
      }
    });
  }

  function compressImage1280(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          const scale = img.width > TARGET_WIDTH ? TARGET_WIDTH / img.width : 1;
          const w = Math.round(img.width * scale);
          const h = Math.round(img.height * scale);
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', JPEG_QUALITY);
          resolve({
            name: file.name || '',
            dataUrl,
            mimeType: 'image/jpeg',
            base64: dataUrl.split(',')[1]
          });
        };
        img.onerror = () => reject(new Error('이미지 압축 실패'));
        img.src = reader.result;
      };
      reader.onerror = () => reject(new Error('파일 읽기 실패'));
      reader.readAsDataURL(file);
    });
  }

  async function callGasAction(action, bodyObj) {
    const bridge = getHostBridge();
    const gasUrl = bridge ? bridge.getGasUrl() : '';
    if (!gasUrl) throw new Error('Apps Script 연결 주소가 설정되지 않았습니다.');

    const payload = Object.assign({ action }, bodyObj || {});
    const rawStr = JSON.stringify(payload);
    let res;
    try {
      res = await fetch(gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: rawStr
      });
    } catch (err) {
      throw new Error(`[${action}] 네트워크 오류 (${Math.round(rawStr.length / 1024)}KB): ${err && err.message ? err.message : err}`);
    }

    const text = await res.text();
    let data = null;
    try {
      data = JSON.parse(text);
    } catch (e) {
      throw new Error(`[${action}] HTTP ${res.status} 응답 파싱 실패 (Apps Script 재배포 여부를 확인하세요)`);
    }
    if (!res.ok || !data || data.success === false) {
      throw new Error((data && data.error) || `[${action}] 서버 오류 (${res.status})`);
    }
    if (action.indexOf('ep') === 0 && data.isEpOcr !== true) {
      throw new Error('예방점검 Apps Script를 최신 버전으로 재배포한 뒤 이용해 주세요.');
    }
    return data;
  }

  let bundleInitPromise = null;

  function applyBundleToExistingPages(bundle) {
    if (!state.pagesData['#3(1)'] || state.pagesData['#3(1)'].length === 0) {
      buildDefaultPages(bundle);
      return;
    }
    if (!bundle) return;

    // 이미 추출된 AI 값이나 수동 수정값을 절대 덮어쓰지 않고 전주 스파크와 #3(3) PNL 상태만 병합
    const localPrev = readLocalPrevSparkFromSheet();
    const mergedPrev = Object.assign({}, localPrev, bundle.prevSpark3 || {});
    state.prevSpark3 = mergedPrev;
    (state.pagesData['#3(1)'] || []).forEach((row) => {
      const m = String(row.matchKey || '').match(/^3_([AB]\d{2})_spark_prev$/);
      if (m && !row.edited && mergedPrev[m[1]] != null && String(mergedPrev[m[1]]).trim() !== '') {
        row.value = String(mergedPrev[m[1]]).trim();
      }
    });

    if (Array.isArray(bundle.page3_3) && bundle.page3_3.length > 0) {
      const pnlLookup = {};
      bundle.page3_3.forEach((entry) => {
        const panel = normalizePanelCode(entry.pnl || entry.device);
        const modMatch = String(entry.modNo || entry.device || '').match(/(\d+)$/);
        const kind = entry.kind || (String(entry.device || '').toLowerCase().indexOf('hv') !== -1 ? 'hv' : 'driver');
        if (panel && modMatch) {
          pnlLookup[`3_PNL_${panel}_${kind}_${modMatch[1]}`] = entry.value || '공백';
        }
      });
      (state.pagesData['#3(3)'] || []).forEach((row) => {
        if (!row.edited && row.matchKey && pnlLookup[row.matchKey]) {
          row.value = pnlLookup[row.matchKey];
          row.extracted = true;
        }
      });
    }
  }

  async function ensureInitBundleLoaded() {
    if (state.bundleLoaded) return;
    if (bundleInitPromise) return bundleInitPromise;

    const bridge = getHostBridge();
    const sheetData = bridge ? bridge.getSheetData() : null;
    const sheetName = (sheetData && sheetData.activeSheet) || '보일러전기(주간)';

    bundleInitPromise = (async () => {
      try {
        const res = await callGasAction('epGetInitBundle', { sheetName });
        state.pnlStatusOk = Boolean(res.pnlStatusOk);
        state.pnlStatusNote = res.pnlStatusNote || '';
        applyBundleToExistingPages(res);
        state.bundleLoaded = true;
      } catch (err) {
        state.pnlStatusOk = false;
        const localCount = Object.keys(readLocalPrevSparkFromSheet()).length;
        state.pnlStatusNote = localCount > 0
          ? `전주 스파크 ${localCount}건(로컬 시트) 자동 연동 완료 · #3(3) 모듈은 미입력 유지(직접 선택)`
          : '로컬 시트 기본값 준비 완료 · 사진 선택 후 바로 추출·검수할 수 있습니다.';
        applyBundleToExistingPages(null);
        state.bundleLoaded = true;
      } finally {
        bundleInitPromise = null;
      }
    })();

    return bundleInitPromise;
  }

  function updateProgress(subText, pct, errText) {
    state.progressSub = subText;
    state.progressPct = Math.max(0, Math.min(100, Number(pct || 0)));
    state.progressError = errText || '';
    renderModalBody();
  }

  async function compressPendingFiles() {
    if (state.isProcessing) return;
    if (state.compressCursor >= state.rawFilesQueue.length) return;
    state.isProcessing = true;
    state.failedPhase = null;
    renderModalBody();
    try {
      while (state.compressCursor < state.rawFilesQueue.length) {
        const total = state.rawFilesQueue.length;
        const pct = Math.round((state.compressCursor / total) * 100);
        updateProgress(`사진 압축중 (${state.compressCursor}/${total}장)`, pct, '');
        const compressed = await compressImage1280(state.rawFilesQueue[state.compressCursor]);
        state.compressedQueue.push(compressed);
        state.compressCursor++;
        renderModalBody();
      }
      updateProgress(`사진 ${state.compressedQueue.length}장 준비 완료 · 아래에서 [올리고 바로 닫기] 또는 [켜두고 바로 검수]를 선택하세요.`, 100, '');
    } catch (err) {
      state.failedPhase = 'compress';
      updateProgress(
        `사진 압축 오류 (${state.compressCursor}/${state.rawFilesQueue.length}장)`,
        state.rawFilesQueue.length ? Math.round((state.compressCursor / state.rawFilesQueue.length) * 100) : 0,
        (err && err.message) || '압축 중 오류가 발생했습니다. 여기를 눌러 재시도하세요.'
      );
    } finally {
      state.isProcessing = false;
      renderModalBody();
    }
  }

  async function enqueueBackgroundBatches() {
    if (state.isProcessing || state.isSaving) return;
    const bridge = getHostBridge();
    if (!bridge) return;

    if (state.compressCursor < state.rawFilesQueue.length) {
      await compressPendingFiles();
      if (state.failedPhase === 'compress') return;
    }

    const totalPhotos = state.compressedQueue.length;
    const sheetData = bridge.getSheetData();
    const sheetName = (sheetData && sheetData.activeSheet) || '보일러전기(주간)';
    const dateLabel = bridge.formatNowDateLabel();

    if (totalPhotos === 0) {
      if (!confirm('첨부된 사진이 없습니다. 고정값·전주 스파크·PNL 상태(#3(3))만 백그라운드로 자동 입력할까요?')) {
        return;
      }
    }

    const totalBatches = Math.max(1, Math.ceil(totalPhotos / BATCH_SIZE));
    state.isProcessing = true;
    state.failedPhase = null;
    renderModalBody();

    try {
      for (let b = 0; b < totalBatches; b++) {
        const chunk = state.compressedQueue.slice(b * BATCH_SIZE, (b + 1) * BATCH_SIZE);
        const pct = Math.round((b / totalBatches) * 100);
        updateProgress(`백그라운드 대기열 접수 중 (${b + 1}/${totalBatches} 배치 · ${chunk.length}장)…`, pct, '');

        await callGasAction('enqueueEpPhotoBatch', {
          sheetName,
          dateLabel,
          overwriteExisting: state.overwriteExisting,
          batchIndex: b,
          totalBatches,
          applyDefaults: b === 0,
          images: chunk.map((c) => ({ mimeType: c.mimeType, base64: c.base64 }))
        });
      }

      updateProgress(`접수 완료 (${totalBatches}개 배치 · ${totalPhotos}장)`, 100, '');
      // [속도 핵심] 예약 트리거 대기 없이 keepalive 즉시 킥 (화면 꺼도 서버 실행!)
      try {
        const gasUrl = bridge.getGasUrl ? bridge.getGasUrl() : '';
        if (gasUrl) {
          fetch(gasUrl, {
            method: 'POST',
            keepalive: true,
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({ action: 'runOcrQueueNow' })
          }).catch(() => {});
        }
      } catch (e) {}
      resetState();
      closeModal();
      bridge.showToast(`EP 배치 ${totalBatches}건(${totalPhotos}장) 접수 완료! 화면을 꺼도 서버가 즉시 자동 입력합니다. (상단 [현황] 확인)`);
      if (typeof global.refreshOcrQueueBadge === 'function') {
        try { global.refreshOcrQueueBadge(); } catch (e) {}
      }
    } catch (err) {
      state.failedPhase = 'enqueue';
      updateProgress(
        '백그라운드 접수 중단 · 여기를 눌러 재시도하세요',
        0,
        (err && err.message) || '대기열 등록 중 오류가 발생했습니다.'
      );
    } finally {
      state.isProcessing = false;
      renderModalBody();
    }
  }

  async function runPipeline(openStage2After) {
    if (state.isProcessing) return;
    if (state.compressCursor < state.rawFilesQueue.length) {
      await compressPendingFiles();
      if (state.failedPhase === 'compress') return;
    }

    state.isProcessing = true;
    state.failedPhase = null;
    renderModalBody();

    // 2단계: 7장씩 EP 전용 Gemini 추출
    try {
      if (!state.bundleLoaded) {
        updateProgress('전주 스파크 · PNL 상태 불러오는 중…', 5, '');
        await ensureInitBundleLoaded();
      }

      const isTransientAiError = (msg) => /\b(503|429|500|502|504)\b|UNAVAILABLE|high demand|overloaded|Failed to fetch/i.test(String(msg || ''));
      const formatFriendlyEpError = (msg) => {
        const s = String(msg || 'AI 추출 오류');
        if (/\b503\b|UNAVAILABLE|high demand|overloaded/i.test(s)) {
          return '구글 AI 서버가 일시적으로 혼잡합니다(503). 잠시 후 이 박스를 눌러 이어서 재시도하거나, [🚀 올리고 바로 닫기]를 누르면 서버가 자동 재시도하여 입력합니다.';
        }
        if (/\b429\b|quota|rate/i.test(s)) {
          return '잠시 AI 호출량이 몰려 제한되었습니다(429). 몇 초 뒤 이 박스를 눌러 재시도하거나 [🚀 올리고 바로 닫기]를 이용해 주세요.';
        }
        return s;
      };

      while (state.extractCursor < state.compressedQueue.length) {
        const total = state.compressedQueue.length;
        const chunk = state.compressedQueue.slice(state.extractCursor, state.extractCursor + BATCH_SIZE);
        const pct = Math.round((state.extractCursor / total) * 100);
        updateProgress(`EP AI 추출중 (${state.extractCursor}/${total}장 · ${chunk.length}장 묶음)`, pct, '');

        let res = null;
        let attempt = 0;
        while (attempt < 2) {
          try {
            res = await callGasAction('epExtractBatch', {
              images: chunk.map((c) => ({ mimeType: c.mimeType, base64: c.base64 }))
            });
            break;
          } catch (batchErr) {
            attempt++;
            if (attempt < 2 && isTransientAiError(batchErr && batchErr.message)) {
              updateProgress(`구글 AI 서버 일시 혼잡 · 3초 후 자동 재시도 (${state.extractCursor}/${total}장)`, pct, '');
              await new Promise((r) => setTimeout(r, 3000));
              continue;
            }
            throw new Error(formatFriendlyEpError(batchErr && batchErr.message));
          }
        }
        if (res && res.modelUsed) state.lastModelUsed = res.modelUsed;
        mergeExtractedData(res && res.data);
        state.extractCursor += chunk.length;

        const nextPct = Math.round((state.extractCursor / total) * 100);
        updateProgress(`EP AI 추출중 (${state.extractCursor}/${total}장)`, nextPct, '');
      }

      updateProgress(
        `추출 완료 (${state.compressedQueue.length}/${state.compressedQueue.length}장${state.lastModelUsed ? ' · ' + state.lastModelUsed : ''})`,
        100,
        ''
      );
      if (openStage2After) {
        state.stage = 2;
      }
    } catch (err) {
      state.failedPhase = 'extract';
      const total = state.compressedQueue.length;
      const pct = total ? Math.round((state.extractCursor / total) * 100) : 0;
      updateProgress(
        `추출 중단 (${state.extractCursor}/${total}장) · 이 박스를 눌러 이어서 재시도`,
        pct,
        (err && err.message) || 'AI 추출 오류'
      );
    } finally {
      state.isProcessing = false;
      renderModalBody();
    }
  }

  function buildEntriesForSheetWrite() {
    const { index: sheetIndex } = buildSheetMatchIndex();
    const entries = [];
    const seenRows = new Set();

    PAGE_TABS.forEach((tab) => {
      const rows = state.pagesData[tab.key] || [];
      rows.forEach((r) => {
        const val = String(r.value == null ? '' : r.value).trim();
        if (!val || val === '-' || val === '선택') return;
        const target = r.matchKey ? sheetIndex[r.matchKey] : null;
        if (!target || seenRows.has(target.row)) return;
        if (!state.overwriteExisting && String(target.currentValue || '').trim() !== '') return;

        seenRows.add(target.row);
        entries.push({
          key: target.key,
          row: target.row,
          label: target.label,
          value: val
        });
      });
    });

    return entries;
  }

  function countStatsForTab(tabKey) {
    const rows = state.pagesData[tabKey] || [];
    let filled = 0;
    let extracted = 0;
    rows.forEach((r) => {
      const v = String(r.value == null ? '' : r.value).trim();
      if (v && v !== '-' && v !== '선택') filled++;
      if (r.extracted) extracted++;
    });
    return { total: rows.length, filled, extracted };
  }

  async function saveToBoilerSheet() {
    if (state.isSaving) return;
    const bridge = getHostBridge();
    if (!bridge) return;

    if (!state.bundleLoaded) {
      await ensureInitBundleLoaded();
    }
    const entries = buildEntriesForSheetWrite();
    if (entries.length === 0) {
      bridge.showToast('시트에 반영할 유효한 항목이 없습니다.');
      return;
    }

    const sheetData = bridge.getSheetData();
    const sheetName = (sheetData && sheetData.activeSheet) || '보일러전기(주간)';
    const dateLabel = bridge.formatNowDateLabel();

    if (!confirm(`[${sheetName}] 시트의 5개 전기집진기 블록에 총 ${entries.length}건의 점검값을 바로 저장할까요?`)) {
      return;
    }

    state.isSaving = true;
    renderModalBody();
    try {
      const res = await callGasAction('saveSheet', {
        sheetName,
        dateLabel,
        entries
      });
      bridge.showToast(`EP 점검값 ${res.updatedCount || entries.length}건을 [${sheetName}] 시트에 저장했습니다!`);
      closeModal();
      bridge.reloadSheet(sheetName);
    } catch (err) {
      alert('시트 저장 오류: ' + (err && err.message ? err.message : err));
    } finally {
      state.isSaving = false;
      renderModalBody();
    }
  }

  // 보조 기능: 5개 탭 요약 PNG 다운로드 (백업/기록 보관용)
  function downloadSummaryImages() {
    if (!state.pagesData['#3(1)'].length) buildDefaultPages(null);
    const cols = 2;
    const colW = 540;
    const rowH = 34;
    const headerH = 42;
    const pad = 16;

    PAGE_TABS.forEach((tab, secIdx) => {
      const list = state.pagesData[tab.key] || [];
      const rowsCount = Math.ceil(list.length / cols);
      const width = cols * colW + pad * 2;
      const height = Math.max(160, headerH + rowsCount * rowH + pad * 2);

      const canvas = document.createElement('canvas');
      canvas.width = width;
      canvas.height = height;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, width, height);
      ctx.textBaseline = 'middle';

      ctx.fillStyle = '#e0f2fe';
      ctx.fillRect(pad, pad, width - pad * 2, headerH);
      ctx.strokeStyle = '#0369a1';
      ctx.lineWidth = 1.5;
      ctx.strokeRect(pad, pad, width - pad * 2, headerH);
      ctx.fillStyle = '#0c4a6e';
      ctx.font = 'bold 20px "Malgun Gothic", sans-serif';
      ctx.fillText(`${tab.blockHint} (${tab.key})`, pad + 12, pad + headerH / 2);

      ctx.font = 'bold 16px "Malgun Gothic", sans-serif';
      for (let r = 0; r < rowsCount; r++) {
        const y = pad + headerH + r * rowH;
        for (let c = 0; c < cols; c++) {
          const item = list[r * cols + c];
          const x = pad + c * colW;
          ctx.strokeStyle = '#cbd5e1';
          ctx.lineWidth = 1;
          ctx.strokeRect(x, y, colW, rowH);
          if (item) {
            ctx.fillStyle = '#0f172a';
            ctx.fillText(`${item.label}: ${item.value}`, x + 10, y + rowH / 2);
          }
        }
      }

      const safeName = tab.key.replace(/[()]/g, '');
      setTimeout(() => {
        canvas.toBlob((blob) => {
          if (!blob) return;
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = `EP_SMPS_${safeName}.png`;
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);
          setTimeout(() => URL.revokeObjectURL(url), 1500);
        }, 'image/png');
      }, secIdx * 240);
    });
  }

  function ensureModalElement() {
    let modal = document.getElementById('ep-ocr-modal');
    if (modal) return modal;

    modal = document.createElement('div');
    modal.id = 'ep-ocr-modal';
    modal.className = 'hidden fixed inset-0 z-[80] bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-2 sm:p-4';
    modal.addEventListener('click', (e) => {
      if (e.target === modal && !state.isProcessing && !state.isSaving) {
        closeModal();
      }
    });
    modal.innerHTML = `
      <div id="ep-ocr-dialog" class="w-full max-w-3xl bg-white rounded-2xl border border-sky-200 shadow-2xl overflow-hidden flex flex-col max-h-[92dvh]">
        <div class="px-4 py-3 bg-gradient-to-r from-sky-800 via-sky-700 to-cyan-700 text-white flex items-center justify-between gap-2 shrink-0">
          <div class="flex items-center gap-2 min-w-0">
            <span class="w-7 h-7 rounded-lg bg-white/15 border border-white/25 flex items-center justify-center text-amber-300 shrink-0">⚡</span>
            <div class="min-w-0">
              <h3 class="text-sm font-black tracking-tight truncate">보일러 EP SMPS 전용 사진인식</h3>
              <p class="text-[10.5px] text-sky-100/90 font-semibold truncate">7장 배치 추출 · 병렬 자동계산 · 보일러전기(주간) 5개 블록 직결 저장</p>
            </div>
          </div>
          <div class="flex items-center gap-1.5 shrink-0">
            <button type="button" id="ep-ocr-reset-btn"
              class="px-2.5 py-1 rounded-lg bg-white/15 hover:bg-white/25 border border-white/20 text-[11px] font-bold text-white transition-colors">
              초기화
            </button>
            <button type="button" id="ep-ocr-close-btn"
              class="w-7 h-7 rounded-full bg-white/15 hover:bg-white/25 text-white text-xs font-black">✕</button>
          </div>
        </div>
        <div id="ep-ocr-body" class="flex-1 overflow-y-auto p-3 sm:p-4 space-y-3 bg-slate-50/70"></div>
        <div id="ep-ocr-footer" class="px-3.5 py-2.5 bg-white border-t border-slate-200 shrink-0"></div>
      </div>`;
    document.body.appendChild(modal);

    document.getElementById('ep-ocr-close-btn').addEventListener('click', () => {
      if (state.isProcessing || state.isSaving) return;
      closeModal();
    });
    document.getElementById('ep-ocr-reset-btn').addEventListener('click', () => {
      if (state.isProcessing || state.isSaving) return;
      if (state.compressedQueue.length > 0 && !confirm('첨부한 사진과 추출 결과를 모두 초기화할까요?')) return;
      resetState();
      ensureInitBundleLoaded().then(() => renderModalBody());
    });

    return modal;
  }

  function resetState() {
    state.stage = 1;
    state.rawFilesQueue = [];
    state.compressedQueue = [];
    state.compressCursor = 0;
    state.extractCursor = 0;
    state.failedPhase = null;
    state.isProcessing = false;
    state.bundleLoaded = false;
    state.lastModelUsed = '';
    state.currentPage = '#3(1)';
    state.progressSub = '사진을 선택한 뒤 [올리고 바로 닫기] 또는 [켜두고 바로 검수]를 눌러주세요.';
    state.progressPct = 0;
    state.progressError = '';
  }

  function renderModalBody() {
    if (!state.isOpen) return;
    const body = document.getElementById('ep-ocr-body');
    const footer = document.getElementById('ep-ocr-footer');
    if (!body || !footer) return;

    const totalReadyEntries = state.bundleLoaded ? buildEntriesForSheetWrite().length : 0;

    if (state.stage === 1) {
      const thumbsHtml = state.compressedQueue.length === 0
        ? `<div class="py-9 text-center text-xs font-bold text-slate-400">
            3·4호기 EP SMPS / NWL TR / 하전실·Dust 사진을 여러 장 한 번에 선택해 주세요.<br>
            <span class="text-[11px] font-semibold text-slate-400">사진 선택 후 [🚀 올리고 바로 닫기]를 누르면 폰을 꺼도 서버가 자동 입력합니다.</span>
          </div>`
        : `<div class="grid grid-cols-4 sm:grid-cols-6 gap-1.5">
            ${state.compressedQueue.map((it, i) => `
              <div class="relative rounded-lg overflow-hidden border border-slate-200 bg-slate-900 aspect-[4/3]">
                <img src="${it.dataUrl}" alt="" class="w-full h-full object-cover">
                <span class="absolute bottom-0.5 left-0.5 px-1 rounded bg-slate-900/75 text-white text-[9px] font-black">${i + 1}</span>
                ${(!state.isProcessing && i >= state.extractCursor) ? `<button type="button" data-ep-rm="${i}" class="ep-rm-thumb-btn absolute top-0.5 right-0.5 w-4 h-4 rounded-full bg-rose-600/90 hover:bg-rose-600 text-white text-[9px] font-black flex items-center justify-center">✕</button>` : ''}
              </div>`).join('')}
          </div>`;

      const retryable = Boolean(state.failedPhase) && !state.isProcessing;
      const progressCardCls = retryable
        ? 'cursor-pointer rounded-xl bg-rose-50 border border-rose-300 p-3 space-y-1.5'
        : 'rounded-xl bg-white border border-slate-200 p-3 space-y-1.5';
      const fillCls = retryable ? 'bg-rose-500' : (state.progressPct >= 100 ? 'bg-emerald-500' : 'bg-sky-600');

      const pnlPill = state.bundleLoaded
        ? (state.pnlStatusOk
          ? `<div class="rounded-xl bg-emerald-50 border border-emerald-200 px-3 py-2 text-[11px] font-extrabold text-emerald-800">✅ ${escapeHtml(state.pnlStatusNote)}</div>`
          : (state.pnlStatusNote
            ? `<div class="rounded-xl bg-amber-50 border border-amber-200 px-3 py-2 text-[11px] font-bold text-amber-800">ℹ️ ${escapeHtml(state.pnlStatusNote)}</div>`
            : ''))
        : '';

      body.innerHTML = `
        <label class="flex items-center justify-between gap-2 px-4 py-3 rounded-xl bg-gradient-to-r from-sky-50 to-cyan-50 hover:from-sky-100 hover:to-cyan-100 border-2 border-dashed border-sky-300 cursor-pointer transition-colors">
          <span class="flex items-center gap-2 text-xs sm:text-sm font-black text-sky-900">
            <span>📷</span>
            <span>EP 점검 사진 선택 · 추가 (${state.compressedQueue.length}장 대기)</span>
          </span>
          <span class="px-2.5 py-1 rounded-lg bg-sky-700 text-white text-[11px] font-black shrink-0">사진 선택</span>
          <input id="ep-ocr-file-input" type="file" accept="image/*" multiple class="hidden" ${state.isProcessing ? 'disabled' : ''}>
        </label>

        ${pnlPill}

        <div class="rounded-xl bg-white border border-slate-200 p-2.5 min-h-[135px] max-h-[34vh] overflow-y-auto">
          ${thumbsHtml}
        </div>

        <div id="ep-ocr-progress-card" class="${progressCardCls}">
          <div class="flex items-center justify-between gap-2 text-xs font-extrabold">
            <span class="${retryable ? 'text-rose-700' : 'text-slate-700'} truncate">${escapeHtml(state.progressSub)}</span>
            <span class="text-sky-700 font-black tabular-nums shrink-0">${state.progressPct}%</span>
          </div>
          <div class="w-full h-2.5 rounded-full bg-slate-100 overflow-hidden">
            <div class="h-full rounded-full transition-all duration-200 ${fillCls}" style="width: ${state.progressPct}%"></div>
          </div>
          ${state.progressError ? `<div class="text-[11px] font-bold text-rose-600 break-words">${escapeHtml(state.progressError)}</div>` : ''}
        </div>`;

      const fileInp = document.getElementById('ep-ocr-file-input');
      if (fileInp) {
        fileInp.addEventListener('change', async (e) => {
          const files = Array.from(e.target.files || []);
          e.target.value = '';
          if (!files.length) return;
          state.rawFilesQueue.push.apply(state.rawFilesQueue, files);
          await compressPendingFiles();
        });
      }
      body.querySelectorAll('.ep-rm-thumb-btn').forEach((btn) => {
        btn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          const idx = Number(btn.getAttribute('data-ep-rm'));
          if (idx >= state.extractCursor && idx < state.compressedQueue.length) {
            state.compressedQueue.splice(idx, 1);
            if (idx < state.rawFilesQueue.length) {
              state.rawFilesQueue.splice(idx, 1);
              state.compressCursor = Math.max(0, state.compressCursor - 1);
            }
            renderModalBody();
          }
        });
      });
      const progCard = document.getElementById('ep-ocr-progress-card');
      if (progCard && retryable) {
        progCard.addEventListener('click', () => {
          if (state.failedPhase === 'enqueue') enqueueBackgroundBatches();
          else if (state.failedPhase === 'compress') compressPendingFiles();
          else runPipeline(true);
        });
      }

      const pendingExtract = state.compressedQueue.length - state.extractCursor;
      const reviewBtnLabel = pendingExtract > 0
        ? `켜두고 바로 검수 (${pendingExtract}장)`
        : '검수 · 저장 화면 →';

      footer.innerHTML = `
        <div class="space-y-2">
          <div class="flex items-center justify-between gap-2">
            <label class="inline-flex items-center gap-1.5 text-[11px] font-bold text-slate-600 cursor-pointer select-none">
              <input type="checkbox" id="ep-stage1-overwrite-chk" ${state.overwriteExisting ? 'checked' : ''} class="w-3.5 h-3.5 rounded accent-sky-700">
              <span>기존 입력칸 덮어쓰기 (고정값·PNL 포함)</span>
            </label>
            <span class="text-[10.5px] font-bold text-slate-400">${Math.max(1, Math.ceil(state.compressedQueue.length / BATCH_SIZE))}개 배치</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            <button type="button" id="ep-bg-enqueue-btn" ${state.isProcessing ? 'disabled' : ''}
              class="px-3.5 py-2.5 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-700 hover:to-teal-700 disabled:bg-slate-300 text-white text-xs font-black shadow-sm active:scale-95 transition-all">
              🚀 올리고 바로 닫기 (꺼도 자동입력)
            </button>
            <button type="button" id="ep-go-stage2-btn" ${state.isProcessing ? 'disabled' : ''}
              class="px-3.5 py-2.5 rounded-xl bg-sky-700 hover:bg-sky-800 disabled:bg-slate-300 text-white text-xs font-black shadow-sm active:scale-95 transition-all">
              👀 ${reviewBtnLabel}
            </button>
          </div>
        </div>`;

      const ov1 = document.getElementById('ep-stage1-overwrite-chk');
      if (ov1) {
        ov1.addEventListener('change', () => {
          state.overwriteExisting = Boolean(ov1.checked);
        });
      }
      const bgBtn = document.getElementById('ep-bg-enqueue-btn');
      if (bgBtn) {
        bgBtn.addEventListener('click', () => enqueueBackgroundBatches());
      }
      const go2Btn = document.getElementById('ep-go-stage2-btn');
      if (go2Btn) {
        go2Btn.addEventListener('click', async () => {
          if (state.compressedQueue.length > state.extractCursor) {
            await runPipeline(true);
          } else {
            if (!state.pagesData['#3(1)'] || state.pagesData['#3(1)'].length === 0) {
              buildDefaultPages(null);
            }
            state.stage = 2;
            renderModalBody();
            if (!state.bundleLoaded) {
              ensureInitBundleLoaded().then(() => renderModalBody());
            }
          }
        });
      }
      return;
    }

    // Stage 2: 5개 탭 검수 및 보일러전기(주간) 시트 원클릭 저장
    const tabsHtml = PAGE_TABS.map((tab) => {
      const active = tab.key === state.currentPage;
      const st = countStatsForTab(tab.key);
      return `
        <button type="button" data-ep-tab="${tab.key}"
          class="ep-tab-btn py-1.5 px-1.5 rounded-xl border text-center transition-all ${active
            ? 'bg-sky-700 text-white border-sky-700 shadow-sm'
            : 'bg-white text-slate-700 border-slate-200 hover:bg-sky-50'}">
          <div class="text-xs font-black leading-tight">${tab.label}</div>
          <div class="text-[10px] font-bold ${active ? 'text-sky-100' : 'text-slate-400'}">${st.filled}/${st.total}</div>
        </button>`;
    }).join('');

    const curRows = state.pagesData[state.currentPage] || [];
    const curTabMeta = PAGE_TABS.find((t) => t.key === state.currentPage) || PAGE_TABS[0];

    const tableRowsHtml = curRows.map((row, idx) => {
      const highlightCls = row.edited
        ? 'bg-amber-50/90'
        : (row.extracted ? 'bg-sky-50/70' : (idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/40'));
      let ctrlHtml = '';
      if (row.selectType) {
        const baseOpts = row.selectType === 'coolant'
          ? COOLANT_OPTIONS
          : (row.selectType === 'oil' ? OIL_LEAK_OPTIONS : PNL_MOD_OPTIONS);
        const opts = baseOpts.includes(row.value) ? baseOpts : [row.value].concat(baseOpts);
        ctrlHtml = `<select data-ep-row="${idx}" class="ep-val-ctrl w-full px-2 py-1 rounded-lg bg-white border border-slate-300 focus:border-sky-600 text-xs font-bold text-slate-900 focus:outline-none">
          ${opts.map((o) => `<option value="${escapeHtml(o)}" ${o === row.value ? 'selected' : ''}>${escapeHtml(o)}</option>`).join('')}
        </select>`;
      } else {
        ctrlHtml = `<input type="text" data-ep-row="${idx}" value="${escapeHtml(row.value)}"
          class="ep-val-ctrl w-full px-2 py-1 rounded-lg bg-white border border-slate-300 focus:border-sky-600 text-xs font-bold text-slate-900 focus:outline-none">`;
      }
      const tag = row.edited
        ? `<span class="ml-1 px-1 py-0.2 rounded bg-amber-200 text-amber-900 text-[9px] font-black">수정</span>`
        : (row.extracted ? `<span class="ml-1 px-1 py-0.2 rounded bg-sky-100 text-sky-800 text-[9px] font-black">AI</span>` : '');
      return `
        <tr class="${highlightCls} border-b border-slate-200/70">
          <td class="px-2.5 py-1.5 text-xs font-extrabold text-slate-800 align-middle">${escapeHtml(row.label)}${tag}</td>
          <td class="px-2 py-1 align-middle">${ctrlHtml}</td>
        </tr>`;
    }).join('');

    body.innerHTML = `
      <div class="flex items-center justify-between gap-2">
        <button type="button" id="ep-back-stage1-btn"
          class="px-2.5 py-1.5 rounded-lg bg-white hover:bg-slate-100 border border-slate-200 text-slate-700 text-xs font-extrabold shrink-0">
          ← 사진 추가 / 다시 추출
        </button>
        <span class="text-[11px] font-extrabold text-sky-800 truncate">연동 블록: ${escapeHtml(curTabMeta.blockHint)}</span>
      </div>

      <div class="grid grid-cols-5 gap-1.5">
        ${tabsHtml}
      </div>

      <div class="rounded-xl bg-white border border-slate-200 overflow-hidden">
        <div class="max-h-[46vh] overflow-y-auto">
          <table class="w-full border-collapse">
            <thead class="sticky top-0 z-10 bg-slate-100 border-b border-slate-200">
              <tr>
                <th class="px-2.5 py-2 text-left text-[11px] font-black text-slate-600 w-[56%]">점검 항목</th>
                <th class="px-2.5 py-2 text-left text-[11px] font-black text-slate-600 w-[44%]">입력값 (수정 가능)</th>
              </tr>
            </thead>
            <tbody>${tableRowsHtml}</tbody>
          </table>
        </div>
      </div>`;

    const backBtn = document.getElementById('ep-back-stage1-btn');
    if (backBtn) {
      backBtn.addEventListener('click', () => {
        state.stage = 1;
        renderModalBody();
      });
    }
    body.querySelectorAll('.ep-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.currentPage = btn.getAttribute('data-ep-tab');
        renderModalBody();
      });
    });
    body.querySelectorAll('.ep-val-ctrl').forEach((ctrl) => {
      ctrl.addEventListener('change', () => {
        const idx = Number(ctrl.getAttribute('data-ep-row'));
        const row = (state.pagesData[state.currentPage] || [])[idx];
        if (!row) return;
        row.value = ctrl.value;
        row.edited = true;
        renderModalBody();
      });
    });

    footer.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-2">
        <label class="inline-flex items-center gap-1.5 text-[11px] font-bold text-slate-600 cursor-pointer select-none">
          <input type="checkbox" id="ep-overwrite-chk" ${state.overwriteExisting ? 'checked' : ''} class="w-3.5 h-3.5 rounded accent-sky-700">
          <span>기존 입력칸 덮어쓰기 (반영 예정 ${totalReadyEntries}건)</span>
        </label>
        <div class="flex items-center gap-1.5 ml-auto">
          <button type="button" id="ep-download-png-btn"
            class="px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 border border-slate-200 text-slate-700 text-xs font-extrabold transition-colors">
            요약 PNG
          </button>
          <button type="button" id="ep-save-sheet-btn" ${state.isSaving ? 'disabled' : ''}
            class="px-4 py-2 rounded-xl bg-gradient-to-r from-sky-700 to-blue-700 hover:from-sky-800 hover:to-blue-800 disabled:bg-slate-300 text-white text-xs font-black shadow-sm active:scale-95 transition-all">
            ${state.isSaving ? '시트 저장 중…' : `보일러 시트에 바로 저장 (${totalReadyEntries}건)`}
          </button>
        </div>
      </div>`;

    const ovChk = document.getElementById('ep-overwrite-chk');
    if (ovChk) {
      ovChk.addEventListener('change', () => {
        state.overwriteExisting = Boolean(ovChk.checked);
        renderModalBody();
      });
    }
    const pngBtn = document.getElementById('ep-download-png-btn');
    if (pngBtn) pngBtn.addEventListener('click', downloadSummaryImages);
    const saveBtn = document.getElementById('ep-save-sheet-btn');
    if (saveBtn) saveBtn.addEventListener('click', saveToBoilerSheet);
  }

  function isBoilerWeeklySheetName(sheetName) {
    const s = String(sheetName || '').replace(/\s+/g, '');
    return s.indexOf('보일러') !== -1 && s.indexOf('주간') !== -1;
  }

  function syncToolbarButtonVisibility(sheetName) {
    const btn = document.getElementById('ep-smps-ocr-btn');
    if (!btn) return;
    btn.classList.toggle('hidden', !isBoilerWeeklySheetName(sheetName));
  }

  function openModal() {
    const bridge = getHostBridge();
    const sheetData = bridge ? bridge.getSheetData() : null;
    if (!sheetData || !isBoilerWeeklySheetName(sheetData.activeSheet)) {
      if (bridge) bridge.showToast('보일러전기(주간) 시트에서 이용해 주세요.');
      return;
    }
    const modal = ensureModalElement();
    state.isOpen = true;
    modal.classList.remove('hidden');
    if (!state.bundleLoaded) {
      buildDefaultPages(null);
      ensureInitBundleLoaded().then(() => renderModalBody());
    }
    renderModalBody();
  }

  function closeModal() {
    state.isOpen = false;
    const modal = document.getElementById('ep-ocr-modal');
    if (modal) modal.classList.add('hidden');
  }

  global.OnePlantEpOcr = {
    openModal,
    closeModal,
    syncToolbarButtonVisibility,
    isBoilerWeeklySheetName,
    computeSheetItemMatchKey
  };
  global.openEpSmpsOcrModal = openModal;
})(window);
