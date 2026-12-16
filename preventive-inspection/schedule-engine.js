/**
 * ONE PLANT - 예방점검 연간 주기표 공통 계산 엔진
 * - preventive-inspection/schedule.html (연간 주기표)
 * - preventive-inspection/index.html (금일 예방점검 게시판)
 * 두 페이지가 동일한 규칙 · 공휴일(2025~2032) · 수동 수정(localStorage) 데이터를 공유합니다.
 */
(function (global) {
    'use strict';

    const STORAGE_RULES_KEY = 'oneplant_pi_schedule_rules_v1';
    const STORAGE_RULES_VER_KEY = 'oneplant_pi_schedule_rules_ver_v1';
    const DEFAULT_RULES_VERSION = 5;
    const STORAGE_OVERRIDES_KEY = 'oneplant_pi_schedule_overrides_v1';
    const STORAGE_HOLIDAYS_KEY = 'oneplant_pi_schedule_custom_holidays_v1';
    const STORAGE_EMAIL_CONFIG_KEY = 'oneplant_pi_schedule_email_cfg_v1';
    const GAS_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycby5JI00cAiE2VLEvwDnlqBzoz6URpDkjvilPLRD7w7dvi2plk82cOav9GSAeGPEIN5taA/exec';

    const PARTS = [
        { id: 'turbine', label: '터빈전기', shortCode: 'TBN', icon: 'zap', activeCls: 'bg-blue-600 text-white border-blue-600 shadow-sm' },
        { id: 'boiler', label: '보일러전기', shortCode: 'BLR', icon: 'flame', activeCls: 'bg-orange-500 text-white border-orange-500 shadow-sm' },
        { id: 'power', label: '전력기기', shortCode: 'PWR', icon: 'power', activeCls: 'bg-indigo-600 text-white border-indigo-600 shadow-sm' },
        { id: 'electronics', label: '전자회로', shortCode: 'ELC', icon: 'cpu', activeCls: 'bg-purple-600 text-white border-purple-600 shadow-sm' },
        { id: 'desulfurization', label: '탈황전기', shortCode: 'FGD', icon: 'droplets', activeCls: 'bg-emerald-600 text-white border-emerald-600 shadow-sm' },
        { id: 'etc', label: '기타', shortCode: 'ETC', icon: 'layers', activeCls: 'bg-slate-700 text-white border-slate-700 shadow-sm' }
    ];

    const WEEKDAYS_KO = ['일', '월', '화', '수', '목', '금', '토'];

    /**
     * 부서별 기본 예방점검 주기 규칙
     * - 현재 터빈전기과(turbine) 24개 항목은 실제 연간 계획표 분석 결과 100% 반영
     * - 타 파트는 추후 주기표 파일 전달 시 동일 형식으로 즉시 추가 가능
     */
    const DEFAULT_PART_RULES = {
        turbine: [
            // [주간 · 격주 · 계절주간]
            { id: 'tbn_01', name: '발전기 (주간)', type: 'weekly', weekday: 1, shiftDir: 'next', desc: '매주 월요일' },
            { id: 'tbn_27', name: 'CHILLER (주간)', type: 'weekly', weekday: 1, shiftDir: 'next', desc: '매주 월요일' },
            { id: 'tbn_24', name: '소수력 (격주)', type: 'biweekly', anchorDate: '2026-01-12', weekday: 1, desc: '2주(14일) 간격 월요일' },
            { id: 'tbn_02', name: '비상 발전기 (주간)', type: 'weekly', weekday: 2, shiftDir: 'smart_tue', desc: '매주 화요일' },
            { id: 'tbn_03', name: '고압 전동기 (주간, 월간)', type: 'weekly_plus_monthly', weekday: 2, shiftDir: 'smart_tue', monthlyWeek: 2, monthlyWeekday: 3, desc: '매주 화 + 2주차 수(월간)' },
            { id: 'tbn_25', name: '1,2호기 터빈 전기설비 (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'tbn_04', name: 'AIR COMP & DRYER (주간)', type: 'weekly_seasonal_wd', weekday: 4, winterWeekday: 5, winterMonths: [1, 11, 12], shiftDir: 'prev', desc: '매주 목 (1·11·12월 금)' },
            { id: 'tbn_05', name: '전력구 및 케이블(주간/마지막주 월간)', type: 'weekly_last_monthly', weekday: 5, shiftDir: 'prev', desc: '매주 금 (마지막주 월간)' },
            { id: 'tbn_06', name: 'SUMP (월간 / 5월~9월 주간)', type: 'summer_weekly_else_monthly', summerMonths: [5, 6, 7, 8, 9], summerWeekday: 4, offWeek: 1, offWeekday: 1, desc: '5~9월 매주 목 / 외 1주차 월(월간)' },
            { id: 'tbn_07', name: 'EHT (주간-동절기)', type: 'winter_weekly', winterMonths: [11, 12, 1, 2], weekday: 4, febWeekday: 5, shiftDir: 'prev', desc: '동절기(11~2월) 매주 목(2월 금)' },
            { id: 'tbn_08', name: 'UNIT HTR(주간-동절기/월간-하절기)', type: 'winter_weekly_else_monthly', winterMonths: [11, 12, 1, 2], weekday: 4, febWeekday: 5, offWeek: 1, offWeekday: 1, shiftDir: 'prev', desc: '동절기 매주 목(2월 금) / 외 1주차 월(월간)' },
            // [월간: 1주차 → 2주차 → 3주차 → 4주차]
            { id: 'tbn_26', name: '화재수신반 (월간)', type: 'monthly_nth', week: 1, weekday: 1, shiftDir: 'next', desc: '매월 1주차 월요일' },
            { id: 'tbn_09', name: '발전기 BCT (월간)', type: 'monthly_nth', week: 1, weekday: 3, desc: '매월 1주차 수요일' },
            { id: 'tbn_10', name: '발전기 축전압 , 절연진단 (월간)', type: 'monthly_nth', week: 1, weekday: 3, desc: '매월 1주차 수요일' },
            { id: 'tbn_11', name: '고압 전동기 필터 (월간)', type: 'monthly_nth', week: 1, weekday: 3, desc: '매월 1주차 수요일' },
            { id: 'tbn_12', name: '저압 전동기 (월간)', type: 'monthly_nth', week: 2, weekday: 3, desc: '매월 2주차 수요일' },
            { id: 'tbn_13', name: '480V MCC (월간)', type: 'monthly_nth', week: 2, weekday: 3, desc: '매월 2주차 수요일' },
            { id: 'tbn_14', name: '변압기 PNL , LOCAL PNL (월간)', type: 'monthly_nth', week: 3, weekday: 3, desc: '매월 3주차 수요일' },
            { id: 'tbn_15', name: 'HPU/LO PUMP (월간)', type: 'monthly_nth', week: 3, weekday: 3, desc: '매월 3주차 수요일' },
            { id: 'tbn_16', name: 'MAIN/AUX 전동기 (월간)', type: 'monthly_nth', week: 3, weekday: 3, desc: '매월 3주차 수요일' },
            { id: 'tbn_17', name: '발전기 H2 GAS LEAK (월간)', type: 'monthly_nth', week: 4, weekday: 3, desc: '매월 4주차 수요일' },
            { id: 'tbn_18', name: 'H2 GAS 누설감지기 교정,시험 (월간)', type: 'monthly_nth', week: 4, weekday: 3, desc: '매월 4주차 수요일' },
            // [분기 · 월간/분기]
            { id: 'tbn_23', name: 'CRANE & HOIST (월간, 분기)', type: 'monthly_last_plus_quarter', quarterMonths: [3, 6, 9, 12], weekday: 4, desc: '매월 마지막주 목 (3·6·9·12월 분기)' },
            { id: 'tbn_19', name: 'DC 전동기 (분기)', type: 'quarterly', months: [2, 5, 8, 11], week: 1, weekday: 4, desc: '2·5·8·11월 1주차 목' },
            { id: 'tbn_20', name: '케이블 맨홀 (분기)', type: 'quarterly', months: [2, 5, 8, 11], week: 2, weekday: 4, desc: '2·5·8·11월 2주차 목' },
            { id: 'tbn_21', name: 'SLP 컨테이너 (분기)', type: 'quarterly', months: [2, 5, 8, 11], week: 3, weekday: 4, desc: '2·5·8·11월 3주차 목' },
            { id: 'tbn_22', name: '고압 전동기 주유 - GREAS,OIL (분기)', type: 'quarterly', months: [3, 6, 9, 12], week: 3, weekday: 4, desc: '3·6·9·12월 3주차 목' }
        ],
        boiler: [
            // [주간 · 계절주간]
            { id: 'blr_01', name: '신뢰성 저압 전동기 (주간)', type: 'weekly', weekday: 1, shiftDir: 'next', desc: '매주 월요일' },
            { id: 'blr_02', name: '전기집진기 (주간)', type: 'weekly', weekday: 2, shiftDir: 'next', desc: '매주 화요일' },
            { id: 'blr_03', name: '통풍계통 고압전동기 (주간)', type: 'weekly', weekday: 3, shiftDir: 'next', desc: '매주 수요일' },
            { id: 'blr_04', name: 'HPU/LO PP MTR (주간)', type: 'weekly', weekday: 3, shiftDir: 'next', desc: '매주 수요일' },
            { id: 'blr_06', name: '#1,2 항공장애등 (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'blr_07', name: '#1,2 화재수신반 (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'blr_05', name: '항공장애등 (주간)', type: 'weekly', weekday: 5, shiftDir: 'prev', desc: '매주 금요일' },
            { id: 'blr_23', name: 'SUMP (월간 / 5월~9월 주간)', type: 'summer_weekly_else_monthly', summerMonths: [5, 6, 7, 8, 9], summerWeekday: 5, offWeek: 3, offWeekday: 3, desc: '5~9월 매주 금 / 외 3주차 수(월간)' },
            { id: 'blr_20', name: 'EHT (주간-동절기)', type: 'winter_weekly', winterMonths: [11, 12, 1, 2], weekday: 4, shiftDir: 'prev', desc: '동절기(11~2월) 매주 목요일' },
            { id: 'blr_09', name: 'UNIT HTR (주간-동절기/월간-하절기)', type: 'winter_weekly_else_monthly', winterMonths: [11, 12, 1, 2], weekday: 5, offWeek: 2, offWeekday: 4, shiftDir: 'prev', desc: '동절기(11~2월) 매주 금 / 외 2주차 목(월간)' },
            // [월간: 1주차 → 2주차 → 3주차 → 4주차 → 말주]
            { id: 'blr_08', name: '남부 회처리장 Return Pump (월간)', type: 'monthly_nth', week: 1, weekday: 1, shiftDir: 'next', desc: '매월 1주차 월요일' },
            { id: 'blr_24', name: '대기실, 컨테이너 안전점검 (월간)', type: 'monthly_nth', week: 1, weekday: 1, shiftDir: 'next', desc: '매월 1주차 월요일' },
            { id: 'blr_26', name: '케이블트레이 열화상 (월간)', type: 'monthly_nth', week: 1, weekday: 1, shiftDir: 'next', desc: '매월 1주차 월요일' },
            { id: 'blr_10', name: '480V MCC (월간)', type: 'monthly_nth', week: 1, weekday: 2, shiftDir: 'next', desc: '매월 1주차 화요일' },
            { id: 'blr_13', name: '변압기 PNL (월간)', type: 'monthly_nth', week: 1, weekday: 3, shiftDir: 'prev', desc: '매월 1주차 수요일' },
            { id: 'blr_17', name: 'Reboiler Room (월간)', type: 'monthly_nth', week: 1, weekday: 4, shiftDir: 'prev', desc: '매월 1주차 목요일' },
            { id: 'blr_15', name: '고압 전동기 필터 (월간)', type: 'monthly_nth', week: 2, weekday: 1, shiftDir: 'next', desc: '매월 2주차 월요일' },
            { id: 'blr_18', name: '물처리실 (월간)', type: 'monthly_nth', week: 2, weekday: 2, shiftDir: 'next', desc: '매월 2주차 화요일' },
            { id: 'blr_12', name: '고압 전동기 (월간)', type: 'monthly_nth', week: 2, weekday: 3, shiftDir: 'prev', desc: '매월 2주차 수요일' },
            { id: 'blr_11', name: '저압 전동기 (월간)', type: 'monthly_nth', week: 3, weekday: 1, shiftDir: 'next', desc: '매월 3주차 월요일' },
            { id: 'blr_16', name: 'LOCAL PNL (월간)', type: 'monthly_nth', week: 3, weekday: 2, shiftDir: 'next', desc: '매월 3주차 화요일' },
            { id: 'blr_14', name: 'HPU/LO PP MTR (월간)', type: 'monthly_nth', week: 4, weekday: 1, shiftDir: 'next', desc: '매월 4주차 월요일' },
            { id: 'blr_19', name: '소방 화재수신반 (월간)', type: 'monthly_nth', week: 4, weekday: 2, shiftDir: 'next', desc: '매월 4주차 화요일' },
            { id: 'blr_27', name: '월간 결재 & 집계 준비', type: 'monthly_last', weekday: 5, shiftDir: 'prev', desc: '매월 마지막주 금요일' },
            // [분기 · 반기]
            { id: 'blr_22', name: 'CRANE & HOIST (월간/반기)', type: 'monthly_selected_months', months: [1, 2, 3, 4, 6, 7, 9, 10], week: 3, weekday: 3, shiftDir: 'prev', desc: '1·2·3·4·6·7·9·10월 3주차 수요일' },
            { id: 'blr_21', name: '전동기 주유 (분기)', type: 'quarterly', months: [3, 6, 9, 12], week: 3, weekday: 2, shiftDir: 'next', desc: '3·6·9·12월 3주차 화요일' },
            { id: 'blr_25', name: '고압 예비전동기 (분기)', type: 'quarterly', months: [3, 6, 9, 12], week: 'last', weekday: 1, shiftDir: 'next', desc: '3·6·9·12월 마지막주 월요일' }
        ],
        power: [],
        electronics: [
            // [주간 · 격주: 요일순 월→금]
            { id: 'elc_01', name: 'Excitation System (주간)', type: 'weekly', weekday: 1, shiftDir: 'next', desc: '매주 월요일' },
            { id: 'elc_02', name: 'UPS (전원공급설비) (주간)', type: 'weekly', weekday: 2, shiftDir: 'next', desc: '매주 화요일' },
            { id: 'elc_03', name: 'Battery (주간)', type: 'weekly', weekday: 2, shiftDir: 'next', desc: '매주 화요일' },
            { id: 'elc_04', name: 'ASH (주간)', type: 'weekly', weekday: 3, shiftDir: 'prev', desc: '매주 수요일' },
            { id: 'elc_05', name: '소수력 (격주)', type: 'biweekly', anchorDate: '2024-01-03', weekday: 3, shiftDir: 'prev', desc: '2주(14일) 간격 수요일' },
            { id: 'elc_06', name: 'Soot Blower (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'elc_07', name: 'FSSS (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'elc_08', name: '1발 (주간)', type: 'weekly', weekday: 4, shiftDir: 'prev', desc: '매주 목요일' },
            { id: 'elc_09', name: 'C/P (전기방식설비) (주간)', type: 'weekly', weekday: 5, shiftDir: 'prev', desc: '매주 금요일' },
            // [월간: 마지막주 월→금]
            { id: 'elc_10', name: 'CONDENSER WATER BOX CP (월간)', type: 'monthly_last', weekday: 1, shiftDir: 'next', desc: '매월 마지막주 월요일' },
            { id: 'elc_11', name: 'CCW H/E CP, CWP CP, SLP CP (월간)', type: 'monthly_last', weekday: 1, shiftDir: 'next', desc: '매월 마지막주 월요일' },
            { id: 'elc_12', name: 'Battery (월간)', type: 'monthly_last', weekday: 2, shiftDir: 'next', desc: '매월 마지막주 화요일' },
            { id: 'elc_13', name: '수동정류기 (월간)', type: 'monthly_last', weekday: 3, shiftDir: 'next', desc: '매월 마지막주 수요일' },
            { id: 'elc_14', name: 'AVR 단로기 (월간)', type: 'monthly_last', weekday: 4, shiftDir: 'prev', desc: '매월 마지막주 목요일' },
            { id: 'elc_15', name: 'FLY ASH SILO BAG FILTER (월간)', type: 'monthly_last', weekday: 5, shiftDir: 'prev', desc: '매월 마지막주 금요일' }
        ],
        desulfurization: [],
        etc: []
    };

    // 2025~2032 대한민국 음력 명절(설날/부처님오신날/추석) · 선거일 · 대체공휴일 내장 DB
    const KR_VARIABLE_HOLIDAYS = {
        2025: {
            '01-27': '임시공휴일', '01-28': '설 연휴', '01-29': '설날', '01-30': '설 연휴',
            '03-03': '대체공휴일(삼일절)',
            '05-05': '어린이날·부처님오신날', '05-06': '대체공휴일',
            '10-05': '추석 연휴', '10-06': '추석', '10-07': '추석 연휴', '10-08': '대체공휴일(추석)'
        },
        2026: {
            '02-16': '설 연휴', '02-17': '설날', '02-18': '설 연휴',
            '03-02': '대체공휴일(삼일절)',
            '05-24': '부처님오신날', '05-25': '대체공휴일(부처님오신날)',
            '06-03': '지방선거',
            '08-17': '대체공휴일(광복절)',
            '09-24': '추석 연휴', '09-25': '추석', '09-26': '추석 연휴',
            '10-05': '대체공휴일(개천절)'
        },
        2027: {
            '02-06': '설 연휴', '02-07': '설날', '02-08': '설 연휴', '02-09': '대체공휴일(설날)',
            '05-13': '부처님오신날',
            '08-16': '대체공휴일(광복절)',
            '09-14': '추석 연휴', '09-15': '추석', '09-16': '추석 연휴',
            '10-04': '대체공휴일(개천절)',
            '10-11': '대체공휴일(한글날)',
            '12-27': '대체공휴일(성탄절)'
        },
        2028: {
            '01-26': '설 연휴', '01-27': '설날', '01-28': '설 연휴',
            '04-12': '국회의원 선거',
            '05-02': '부처님오신날',
            '10-02': '추석 연휴', '10-03': '추석·개천절', '10-04': '추석 연휴', '10-05': '대체공휴일(추석)'
        },
        2029: {
            '02-12': '설 연휴', '02-13': '설날', '02-14': '설 연휴',
            '05-07': '대체공휴일(어린이날)',
            '05-20': '부처님오신날', '05-21': '대체공휴일(부처님오신날)',
            '09-21': '추석 연휴', '09-22': '추석', '09-23': '추석 연휴', '09-24': '대체공휴일(추석)'
        },
        2030: {
            '02-02': '설 연휴', '02-03': '설날', '02-04': '설 연휴', '02-05': '대체공휴일(설날)',
            '05-06': '대체공휴일(어린이날)',
            '05-09': '부처님오신날',
            '06-05': '지방선거',
            '09-11': '추석 연휴', '09-12': '추석', '09-13': '추석 연휴'
        },
        2031: {
            '01-22': '설 연휴', '01-23': '설날', '01-24': '설 연휴',
            '03-03': '대체공휴일(삼일절)',
            '05-28': '부처님오신날',
            '09-30': '추석 연휴', '10-01': '추석', '10-02': '추석 연휴'
        },
        2032: {
            '02-10': '설 연휴', '02-11': '설날', '02-12': '설 연휴',
            '05-16': '부처님오신날', '05-17': '대체공휴일(부처님오신날)',
            '08-16': '대체공휴일(광복절)',
            '09-18': '추석 연휴', '09-19': '추석', '09-20': '추석 연휴', '09-21': '대체공휴일(추석)',
            '10-04': '대체공휴일(개천절)',
            '10-11': '대체공휴일(한글날)',
            '12-27': '대체공휴일(성탄절)'
        }
    };

    const FIXED_SOLAR_HOLIDAYS = {
        '01-01': '신정',
        '03-01': '삼일절',
        '05-05': '어린이날',
        '06-06': '현충일',
        '08-15': '광복절',
        '10-03': '개천절',
        '10-09': '한글날',
        '12-25': '성탄절'
    };

    function pad2(n) {
        return String(n).padStart(2, '0');
    }

    function getDaysInMonth(year, month) {
        return new Date(year, month, 0).getDate();
    }

    function normalizeEmailConfig(raw) {
        const src = (raw && typeof raw === 'object') ? raw : {};
        const srcParts = (src.parts && typeof src.parts === 'object') ? src.parts : {};
        const parts = {};
        PARTS.forEach(p => {
            const ps = (srcParts[p.id] && typeof srcParts[p.id] === 'object') ? srcParts[p.id] : {};
            parts[p.id] = {
                enabled: Boolean(ps.enabled),
                emails: String(ps.emails || '').trim()
            };
        });
        const checkMode = ['week_cum', 'today_only', 'prev_workday'].includes(src.checkMode) ? src.checkMode : 'week_cum';
        let sendHour = Number(src.sendHour);
        if (Number.isNaN(sendHour) || sendHour < 0 || sendHour > 23) sendHour = 17;
        return {
            autoEnabled: Boolean(src.autoEnabled),
            checkMode,
            sendHour: Math.floor(sendHour),
            parts
        };
    }

    function loadPersistedState() {
        const partRulesMap = {};
        let overridesMap = {};
        let customHolidaysMap = {};
        let emailConfig = normalizeEmailConfig(null);

        try {
            const rawSaved = localStorage.getItem(STORAGE_RULES_KEY);
            const savedRules = JSON.parse(rawSaved || '{}');
            const savedVer = Number(localStorage.getItem(STORAGE_RULES_VER_KEY) || 1);
            let migrated = false;

            PARTS.forEach(p => {
                const defs = DEFAULT_PART_RULES[p.id] || [];
                if (Array.isArray(savedRules[p.id])) {
                    let list = savedRules[p.id];
                    if (savedVer < DEFAULT_RULES_VERSION && defs.length > 0) {
                        const existingMap = new Map();
                        list.forEach(r => { if (r && r.id) existingMap.set(r.id, r); });
                        const reordered = [];
                        const usedIds = new Set();
                        defs.forEach(defRule => {
                            if (existingMap.has(defRule.id)) {
                                reordered.push(existingMap.get(defRule.id));
                            } else {
                                reordered.push(JSON.parse(JSON.stringify(defRule)));
                            }
                            usedIds.add(defRule.id);
                        });
                        // 사용자가 직접 추가한 항목은 맨 뒤에 보존
                        list.forEach(r => {
                            if (r && (!r.id || !usedIds.has(r.id))) {
                                reordered.push(r);
                            }
                        });
                        list = reordered;
                        migrated = true;
                    }
                    partRulesMap[p.id] = list;
                } else {
                    partRulesMap[p.id] = JSON.parse(JSON.stringify(defs));
                }
            });

            if (migrated && rawSaved) {
                try {
                    localStorage.setItem(STORAGE_RULES_KEY, JSON.stringify(partRulesMap));
                    localStorage.setItem(STORAGE_RULES_VER_KEY, String(DEFAULT_RULES_VERSION));
                } catch (e) {}
            } else if (savedVer < DEFAULT_RULES_VERSION) {
                try { localStorage.setItem(STORAGE_RULES_VER_KEY, String(DEFAULT_RULES_VERSION)); } catch (e) {}
            }
        } catch (e) {
            PARTS.forEach(p => {
                partRulesMap[p.id] = JSON.parse(JSON.stringify(DEFAULT_PART_RULES[p.id] || []));
            });
        }

        try {
            overridesMap = JSON.parse(localStorage.getItem(STORAGE_OVERRIDES_KEY) || '{}') || {};
        } catch (e) {
            overridesMap = {};
        }

        try {
            customHolidaysMap = JSON.parse(localStorage.getItem(STORAGE_HOLIDAYS_KEY) || '{}') || {};
        } catch (e) {
            customHolidaysMap = {};
        }

        try {
            emailConfig = normalizeEmailConfig(JSON.parse(localStorage.getItem(STORAGE_EMAIL_CONFIG_KEY) || 'null'));
        } catch (e) {
            emailConfig = normalizeEmailConfig(null);
        }

        return { partRulesMap, overridesMap, customHolidaysMap, emailConfig };
    }

    function getHolidaysForYear(year, customHolidaysMap) {
        const map = {};
        Object.keys(FIXED_SOLAR_HOLIDAYS).forEach(mmdd => {
            map[`${year}-${mmdd}`] = FIXED_SOLAR_HOLIDAYS[mmdd];
        });
        const varMap = KR_VARIABLE_HOLIDAYS[year] || {};
        Object.keys(varMap).forEach(mmdd => {
            map[`${year}-${mmdd}`] = varMap[mmdd];
        });
        if (customHolidaysMap) {
            Object.keys(customHolidaysMap).forEach(iso => {
                if (iso.startsWith(`${year}-`)) {
                    map[iso] = customHolidaysMap[iso];
                }
            });
        }
        return map;
    }

    function isNonWorkingDay(year, month, day, holidayMap) {
        const d = new Date(year, month - 1, day);
        const wd = d.getDay();
        if (wd === 0 || wd === 6) return true;
        const iso = `${year}-${pad2(month)}-${pad2(day)}`;
        return Boolean(holidayMap && holidayMap[iso]);
    }

    function shiftToWorkdayInMonth(year, month, day, dir, holidayMap) {
        const maxDay = getDaysInMonth(year, month);
        const target = Math.max(1, Math.min(maxDay, day));
        if (!isNonWorkingDay(year, month, target, holidayMap)) return target;

        if (dir === 'smart_tue') {
            if (target - 1 >= 1 && !isNonWorkingDay(year, month, target - 1, holidayMap)) return target - 1;
            for (let step = 1; step <= 7; step++) {
                if (target + step <= maxDay && !isNonWorkingDay(year, month, target + step, holidayMap)) return target + step;
            }
            for (let step = 2; step <= 7; step++) {
                if (target - step >= 1 && !isNonWorkingDay(year, month, target - step, holidayMap)) return target - step;
            }
            return target;
        }

        const primarySign = dir === 'prev' ? -1 : 1;
        for (let step = 1; step <= 10; step++) {
            const cand = target + primarySign * step;
            if (cand >= 1 && cand <= maxDay && !isNonWorkingDay(year, month, cand, holidayMap)) return cand;
        }
        for (let step = 1; step <= 10; step++) {
            const cand = target - primarySign * step;
            if (cand >= 1 && cand <= maxDay && !isNonWorkingDay(year, month, cand, holidayMap)) return cand;
        }
        return target;
    }

    function getMonthWeekdayDates(year, month, weekday) {
        const maxDay = getDaysInMonth(year, month);
        const list = [];
        for (let d = 1; d <= maxDay; d++) {
            if (new Date(year, month - 1, d).getDay() === weekday) list.push(d);
        }
        return list;
    }

    function getNthWeekdayInMonth(year, month, n, weekday, holidayMap, shiftDir) {
        const dates = getMonthWeekdayDates(year, month, weekday);
        if (dates.length === 0) return null;
        const rawDay = n === 'last'
            ? dates[dates.length - 1]
            : dates[Math.min(dates.length - 1, Math.max(0, Number(n) - 1))];
        const dir = shiftDir || (weekday >= 4 ? 'prev' : 'next');
        return shiftToWorkdayInMonth(year, month, rawDay, dir, holidayMap);
    }

    function computeAutoMarksForRule(rule, year, month, holidayMap) {
        const marks = {};
        const maxDay = getDaysInMonth(year, month);
        const addMark = (day, kind) => {
            if (!day || day < 1 || day > maxDay) return;
            if (!marks[day] || marks[day] === 'solid') {
                marks[day] = kind;
            }
        };

        const type = rule.type;

        if (type === 'weekly') {
            const dates = getMonthWeekdayDates(year, month, rule.weekday);
            dates.forEach(d => {
                const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'next', holidayMap);
                addMark(shifted, 'solid');
            });
        } else if (type === 'weekly_plus_monthly') {
            const dates = getMonthWeekdayDates(year, month, rule.weekday);
            dates.forEach(d => {
                const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'smart_tue', holidayMap);
                addMark(shifted, 'solid');
            });
            const mDay = getNthWeekdayInMonth(year, month, rule.monthlyWeek || 2, rule.monthlyWeekday || 3, holidayMap, 'next');
            addMark(mDay, 'monthly');
        } else if (type === 'weekly_seasonal_wd') {
            const isWinter = (rule.winterMonths || [1, 11, 12]).includes(month);
            const wd = isWinter ? (rule.winterWeekday || 5) : (rule.weekday || 4);
            const dates = getMonthWeekdayDates(year, month, wd);
            dates.forEach(d => {
                const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'prev', holidayMap);
                addMark(shifted, 'solid');
            });
        } else if (type === 'weekly_last_monthly') {
            const dates = getMonthWeekdayDates(year, month, rule.weekday || 5);
            dates.forEach((d, idx) => {
                const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'prev', holidayMap);
                addMark(shifted, idx === dates.length - 1 ? 'monthly' : 'solid');
            });
        } else if (type === 'summer_weekly_else_monthly') {
            const isSummer = (rule.summerMonths || [5, 6, 7, 8, 9]).includes(month);
            if (isSummer) {
                const dates = getMonthWeekdayDates(year, month, rule.summerWeekday || 4);
                dates.forEach(d => {
                    const shifted = shiftToWorkdayInMonth(year, month, d, 'prev', holidayMap);
                    addMark(shifted, 'solid');
                });
            } else {
                const mDay = getNthWeekdayInMonth(year, month, rule.offWeek || 1, rule.offWeekday || 1, holidayMap, 'next');
                addMark(mDay, 'monthly');
            }
        } else if (type === 'winter_weekly') {
            const isWinter = (rule.winterMonths || [11, 12, 1, 2]).includes(month);
            if (isWinter) {
                const wd = (month === 2 && rule.febWeekday) ? rule.febWeekday : (rule.weekday || 4);
                const dates = getMonthWeekdayDates(year, month, wd);
                dates.forEach(d => {
                    const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'prev', holidayMap);
                    addMark(shifted, 'solid');
                });
            }
        } else if (type === 'winter_weekly_else_monthly') {
            const isWinter = (rule.winterMonths || [11, 12, 1, 2]).includes(month);
            if (isWinter) {
                const wd = (month === 2 && rule.febWeekday) ? rule.febWeekday : (rule.weekday || 4);
                const dates = getMonthWeekdayDates(year, month, wd);
                dates.forEach(d => {
                    const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'prev', holidayMap);
                    addMark(shifted, 'solid');
                });
            } else {
                const mDay = getNthWeekdayInMonth(year, month, rule.offWeek || 1, rule.offWeekday || 1, holidayMap, 'next');
                addMark(mDay, 'monthly');
            }
        } else if (type === 'monthly_nth') {
            const wd = rule.weekday || 3;
            const mDay = getNthWeekdayInMonth(year, month, rule.week || 1, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev'));
            addMark(mDay, 'monthly');
        } else if (type === 'monthly_selected_months') {
            const targetMonths = rule.months || [1, 2, 3, 4, 6, 7, 9, 10];
            if (targetMonths.includes(month)) {
                const wd = rule.weekday || 3;
                const mDay = getNthWeekdayInMonth(year, month, rule.week || 3, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev'));
                addMark(mDay, 'monthly');
            }
        } else if (type === 'monthly_last') {
            const wd = rule.weekday || 4;
            const mDay = getNthWeekdayInMonth(year, month, 'last', wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev'));
            addMark(mDay, 'monthly');
        } else if (type === 'quarterly' || type === 'quarterly_25811' || type === 'quarterly_36912') {
            const qMonths = rule.months || (type === 'quarterly_36912' ? [3, 6, 9, 12] : [2, 5, 8, 11]);
            if (qMonths.includes(month)) {
                const wd = rule.weekday || 4;
                const qDay = getNthWeekdayInMonth(year, month, rule.week || 1, wd, holidayMap, rule.shiftDir || (wd <= 2 ? 'next' : 'prev'));
                addMark(qDay, 'quarterly');
            }
        } else if (type === 'monthly_last_plus_quarter') {
            const isQ = (rule.quarterMonths || [3, 6, 9, 12]).includes(month);
            const d = getNthWeekdayInMonth(year, month, 'last', rule.weekday || 4, holidayMap, 'prev');
            addMark(d, isQ ? 'quarterly' : 'monthly');
        } else if (type === 'biweekly') {
            const anchorParts = String(rule.anchorDate || '2026-01-12').split('-').map(Number);
            const anchorMs = Date.UTC(anchorParts[0], anchorParts[1] - 1, anchorParts[2]);
            for (let d = 1; d <= maxDay; d++) {
                const curMs = Date.UTC(year, month - 1, d);
                const diffDays = Math.round((curMs - anchorMs) / 86400000);
                if (diffDays % 14 === 0) {
                    const shifted = shiftToWorkdayInMonth(year, month, d, rule.shiftDir || 'next', holidayMap);
                    addMark(shifted, 'solid');
                }
            }
        }

        return marks;
    }

    function getOverrideKey(partId, year, month, ruleId, day) {
        return `${partId}::${year}-${pad2(month)}::${ruleId}::${day}`;
    }

    function getMarkLabel(val) {
        if (val === 'solid') return '주간·정기';
        if (val === 'monthly') return '월간';
        if (val === 'quarterly') return '분기';
        return '';
    }

    function getCycleIdForMark(val) {
        if (val === 'monthly') return 'monthly';
        if (val === 'quarterly') return 'quarterly';
        return 'weekly';
    }

    function getEffectiveMonthMatrix(partId, year, month, stateArg) {
        const state = stateArg || loadPersistedState();
        const rules = (state.partRulesMap && state.partRulesMap[partId]) || [];
        const overridesMap = state.overridesMap || {};
        const holidayMap = getHolidaysForYear(year, state.customHolidaysMap || {});
        const maxDay = getDaysInMonth(year, month);
        let totalMarks = 0;
        let manualCount = 0;
        const dailyCounts = new Array(maxDay + 1).fill(0);
        const quarterlyNames = [];

        const rows = rules.map((rule) => {
            const autoMarks = computeAutoMarksForRule(rule, year, month, holidayMap);
            const cells = {};
            let hasQ = false;

            for (let d = 1; d <= maxDay; d++) {
                const autoVal = autoMarks[d] || '';
                const oKey = getOverrideKey(partId, year, month, rule.id, d);
                const hasOverride = Object.prototype.hasOwnProperty.call(overridesMap, oKey);
                const ovVal = hasOverride ? overridesMap[oKey] : null;

                let finalVal = autoVal;
                let isManual = false;
                let removedAuto = false;

                if (hasOverride) {
                    isManual = true;
                    manualCount++;
                    if (ovVal === 'off') {
                        finalVal = '';
                        if (autoVal) removedAuto = true;
                    } else {
                        finalVal = ovVal;
                    }
                }

                if (finalVal) {
                    totalMarks++;
                    dailyCounts[d]++;
                    if (finalVal === 'quarterly') hasQ = true;
                }
                cells[d] = { val: finalVal, autoVal, isManual, removedAuto };
            }

            if (hasQ) {
                const cleanName = rule.name.replace(/\s*\([^)]*\)\s*/g, '').trim();
                if (cleanName) quarterlyNames.push(cleanName);
            }

            return { rule, cells };
        });

        const monthHolidays = [];
        for (let d = 1; d <= maxDay; d++) {
            const iso = `${year}-${pad2(month)}-${pad2(d)}`;
            if (holidayMap[iso]) {
                monthHolidays.push({ day: d, iso, name: holidayMap[iso] });
            }
        }

        return { rows, maxDay, holidayMap, monthHolidays, totalMarks, manualCount, dailyCounts, quarterlyNames };
    }

    /**
     * 특정 날짜(기본: 오늘) 기준으로 해당 파트의 금일 예정 항목 · 이번 주(월~금) 일정 · 다음 예정일을 요약 반환
     */
    function getDateAndWeekSummary(partId, targetDate) {
        const state = loadPersistedState();
        const rules = (state.partRulesMap && state.partRulesMap[partId]) || [];
        const base = targetDate instanceof Date ? new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate()) : new Date();
        const realToday = new Date();
        const realTodayIso = `${realToday.getFullYear()}-${pad2(realToday.getMonth() + 1)}-${pad2(realToday.getDate())}`;

        const matrixCache = {};
        const getMatrix = (y, m) => {
            const k = `${y}-${pad2(m)}`;
            if (!matrixCache[k]) {
                matrixCache[k] = getEffectiveMonthMatrix(partId, y, m, state);
            }
            return matrixCache[k];
        };

        const getItemsForDate = (dt) => {
            const y = dt.getFullYear();
            const m = dt.getMonth() + 1;
            const d = dt.getDate();
            const mat = getMatrix(y, m);
            const iso = `${y}-${pad2(m)}-${pad2(d)}`;
            const wdIdx = dt.getDay();
            const items = [];
            mat.rows.forEach(row => {
                const c = row.cells[d];
                if (c && c.val) {
                    items.push({
                        ruleId: row.rule.id,
                        name: row.rule.name,
                        desc: row.rule.desc || '',
                        val: c.val,
                        markLabel: getMarkLabel(c.val),
                        cycleId: getCycleIdForMark(c.val),
                        isManual: Boolean(c.isManual)
                    });
                }
            });
            return {
                year: y,
                month: m,
                day: d,
                iso,
                weekdayIdx: wdIdx,
                weekdayKo: WEEKDAYS_KO[wdIdx],
                holidayName: mat.holidayMap[iso] || '',
                isWeekend: wdIdx === 0 || wdIdx === 6,
                isToday: iso === realTodayIso,
                items
            };
        };

        const dayInfo = getItemsForDate(base);

        // base가 속한 주의 월~금(5일) 구성 (일요일이면 직전 월요일 기준, 토요일도 해당 주 월요일 기준)
        const wd = base.getDay();
        const diffToMon = wd === 0 ? -6 : (1 - wd);
        const monday = new Date(base.getFullYear(), base.getMonth(), base.getDate() + diffToMon);
        const weekDays = [];
        for (let i = 0; i < 5; i++) {
            const dt = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + i);
            const info = getItemsForDate(dt);
            info.isSelected = info.iso === dayInfo.iso;
            weekDays.push(info);
        }

        // 선택일에 예정이 없을 때 가장 가까운 다음 예정일 탐색 (최대 14일)
        let nextScheduled = null;
        if (rules.length > 0 && dayInfo.items.length === 0) {
            for (let step = 1; step <= 14; step++) {
                const dt = new Date(base.getFullYear(), base.getMonth(), base.getDate() + step);
                const info = getItemsForDate(dt);
                if (info.items.length > 0) {
                    nextScheduled = info;
                    break;
                }
            }
        }

        return {
            hasRules: rules.length > 0,
            ruleCount: rules.length,
            dayInfo,
            weekDays,
            nextScheduled
        };
    }

    function saveLocalState(state) {
        if (!state) return;
        try {
            if (state.partRulesMap) {
                localStorage.setItem(STORAGE_RULES_KEY, JSON.stringify(state.partRulesMap));
                localStorage.setItem(STORAGE_RULES_VER_KEY, String(DEFAULT_RULES_VERSION));
            }
            if (state.overridesMap) {
                localStorage.setItem(STORAGE_OVERRIDES_KEY, JSON.stringify(state.overridesMap));
            }
            if (state.customHolidaysMap) {
                localStorage.setItem(STORAGE_HOLIDAYS_KEY, JSON.stringify(state.customHolidaysMap));
            }
            if (state.emailConfig) {
                localStorage.setItem(STORAGE_EMAIL_CONFIG_KEY, JSON.stringify(normalizeEmailConfig(state.emailConfig)));
            }
        } catch (e) {}
    }

    function mergeRulesWithDefaults(rawRulesMap, savedVer) {
        const merged = {};
        const src = (rawRulesMap && typeof rawRulesMap === 'object') ? rawRulesMap : {};
        const ver = Number(savedVer || 0);
        let didMigrate = false;

        PARTS.forEach(p => {
            const defs = DEFAULT_PART_RULES[p.id] || [];
            if (Array.isArray(src[p.id])) {
                let list = src[p.id];
                if (ver < DEFAULT_RULES_VERSION && defs.length > 0) {
                    const existingMap = new Map();
                    list.forEach(r => { if (r && r.id) existingMap.set(r.id, r); });
                    const nextList = [];
                    const usedIds = new Set();
                    defs.forEach(defRule => {
                        if (existingMap.has(defRule.id)) {
                            nextList.push(existingMap.get(defRule.id));
                        } else {
                            nextList.push(JSON.parse(JSON.stringify(defRule)));
                        }
                        usedIds.add(defRule.id);
                    });
                    list.forEach(r => {
                        if (r && (!r.id || !usedIds.has(r.id))) {
                            nextList.push(r);
                        }
                    });
                    list = nextList;
                    didMigrate = true;
                }
                merged[p.id] = list;
            } else {
                merged[p.id] = JSON.parse(JSON.stringify(defs));
                if (defs.length > 0) didMigrate = true;
            }
        });

        return { partRulesMap: merged, didMigrate };
    }

    let serverSaveTimer = null;
    let pendingServerPayload = null;
    let pendingStatusCb = null;
    let isServerSavingNow = false;

    async function fetchServerState() {
        try {
            const url = `${GAS_WEB_APP_URL}?action=getScheduleState&t=${Date.now()}`;
            const res = await fetch(url, { cache: 'no-store' });
            if (!res.ok) return { synced: false, reason: 'http_' + res.status };
            const data = await res.json();
            if (!data || data.success === false || data.isScheduleState !== true) {
                return { synced: false, reason: 'not_deployed' };
            }

            if (!data.hasServerData) {
                return {
                    synced: true,
                    hasServerData: false,
                    state: loadPersistedState(),
                    triggerActive: Boolean(data.triggerActive),
                    updatedAt: ''
                };
            }

            const mergedRes = mergeRulesWithDefaults(data.partRulesMap, data.rulesVersion);
            const nextState = {
                partRulesMap: mergedRes.partRulesMap,
                overridesMap: (data.overridesMap && typeof data.overridesMap === 'object') ? data.overridesMap : {},
                customHolidaysMap: (data.customHolidaysMap && typeof data.customHolidaysMap === 'object') ? data.customHolidaysMap : {},
                emailConfig: normalizeEmailConfig(data.emailConfig)
            };
            saveLocalState(nextState);

            return {
                synced: true,
                hasServerData: true,
                didMigrate: mergedRes.didMigrate,
                state: nextState,
                triggerActive: Boolean(data.triggerActive),
                updatedAt: data.updatedAt || ''
            };
        } catch (err) {
            return { synced: false, reason: 'network_error', error: String(err) };
        }
    }

    async function pushServerState(state, opts) {
        try {
            const payload = {
                action: 'saveScheduleState',
                partRulesMap: state.partRulesMap || {},
                overridesMap: state.overridesMap || {},
                customHolidaysMap: state.customHolidaysMap || {},
                rulesVersion: DEFAULT_RULES_VERSION
            };
            if (state.emailConfig) {
                payload.emailConfig = normalizeEmailConfig(state.emailConfig);
            }
            if (opts && opts.syncTrigger) {
                payload.syncTrigger = true;
            }
            const res = await fetch(GAS_WEB_APP_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify(payload)
            });
            if (!res.ok) return { synced: false, reason: 'http_' + res.status };
            const data = await res.json();
            if (!data || data.success === false || data.isScheduleState !== true) {
                return { synced: false, reason: (data && data.error) || 'not_deployed' };
            }
            return {
                synced: true,
                updatedAt: data.updatedAt || '',
                triggerActive: Boolean(data.triggerActive),
                triggerNotice: data.triggerNotice || '',
                emailConfig: data.emailConfig ? normalizeEmailConfig(data.emailConfig) : undefined
            };
        } catch (err) {
            return { synced: false, reason: 'network_error', error: String(err) };
        }
    }

    async function previewOverdueAlerts(payload) {
        try {
            const res = await fetch(GAS_WEB_APP_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify(Object.assign({ action: 'previewOverdueAlerts' }, payload || {}))
            });
            if (!res.ok) return { success: false, reason: 'http_' + res.status };
            const data = await res.json();
            if (!data || data.isScheduleAlert !== true) {
                return { success: false, reason: 'not_deployed', error: 'Apps Script를 최신 버전으로 재배포해 주세요.' };
            }
            return data;
        } catch (err) {
            return { success: false, reason: 'network_error', error: String(err) };
        }
    }

    async function sendTestOverdueEmail(payload) {
        try {
            const res = await fetch(GAS_WEB_APP_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify(Object.assign({ action: 'sendTestOverdueEmail' }, payload || {}))
            });
            if (!res.ok) return { success: false, reason: 'http_' + res.status };
            const data = await res.json();
            if (!data || data.isScheduleAlert !== true) {
                return { success: false, reason: 'not_deployed', error: 'Apps Script를 최신 버전으로 재배포해 주세요.' };
            }
            return data;
        } catch (err) {
            return { success: false, reason: 'network_error', error: String(err) };
        }
    }

    function scheduleServerSave(state, onStatusChange) {
        saveLocalState(state);
        pendingServerPayload = {
            partRulesMap: JSON.parse(JSON.stringify(state.partRulesMap || {})),
            overridesMap: JSON.parse(JSON.stringify(state.overridesMap || {})),
            customHolidaysMap: JSON.parse(JSON.stringify(state.customHolidaysMap || {})),
            emailConfig: state.emailConfig ? normalizeEmailConfig(state.emailConfig) : undefined
        };
        if (typeof onStatusChange === 'function') pendingStatusCb = onStatusChange;
        if (pendingStatusCb) pendingStatusCb('saving');

        clearTimeout(serverSaveTimer);
        serverSaveTimer = setTimeout(async () => {
            if (isServerSavingNow) {
                scheduleServerSave(pendingServerPayload, pendingStatusCb);
                return;
            }
            const toSend = pendingServerPayload;
            const cb = pendingStatusCb;
            pendingServerPayload = null;
            if (!toSend) return;

            isServerSavingNow = true;
            const result = await pushServerState(toSend);
            isServerSavingNow = false;

            if (pendingServerPayload) {
                scheduleServerSave(pendingServerPayload, cb);
                return;
            }
            if (cb) {
                cb(result.synced ? 'saved' : 'error', result);
            }
        }, 550);
    }

    global.OnePlantScheduleEngine = {
        STORAGE_RULES_KEY,
        STORAGE_RULES_VER_KEY,
        DEFAULT_RULES_VERSION,
        STORAGE_OVERRIDES_KEY,
        STORAGE_HOLIDAYS_KEY,
        STORAGE_EMAIL_CONFIG_KEY,
        GAS_WEB_APP_URL,
        PARTS,
        WEEKDAYS_KO,
        DEFAULT_PART_RULES,
        KR_VARIABLE_HOLIDAYS,
        FIXED_SOLAR_HOLIDAYS,
        pad2,
        getDaysInMonth,
        normalizeEmailConfig,
        loadPersistedState,
        saveLocalState,
        fetchServerState,
        pushServerState,
        scheduleServerSave,
        previewOverdueAlerts,
        sendTestOverdueEmail,
        getHolidaysForYear,
        isNonWorkingDay,
        shiftToWorkdayInMonth,
        getMonthWeekdayDates,
        getNthWeekdayInMonth,
        computeAutoMarksForRule,
        getOverrideKey,
        getMarkLabel,
        getCycleIdForMark,
        getEffectiveMonthMatrix,
        getDateAndWeekSummary
    };
})(window);
