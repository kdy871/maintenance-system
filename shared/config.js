/**
 * ONE PLANT 발전소 설비 통합 관리 시스템 - 중앙 공통 설정
 * 모든 기존 Google Apps Script URL 및 localStorage 캐시 키를 100% 호환 유지합니다.
 */
(function (global) {
  const WORK_ORDER_DEPTS = [
    {
      id: 'turbine',
      name: '터빈전기과',
      shortName: '터빈',
      color: '#6366f1',
      url: 'https://script.google.com/macros/s/AKfycbxWHz_YXzcB1GK_2nuDrsoj0utHHKzuIOBxOwGb7GEDEf4d29yO5Sghia6H60g9kHDKUA/exec',
      cacheKey: 'task_data_cache',
      logoCacheKey: 'logo_data_cache',
      page: './work-orders/index.html'
    },
    {
      id: 'boiler',
      name: '보일러전기과',
      shortName: '보일러',
      color: '#f97316',
      url: 'https://script.google.com/macros/s/AKfycbztiL9SS1UnMbM00yKfiDLnNkLNjmAGCP1vwDs0mcjUohp9lgDy9NB9z47SvulvIeuGFQ/exec',
      cacheKey: 'task_data_cache_boiler',
      logoCacheKey: 'logo_data_cache_boiler',
      page: './work-orders/boiler.html'
    },
    {
      id: 'power',
      name: '전력기기과',
      shortName: '전력',
      color: '#3b82f6',
      url: 'https://script.google.com/macros/s/AKfycbwJJQj2kHIXFm4yjlV5hTQbNShlZ1lwVYZC37mXHOxnT_W5SHztcUkY9yEv-tNZnana/exec',
      cacheKey: 'task_data_cache_power',
      logoCacheKey: 'logo_data_cache_power',
      page: './work-orders/power.html'
    },
    {
      id: 'electronics',
      name: '전자회로과',
      shortName: '전자',
      color: '#a855f7',
      url: 'https://script.google.com/macros/s/AKfycbwsP64-5IFbT8aqGm8sGqG4xbzJVX8lEhMS23coatKlcTlpgiwlw5xpU5Q1i4cQbCmU/exec',
      cacheKey: 'task_data_cache_electronics',
      logoCacheKey: 'logo_data_cache_electronics',
      page: './work-orders/electronics.html'
    },
    {
      id: 'desulfurization',
      name: '탈황전기과',
      shortName: '탈황',
      color: '#10b981',
      url: 'https://script.google.com/macros/s/AKfycbyPvldzj-jHf2FP3NmyTCPCUV_P6v57FdxBPZEWGaNpfwTIKYfZkKYf13aWJEO0U72CZA/exec',
      cacheKey: 'task_data_cache_desulfurization',
      logoCacheKey: 'logo_data_cache_desulfurization',
      page: './work-orders/desulfurization.html'
    }
  ];

  global.ONEPLANT_CONFIG = {
    version: '2.0.0',
    workOrders: WORK_ORDER_DEPTS,
    endpoints: {
      brushStatus: 'https://script.google.com/macros/s/AKfycbyn5VaSQ0Fd21EgY5OcHQRPc7-oRpwQTiGzoaJlXnWeNCPPpM3CWUynSGPnjYKb5LO7jg/exec',
      sootBlower: 'https://script.google.com/macros/s/AKfycbwyJgKM4gfPmd3qHx7XuuazUENcOKMvQ_oBZ_6HpVOzV1WeHYMjbglkxSQ_pMB2BRno/exec',
      epManager: 'https://script.google.com/macros/s/AKfycbxgS2_Quh2MCxGAebBf9Uydp7gR1UpKGoHfq4lt40H8LXh9zmTRfpFaEGVHnlhEVmetRA/exec',
      preventiveInspection: 'https://script.google.com/macros/s/AKfycby5JI00cAiE2VLEvwDnlqBzoz6URpDkjvilPLRD7w7dvi2plk82cOav9GSAeGPEIN5taA/exec',
      dues: 'https://script.google.com/macros/s/AKfycbyh6D4uJpCMpUhO_g-DmF4d-qrHh8_U2NAvUTtinKgPYjybeSohrDMzwigP5qiW2r-31Q/exec'
    },
    cacheKeys: {
      brushStatus: 'brush_stats_cache',
      sootBlower: 'soot_blower_all_data',
      sootBlowerLegacy: 'sb_total_records_cache',
      epManager: 'ep_manager_cache',
      preventiveSummary: 'prev_insp_portal_summary',
      lastSyncAt: 'oneplant_last_sync_at'
    },
    epZones: ['ZONE 3-A', 'ZONE 3-B', 'ZONE 4-A', 'ZONE 4-B']
  };
})(window);
