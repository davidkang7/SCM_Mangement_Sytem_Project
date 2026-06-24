/**
 * SMS — SCM Monitoring System
 * Code.gs (Apps Script 백엔드)
 * Version: 2.0 — 다단계 BOM + 호환 자재 그룹 지원
 *
 * 구조:
 *   [1] CONFIG               설정값 (시트명, ID)
 *   [2] ENTRY POINT          doGet — Web App 진입점
 *   [3] DATA LAYER           Sheets 데이터 읽기 (5개 탭)
 *   [4] CALCULATION LAYER    재귀 계산 + 메모이제이션 + 순환 참조 검증
 *   [5] API LAYER            프론트엔드가 호출하는 함수
 *   [6] UTILITIES            날짜·타입 헬퍼
 *
 * v1.x 대비 변경:
 *   - 4개 탭 → 5개 탭 (Items 통합, Groups 신규)
 *   - 단순 반복문 → 재귀 함수 (calcAvailable)
 *   - 순환 참조 검증 (visited Set)
 *   - 메모이제이션 (cache)
 *   - 호환 그룹 처리
 *
 * 유지보수 원칙:
 *   - 새 계산 로직은 CALCULATION LAYER에 함수 추가
 *   - 새 탭은 CONFIG.SHEETS에 등록 + DATA LAYER에 read 함수
 *   - 새 화면용 데이터는 API LAYER에 함수 하나
 */


// ════════════════════════════════════════════════════════
// [1] CONFIG
// ════════════════════════════════════════════════════════

const CONFIG = {
  // 스프레드시트 ID — 배포 전 실제 ID로 교체
  SPREADSHEET_ID: '1vmFVqbfkv19ihpMbkcYPUVSHTD_7L8L4WFA3XL8qIJY',

  SHEETS: {
    ITEMS:     'Items',      // [v2 신규] 통합 마스터
    GROUPS:    'Groups',     // [v2 신규] 호환 자재 그룹
    BOM:       'BOM',        // [v2 변경] parent/child 구조
    INVENTORY: 'Inventory',
    INBOUND:   'Inbound',
  },

  HEADER_ROW: 4,
  DATA_START_ROW: 6,

  ITEM_TYPE: {
    FINISHED: 'finished',  // 완제품
    SEMI:     'semi',      // 반제품
    RAW:      'raw',       // 원자재
  },

  CHILD_TYPE: {
    ITEM:  'item',
    GROUP: 'group',
  },

  STATUS: {
    SCHEDULED: '예정',
    DONE:      '완료',
    DELAYED:   '지연',
  },
};


// ════════════════════════════════════════════════════════
// [2] ENTRY POINT
// ════════════════════════════════════════════════════════

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SMS v2.0 — 생산 가능 수량')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ════════════════════════════════════════════════════════
// [3] DATA LAYER — Sheets 데이터 읽기
// ════════════════════════════════════════════════════════

function _getSheet(name) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error(`시트 '${name}'을 찾을 수 없습니다.`);
  return sheet;
}

function _readSheet(sheetName) {
  const sheet = _getSheet(sheetName);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < CONFIG.DATA_START_ROW) return [];

  const headers = sheet.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol)
                       .getValues()[0]
                       .map(h => String(h || '').trim());

  const rows = sheet.getRange(CONFIG.DATA_START_ROW, 1,
                              lastRow - CONFIG.DATA_START_ROW + 1, lastCol)
                    .getValues();

  return rows
    .filter(row => String(row[0] || '').trim() !== '')
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { if (h) obj[h] = row[i]; });
      return obj;
    });
}

/** Items 탭 — 통합 마스터 (active=TRUE만) */
function readItems() {
  return _readSheet(CONFIG.SHEETS.ITEMS)
    .filter(r => toBool(r.active) === true)
    .map(r => ({
      item_code: toStr(r.item_code),
      item_name: toStr(r.item_name) || toStr(r.item_code),
      item_type: toStr(r.item_type).toLowerCase(),
      category:  toStr(r.category),
      unit:      toStr(r.unit),
      remarks:   toStr(r.remarks),
    }))
    .filter(r => r.item_code !== '');
}

/** Groups 탭 — 호환 자재 그룹 */
function readGroups() {
  return _readSheet(CONFIG.SHEETS.GROUPS).map(r => ({
    group_code:      toStr(r.group_code),
    group_name:      toStr(r.group_name) || toStr(r.group_code),
    member_code:     toStr(r.member_code),
    priority:        toNum(r.priority) || 1,
    conversion_rate: toNum(r.conversion_rate) || 1.0,
    remarks:         toStr(r.remarks),
  })).filter(r => r.group_code !== '' && r.member_code !== '');
}

/** BOM 탭 — 부모/자식 관계 */
function readBOM() {
  return _readSheet(CONFIG.SHEETS.BOM).map(r => ({
    parent_code:  toStr(r.parent_code),
    child_code:   toStr(r.child_code),
    child_type:   toStr(r.child_type).toLowerCase() || CONFIG.CHILD_TYPE.ITEM,
    qty_per_unit: toNum(r.qty_per_unit),
    remarks:      toStr(r.remarks),
  })).filter(r => r.parent_code !== '' && r.child_code !== '' && r.qty_per_unit > 0);
}

/** Inventory 탭 — 재고 (raw + semi) */
function readInventory() {
  return _readSheet(CONFIG.SHEETS.INVENTORY).map(r => ({
    item_code:     toStr(r.item_code),
    current_stock: toNum(r.current_stock),
    safety_stock:  toNum(r.safety_stock),
    last_updated:  toDate(r.last_updated),
    remarks:       toStr(r.remarks),
  })).filter(r => r.item_code !== '');
}

/** Inbound 탭 — 입고 일정 */
function readInbound() {
  const rows = _readSheet(CONFIG.SHEETS.INBOUND).map(r => ({
    item_code:    toStr(r.item_code),
    inbound_date: toDate(r.inbound_date),
    quantity:     toNum(r.quantity),
    status:       toStr(r.status) || CONFIG.STATUS.SCHEDULED,
    po_number:    toStr(r.po_number),
    supplier:     toStr(r.supplier),
    remarks:      toStr(r.remarks),
  })).filter(r => r.item_code !== '' && r.inbound_date !== '');

  rows.sort((a, b) => a.inbound_date.localeCompare(b.inbound_date));
  return rows;
}


// ════════════════════════════════════════════════════════
// [4] CALCULATION LAYER — 재귀 계산
// ════════════════════════════════════════════════════════
//
// 핵심 함수 calcAvailable()은 "이 item을 몇 개 가용한가?"를 답한다.
//   가용량 = 자기 재고 + 자식들로부터 추가 생산 가능한 수량
//
// 안정성: visited Set으로 순환 참조 차단
// 성능:   cache 객체로 메모이제이션 — 같은 itemCode는 1회만 계산

/**
 * 계산 컨텍스트 생성. 시뮬레이션 1회 단위로 새로 만든다.
 *
 * @param {Object} data - { items, groups, bom, inventoryMap }
 * @return {Object} ctx
 */
function makeContext(data) {
  return {
    items:    data.items,
    groups:   data.groups,
    bom:      data.bom,
    inventory: data.inventoryMap,  // { item_code: stock }
    visited:  new Set(),           // 현재 호출 경로의 방문 노드
    cache:    {},                  // 계산 결과 캐시
    // 인덱스 (조회 성능 최적화)
    _bomByParent: indexBomByParent(data.bom),
    _groupMembers: indexGroupMembers(data.groups),
    _itemTypeMap: indexItemType(data.items),
  };
}

/** BOM을 parent_code로 인덱싱 — 조회 O(1) */
function indexBomByParent(bom) {
  const map = {};
  bom.forEach(b => {
    if (!map[b.parent_code]) map[b.parent_code] = [];
    map[b.parent_code].push(b);
  });
  return map;
}

/** Groups를 group_code로 인덱싱 (priority 정렬) */
function indexGroupMembers(groups) {
  const map = {};
  groups.forEach(g => {
    if (!map[g.group_code]) map[g.group_code] = [];
    map[g.group_code].push(g);
  });
  Object.keys(map).forEach(code => {
    map[code].sort((a, b) => a.priority - b.priority);
  });
  return map;
}

/** Items의 item_type 빠른 조회 */
function indexItemType(items) {
  const map = {};
  items.forEach(it => { map[it.item_code] = it.item_type; });
  return map;
}

/**
 * "이 itemCode를 몇 개 가용한가?" — 핵심 재귀 함수.
 *
 * @param {string} itemCode
 * @param {Object} ctx - makeContext()로 생성
 * @return {number} 가용 수량
 * @throws {Error} 순환 참조 발견 시
 */
function calcAvailable(itemCode, ctx) {
  // ① 메모이제이션 — 이미 계산했으면 캐시 반환
  if (ctx.cache[itemCode] !== undefined) {
    return ctx.cache[itemCode];
  }

  // ② 순환 참조 검증
  if (ctx.visited.has(itemCode)) {
    throw new Error('순환 참조 감지: ' + Array.from(ctx.visited).join(' → ') + ' → ' + itemCode);
  }

  // ③ 현재 재고 조회 (없으면 0)
  const currentStock = ctx.inventory[itemCode] || 0;

  // ④ BOM에서 이 item의 자식들 조회
  const children = ctx._bomByParent[itemCode] || [];
  if (children.length === 0) {
    // 자식 없음 = 원자재 → 재고 그대로 반환
    ctx.cache[itemCode] = currentStock;
    return currentStock;
  }

  // ⑤ 재귀 호출 시 visited에 자기 자신 추가 (새 Set 생성)
  const nextVisited = new Set([...ctx.visited, itemCode]);
  const childCtx = Object.assign({}, ctx, { visited: nextVisited });

  // ⑥ 각 자식의 가용량으로 부모 생산 가능 수량 계산
  const producible = Math.min.apply(null, children.map(child => {
    let childAvail;

    if (child.child_type === CONFIG.CHILD_TYPE.GROUP) {
      // 그룹: 멤버들의 가용량 합산 (× conversion_rate)
      const members = ctx._groupMembers[child.child_code] || [];
      childAvail = members.reduce((sum, m) => {
        const memberAvail = calcAvailable(m.member_code, childCtx);
        return sum + (memberAvail * m.conversion_rate);
      }, 0);
    } else {
      // 일반 item: 재귀 호출 (반제품일 수 있음)
      childAvail = calcAvailable(child.child_code, childCtx);
    }

    return Math.floor(childAvail / child.qty_per_unit);
  }));

  // ⑦ 자기 재고 + 만들 수 있는 수량
  const result = currentStock + Math.max(0, producible);
  ctx.cache[itemCode] = result;
  return result;
}

/**
 * 여러 item을 동시에 생산할 때 자재 차감 계산.
 * 재고 객체를 매번 갱신하며 진행 (순서대로 차감).
 *
 * @param {Object} qtyMap - { item_code: qty }
 * @param {Object} ctx
 * @return {Object} { remainingInventory, consumption }
 */
function calcMultiConsumption(qtyMap, ctx) {
  // 재고 복사 (원본 보존)
  let remaining = Object.assign({}, ctx.inventory);
  const consumption = {};

  // 각 제품의 BOM을 펼쳐 원자재까지 차감
  Object.entries(qtyMap).forEach(([itemCode, qty]) => {
    if (qty <= 0) return;

    const flat = expandBomToRaw(itemCode, qty, ctx);
    Object.entries(flat).forEach(([rawCode, used]) => {
      remaining[rawCode] = (remaining[rawCode] || 0) - used;
      consumption[rawCode] = (consumption[rawCode] || 0) + used;
    });
  });

  return { remainingInventory: remaining, consumption: consumption };
}

/**
 * BOM 트리를 펼쳐 "이 item을 N개 만들 때 각 원자재가 얼마나 필요한가" 산출.
 * 그룹은 priority 순으로 멤버 자재를 소진.
 *
 * @return {Object} { rawItemCode: requiredQty }
 */
function expandBomToRaw(itemCode, qty, ctx) {
  const result = {};

  function recurse(code, amount, visited) {
    if (visited.has(code)) {
      throw new Error('순환 참조 감지 (펼치기): ' + code);
    }
    const nextVisited = new Set([...visited, code]);

    const children = ctx._bomByParent[code] || [];
    const itemType = ctx._itemTypeMap[code];

    // 잎 노드(원자재) 또는 자식 없음 → 그대로 누적
    if (children.length === 0) {
      result[code] = (result[code] || 0) + amount;
      return;
    }

    // 자식 펼치기
    children.forEach(child => {
      const needed = child.qty_per_unit * amount;

      if (child.child_type === CONFIG.CHILD_TYPE.GROUP) {
        // 그룹: priority 순으로 멤버 자재 소진
        consumeGroup(child.child_code, needed, ctx, result);
      } else {
        // 일반 item: 재귀
        recurse(child.child_code, needed, nextVisited);
      }
    });
  }

  recurse(itemCode, qty, new Set());
  return result;
}

/**
 * 그룹 자재를 priority 순으로 소진.
 * 첫 번째 멤버 재고에서 가능한 만큼 소진하고, 부족분은 다음 멤버에서.
 */
function consumeGroup(groupCode, needed, ctx, result) {
  const members = ctx._groupMembers[groupCode] || [];
  let remaining = needed;

  for (const m of members) {
    if (remaining <= 0) break;

    const memberAvail = ctx.inventory[m.member_code] || 0;
    const consumeFromThis = Math.min(remaining, memberAvail / m.conversion_rate);

    if (consumeFromThis > 0) {
      result[m.member_code] = (result[m.member_code] || 0)
                            + consumeFromThis * m.conversion_rate;
      remaining -= consumeFromThis;
    }
  }

  // 부족분이 있으면 priority 1 멤버에 누적 (UI에서 부족 표시 위해)
  if (remaining > 0 && members.length > 0) {
    const first = members[0];
    result[first.member_code] = (result[first.member_code] || 0)
                              + remaining * first.conversion_rate;
  }
}

/**
 * BOM 무결성 검증 — 시스템 시작 시 1회 실행.
 * 순환 참조, 미존재 참조, 잘못된 type을 모두 검사.
 *
 * @return {Array<string>} 오류 메시지 배열 (빈 배열이면 정상)
 */
function validateBOM(items, groups, bom, inventory) {
  const errors = [];

  const itemCodes  = new Set(items.map(it => it.item_code));
  const groupCodes = new Set(groups.map(g => g.group_code));
  const itemTypeMap = indexItemType(items);

  // 1. BOM의 parent_code는 Items에 존재 + raw 아님
  bom.forEach(b => {
    if (!itemCodes.has(b.parent_code)) {
      errors.push(`BOM parent_code '${b.parent_code}'가 Items에 없습니다`);
    } else if (itemTypeMap[b.parent_code] === CONFIG.ITEM_TYPE.RAW) {
      errors.push(`BOM parent_code '${b.parent_code}'가 raw 타입입니다 (raw는 부모가 될 수 없음)`);
    }
  });

  // 2. BOM의 child_code 검증
  bom.forEach(b => {
    if (b.child_type === CONFIG.CHILD_TYPE.GROUP) {
      if (!groupCodes.has(b.child_code)) {
        errors.push(`BOM child_code '${b.child_code}' (group)가 Groups에 없습니다`);
      }
    } else {
      if (!itemCodes.has(b.child_code)) {
        errors.push(`BOM child_code '${b.child_code}' (item)가 Items에 없습니다`);
      }
    }
  });

  // 3. Groups의 member_code는 Items에 존재
  groups.forEach(g => {
    if (!itemCodes.has(g.member_code)) {
      errors.push(`Group '${g.group_code}'의 member '${g.member_code}'가 Items에 없습니다`);
    }
  });

  // 4. Inventory의 item_code는 Items에 존재 + raw/semi
  inventory.forEach(inv => {
    if (!itemCodes.has(inv.item_code)) {
      errors.push(`Inventory item_code '${inv.item_code}'가 Items에 없습니다`);
    } else {
      const t = itemTypeMap[inv.item_code];
      if (t !== CONFIG.ITEM_TYPE.RAW && t !== CONFIG.ITEM_TYPE.SEMI) {
        errors.push(`Inventory item_code '${inv.item_code}'의 type='${t}' (raw/semi만 가능)`);
      }
    }
  });

  // 5. 순환 참조 검사 — 모든 finished/semi에 대해 calcAvailable 시뮬레이션
  const dummyInventory = {};
  items.forEach(it => { dummyInventory[it.item_code] = 0; });
  const ctx = makeContext({
    items: items, groups: groups, bom: bom, inventoryMap: dummyInventory
  });

  items.filter(it => it.item_type !== CONFIG.ITEM_TYPE.RAW).forEach(it => {
    try {
      // 새 cache·visited로 시뮬레이션
      const testCtx = Object.assign({}, ctx, { visited: new Set(), cache: {} });
      calcAvailable(it.item_code, testCtx);
    } catch (e) {
      errors.push(`${it.item_code}: ${e.message}`);
    }
  });

  return errors;
}

/** Inventory 배열 → { item_code: current_stock } 맵 */
function inventoryToMap(inventoryList) {
  const map = {};
  inventoryList.forEach(it => { map[it.item_code] = it.current_stock; });
  return map;
}

/** 입고 항목의 지연 유형 판정 [v1.3 호환] */
function getDelayType(inbound, todayISO) {
  if (inbound.status === CONFIG.STATUS.DELAYED) return 'explicit';
  if (inbound.status === CONFIG.STATUS.SCHEDULED && inbound.inbound_date < todayISO) return 'auto';
  return null;
}

/** 자재 재고 상태 판정 */
function getStockStatus(currentStock, safetyStock) {
  if (currentStock < safetyStock) return 'short';
  if (safetyStock > 0 && currentStock < safetyStock * 1.5) return 'warn';
  return 'ok';
}


// ════════════════════════════════════════════════════════
// [5] API LAYER — 프론트엔드가 호출하는 함수
// ════════════════════════════════════════════════════════

/**
 * 초기 로딩용 — 5개 탭 데이터 + 무결성 검증 결과 반환.
 */
function getInitialData() {
  try {
    const items     = readItems();
    const groups    = readGroups();
    const bom       = readBOM();
    const inventory = readInventory();
    const inbound   = readInbound();

    // 무결성 검증
    const validationErrors = validateBOM(items, groups, bom, inventory);

    return {
      ok: true,
      items: items,
      groups: groups,
      bom: bom,
      inventory: inventory,
      inbound: inbound,
      today: getTodayISO(),
      validation: {
        ok: validationErrors.length === 0,
        errors: validationErrors,
      },
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/**
 * 단일 시뮬레이터 결과 계산.
 *   prodCode: 생산 제품 (finished)
 *   qty: 생산 수량
 *   targetCode: 대상 제품
 */
function calcSingle(prodCode, qty, targetCode) {
  try {
    qty = toNum(qty);
    const items     = readItems();
    const groups    = readGroups();
    const bom       = readBOM();
    const inventory = readInventory();
    const inbound   = readInbound();
    const invMap    = inventoryToMap(inventory);

    const ctx = makeContext({ items: items, groups: groups, bom: bom, inventoryMap: invMap });

    // 1. 생산 제품 가용량 (시뮬레이션 전)
    const prodAvailable = calcAvailable(prodCode, Object.assign({}, ctx, { visited: new Set(), cache: {} }));

    // 2. 대상 생산 후 잔여 재고
    let consumption = {};
    if (qty > 0) {
      const flat = expandBomToRaw(prodCode, qty, ctx);
      consumption = flat;
    }
    const remInv = Object.assign({}, invMap);
    Object.entries(consumption).forEach(([code, used]) => {
      remInv[code] = (remInv[code] || 0) - used;
    });

    // 3. 대상 제품 가능 수량 (잔여 재고 기준)
    let targetMax = 0;
    let afterInbound = 0;
    let bottleneckInbound = [];

    if (targetCode) {
      const remCtx = makeContext({
        items: items, groups: groups, bom: bom, inventoryMap: remInv
      });
      targetMax = calcAvailable(targetCode, Object.assign({}, remCtx, { visited: new Set(), cache: {} }));

      // 입고 후 가능 — 병목 자재 식별 + 입고 합산
      const inbResult = calcAfterInboundV2(targetCode, remInv, inbound, items, groups, bom);
      afterInbound = inbResult.addable;
      bottleneckInbound = inbResult.bottlenecks;
    }

    // 4. BOM 충족 현황 (1단계만 — 직접 자식)
    const bomStatus = (ctx._bomByParent[prodCode] || []).map(b => {
      const required = b.qty_per_unit * qty;
      let stock = 0;
      let displayName = b.child_code;

      if (b.child_type === CONFIG.CHILD_TYPE.GROUP) {
        const members = ctx._groupMembers[b.child_code] || [];
        stock = members.reduce((s, m) => s + ((invMap[m.member_code] || 0) * m.conversion_rate), 0);
        const grpItem = groups.find(g => g.group_code === b.child_code);
        displayName = grpItem ? grpItem.group_name : b.child_code;
      } else {
        // 반제품이면 가용량 = 재고 + 추가 생산
        const subCtx = Object.assign({}, ctx, { visited: new Set(), cache: {} });
        stock = calcAvailable(b.child_code, subCtx);
        const childItem = items.find(it => it.item_code === b.child_code);
        displayName = childItem ? childItem.item_name : b.child_code;
      }

      return {
        child_code: b.child_code,
        child_type: b.child_type,
        child_name: displayName,
        required: required,
        stock: stock,
        ok: stock >= required,
      };
    });

    return {
      ok: true,
      product: prodCode,
      qty: qty,
      productAvailable: prodAvailable,
      target: targetCode,
      targetMax: targetMax,
      afterInboundAddable: afterInbound,
      bottleneckInbound: bottleneckInbound,
      bomStatus: bomStatus,
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/**
 * 입고 반영 추가 생산 가능 수량 (v2 버전).
 */
function calcAfterInboundV2(targetCode, currentInventory, inbound, items, groups, bom) {
  // 대상 제품의 BOM을 펼쳐 원자재 단위로 환산
  const ctx = makeContext({ items, groups, bom, inventoryMap: currentInventory });
  const cur = calcAvailable(targetCode, Object.assign({}, ctx, { visited: new Set(), cache: {} }));

  // 모든 예정 입고를 가상 재고에 합산
  const merged = Object.assign({}, currentInventory);
  const matchedInbound = [];
  const inboundByItem = {};

  inbound.filter(ib => ib.status === CONFIG.STATUS.SCHEDULED).forEach(ib => {
    if (!inboundByItem[ib.item_code]) inboundByItem[ib.item_code] = [];
    inboundByItem[ib.item_code].push(ib);
    merged[ib.item_code] = (merged[ib.item_code] || 0) + ib.quantity;
  });

  // 가상 재고로 다시 계산
  const mergedCtx = makeContext({ items, groups, bom, inventoryMap: merged });
  const newMax = calcAvailable(targetCode, Object.assign({}, mergedCtx, { visited: new Set(), cache: {} }));

  // 병목 자재 + 입고 정보
  Object.keys(inboundByItem).forEach(itemCode => {
    const ibs = inboundByItem[itemCode];
    const total = ibs.reduce((s, ib) => s + ib.quantity, 0);
    matchedInbound.push({
      item_code: itemCode,
      inbound_date: ibs[0].inbound_date,
      total_quantity: total,
    });
  });

  return {
    addable: Math.max(0, newMax - cur),
    bottlenecks: matchedInbound,
  };
}

/**
 * 멀티 시뮬레이터 결과 계산.
 *   qtyMap: { item_code: qty }
 */
function calcMulti(qtyMap) {
  try {
    const items     = readItems();
    const groups    = readGroups();
    const bom       = readBOM();
    const inventory = readInventory();
    const invMap    = inventoryToMap(inventory);

    const ctx = makeContext({ items: items, groups: groups, bom: bom, inventoryMap: invMap });
    const result = calcMultiConsumption(qtyMap, ctx);

    // 자재 상태 (Items의 raw + semi 기준)
    const materialStatus = items
      .filter(it => it.item_type === CONFIG.ITEM_TYPE.RAW || it.item_type === CONFIG.ITEM_TYPE.SEMI)
      .map(it => {
        const stock = invMap[it.item_code] || 0;
        const used = result.consumption[it.item_code] || 0;
        const left = result.remainingInventory[it.item_code];
        return {
          item_code: it.item_code,
          item_name: it.item_name,
          item_type: it.item_type,
          stock: stock,
          used: used,
          left: left !== undefined ? left : stock,
          unit: it.unit,
        };
      });

    // 부족 자재
    const shortItems = materialStatus
      .filter(m => m.left < 0)
      .map(m => m.item_code);

    // 잔여 재고로 각 finished 제품 추가 생산 가능
    const remCtx = makeContext({
      items: items, groups: groups, bom: bom, inventoryMap: result.remainingInventory
    });
    const additionalProduction = {};
    items.filter(it => it.item_type === CONFIG.ITEM_TYPE.FINISHED).forEach(it => {
      const subCtx = Object.assign({}, remCtx, { visited: new Set(), cache: {} });
      additionalProduction[it.item_code] = Math.max(0, calcAvailable(it.item_code, subCtx));
    });

    return {
      ok: true,
      materialStatus: materialStatus,
      shortItems: shortItems,
      additionalProduction: additionalProduction,
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/**
 * BOM 트리 펼치기 (UI 표시용) — finished 또는 semi item의 전체 트리.
 */
function getBOMTree(itemCode) {
  try {
    const items     = readItems();
    const groups    = readGroups();
    const bom       = readBOM();
    const inventory = readInventory();
    const invMap    = inventoryToMap(inventory);

    const ctx = makeContext({ items: items, groups: groups, bom: bom, inventoryMap: invMap });

    function buildNode(code, type, qty, visited) {
      if (visited.has(code)) {
        return { code: code, type: 'cycle', error: '순환 참조' };
      }
      const next = new Set([...visited, code]);

      if (type === CONFIG.CHILD_TYPE.GROUP) {
        const members = ctx._groupMembers[code] || [];
        const grpItem = groups.find(g => g.group_code === code);
        return {
          code: code,
          type: 'group',
          name: grpItem ? grpItem.group_name : code,
          qty: qty,
          members: members.map(m => ({
            code: m.member_code,
            name: (items.find(it => it.item_code === m.member_code) || {}).item_name || m.member_code,
            stock: invMap[m.member_code] || 0,
            priority: m.priority,
          })),
        };
      }

      const itemDef = items.find(it => it.item_code === code) || {};
      const stock = invMap[code] || 0;
      const subCtx = Object.assign({}, ctx, { visited: new Set(), cache: {} });
      const available = calcAvailable(code, subCtx);

      const children = (ctx._bomByParent[code] || []).map(b =>
        buildNode(b.child_code, b.child_type, b.qty_per_unit, next)
      );

      return {
        code: code,
        type: 'item',
        item_type: itemDef.item_type || 'raw',
        name: itemDef.item_name || code,
        qty: qty,
        stock: stock,
        available: available,
        children: children,
      };
    }

    return {
      ok: true,
      tree: buildNode(itemCode, CONFIG.CHILD_TYPE.ITEM, 1, new Set()),
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/**
 * 입고 일정 캘린더 데이터 (v1.3과 동일 동작).
 */
function getInboundCalendar(year, month) {
  try {
    year  = toNum(year);
    month = toNum(month);
    const inbound = readInbound();
    const items   = readItems();
    const itemNameMap = {};
    items.forEach(it => { itemNameMap[it.item_code] = it.item_name; });

    const todayISO = getTodayISO();
    const events = inbound.map(ib => ({
      item_code:    ib.item_code,
      item_name:    itemNameMap[ib.item_code] || ib.item_code,
      inbound_date: ib.inbound_date,
      quantity:     ib.quantity,
      status:       ib.status,
      po_number:    ib.po_number,
      supplier:     ib.supplier,
      delay_type:   getDelayType(ib, todayISO),
    }));

    const inMonth = events.filter(ev =>
      ev.inbound_date.startsWith(year + '-' + pad2(month))
    );
    const monthScheduled = inMonth.filter(ev => ev.status === CONFIG.STATUS.SCHEDULED);
    const within7Days = events.filter(ev => {
      const diff = daysBetween(ev.inbound_date, todayISO);
      return diff >= 0 && diff <= 7 && ev.status !== CONFIG.STATUS.DONE;
    });
    const delayed         = events.filter(ev => ev.delay_type !== null);
    const delayedExplicit = delayed.filter(ev => ev.delay_type === 'explicit');
    const delayedAuto     = delayed.filter(ev => ev.delay_type === 'auto');
    const monthDone       = inMonth.filter(ev => ev.status === CONFIG.STATUS.DONE);

    return {
      ok: true,
      year: year, month: month, today: todayISO,
      events: events,
      summary: {
        monthScheduled:  monthScheduled.length,
        monthQty:        monthScheduled.reduce((s, ev) => s + ev.quantity, 0),
        within7Days:     within7Days.length,
        within7Sample:   within7Days.slice(0, 2).map(ev => ev.item_name),
        delayedTotal:    delayed.length,
        delayedExplicit: delayedExplicit.length,
        delayedAuto:     delayedAuto.length,
        monthDone:       monthDone.length,
        monthDoneQty:    monthDone.reduce((s, ev) => s + ev.quantity, 0),
      },
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

/**
 * 자재 현황 화면용.
 */
function getInventoryStatus() {
  try {
    const items     = readItems();
    const inventory = readInventory();
    const inbound   = readInbound();
    const itemNameMap = {};
    const itemTypeMap = {};
    items.forEach(it => {
      itemNameMap[it.item_code] = it.item_name;
      itemTypeMap[it.item_code] = it.item_type;
    });

    const itemsList = inventory.map(inv => ({
      item_code:     inv.item_code,
      item_name:     itemNameMap[inv.item_code] || inv.item_code,
      item_type:     itemTypeMap[inv.item_code] || 'raw',
      current_stock: inv.current_stock,
      safety_stock:  inv.safety_stock,
      status:        getStockStatus(inv.current_stock, inv.safety_stock),
    }));

    const inboundSum = {};
    inbound.filter(ib => ib.status === CONFIG.STATUS.SCHEDULED).forEach(ib => {
      inboundSum[ib.item_code] = (inboundSum[ib.item_code] || 0) + ib.quantity;
    });

    const forecast = inventory
      .filter(inv => inboundSum[inv.item_code] > 0)
      .map(inv => ({
        item_code:     inv.item_code,
        item_name:     itemNameMap[inv.item_code] || inv.item_code,
        current_stock: inv.current_stock,
        inbound_sum:   inboundSum[inv.item_code],
        forecast:      inv.current_stock + inboundSum[inv.item_code],
      }));

    const shortItems = itemsList.filter(it => it.status === 'short');

    const upcomingInbound = inbound
      .filter(ib => ib.status !== CONFIG.STATUS.DONE)
      .slice(0, 10)
      .map(ib => Object.assign({}, ib, { item_name: itemNameMap[ib.item_code] || ib.item_code }));

    return {
      ok: true,
      items: itemsList,
      shortItems: shortItems,
      forecast: forecast,
      upcomingInbound: upcomingInbound,
    };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}


// ════════════════════════════════════════════════════════
// [6] UTILITIES — 타입·날짜 헬퍼 (v1.3과 동일)
// ════════════════════════════════════════════════════════

function toStr(v) {
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

function toNum(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const n = parseFloat(String(v).replace(/,/g, ''));
  return isNaN(n) ? 0 : n;
}

function toBool(v) {
  if (typeof v === 'boolean') return v;
  const s = toStr(v).toUpperCase();
  return s === 'TRUE' || s === 'Y' || s === '1';
}

function toDate(v) {
  if (!v) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const d = new Date(v);
  if (isNaN(d.getTime())) return toStr(v);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function getTodayISO() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function daysBetween(aISO, bISO) {
  const a = new Date(aISO);
  const b = new Date(bISO);
  return Math.round((a.getTime() - b.getTime()) / 86400000);
}
