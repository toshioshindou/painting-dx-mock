/**
 * 塗装スケジュール計算エンジン
 * - 既定: 受注No順・段取りフル・直列
 * - optimize:true は段取り改善提案の比較用（受注入力への自動適用はしない）
 */

/**
 * 互換用（常に false）。旧コードが呼んでも自動最適化は適用しない。
 * @returns {boolean}
 */
function isAiOptimizeEnabled_() {
  return false;
}

/**
 * 互換用メニューハンドラ（自動適用は廃止）
 */
function setAiOptimizeEnabled() {
  PropertiesService.getDocumentProperties().setProperty(PROP_AI_OPTIMIZE, 'false');
  SpreadsheetApp.getUi().alert(
    '最適化の自動適用は廃止されました。\n工程調整シートで計画開始時刻を調整し、状態列の段取り改善提案を参考にしてください。'
  );
}

/**
 * 互換用メニューハンドラ
 */
function setAiOptimizeDisabled() {
  PropertiesService.getDocumentProperties().setProperty(PROP_AI_OPTIMIZE, 'false');
  SpreadsheetApp.getUi().alert('最適化は常にOFFです。工程調整シートで調整してください。');
}

/**
 * 工程が有効か（段取り or タクト or 乾燥時間が正）
 * @param {{name:string, hours:number, taktMin:number}} step
 * @returns {boolean}
 */
function isActiveStep(step) {
  if (step.name.indexOf('乾燥') !== -1) return step.hours > 0;
  return step.hours > 0 || (step.taktMin && step.taktMin > 0);
}

/**
 * 人手工程か（乾燥以外）
 * @param {string} name
 * @returns {boolean}
 */
function isLaborStep_(name) {
  return name.indexOf('乾燥') === -1;
}

/**
 * 工程所要時間（時間）
 * 乾燥: hours そのまま / 人手: 段取り + (qty/50)*(taktMin/60)
 * @param {{name:string, hours:number, taktMin:number}} step
 * @param {number} qty
 * @param {number} [setupFactor=1]
 * @returns {number}
 */
function stepDurationH(step, qty, setupFactor) {
  if (setupFactor === undefined || setupFactor === null) setupFactor = 1;
  if (step.name.indexOf('乾燥') !== -1) return step.hours;
  var setup = (step.hours || 0) * setupFactor;
  var takt = step.taktMin || 0;
  return setup + (qty / 50) * (takt / 60);
}

/**
 * 人手作業の開始時刻を勤務時間帯（9:00〜18:00）にクランプ
 * @param {Date} d
 * @returns {Date}
 */
function clampToWorkStart(d) {
  var result = new Date(d.getTime());
  var h = result.getHours() + result.getMinutes() / 60;
  if (h >= WORK_END_H) {
    result.setDate(result.getDate() + 1);
    result.setHours(WORK_START_H, 0, 0, 0);
  } else if (h < WORK_START_H) {
    result.setHours(WORK_START_H, 0, 0, 0);
  }
  return result;
}

/**
 * 人手作業を勤務時間帯に収めて配置
 * @param {Date|number} earliest
 * @param {number} durH
 * @returns {{start:Date, end:Date, durationH:number}}
 */
function fitWorkWindow(earliest, durH) {
  var maxDur = WORK_END_H - WORK_START_H;
  var actualDur = Math.min(durH, maxDur);
  var start = clampToWorkStart(new Date(earliest));

  for (var guard = 0; guard < 365; guard++) {
    var endOfDay = new Date(start.getTime());
    endOfDay.setHours(WORK_END_H, 0, 0, 0);
    if (start.getTime() + actualDur * 3600000 <= endOfDay.getTime()) {
      var end = new Date(start.getTime() + actualDur * 3600000);
      return { start: start, end: end, durationH: actualDur };
    }
    start.setDate(start.getDate() + 1);
    start.setHours(WORK_START_H, 0, 0, 0);
  }
  var fallbackEnd = new Date(start.getTime() + actualDur * 3600000);
  return { start: start, end: fallbackEnd, durationH: actualDur };
}

/**
 * 資源キー（OFF/調整: ライン×工程名、最適化ON: ライン×担当者名）
 * @param {string} line
 * @param {{name:string, equipment:string}} step
 * @param {boolean} [useWorkerKeys=false]
 * @returns {string}
 */
function getResourceKey(line, step, useWorkerKeys) {
  if (step.name.indexOf('乾燥') !== -1) {
    return 'eq::' + (step.equipment || '乾燥炉');
  }
  if (useWorkerKeys) {
    var lc = getLineContact(line);
    var w = lc.team && lc.team[step.name];
    var workerName = (w && w.name) ? w.name : lc.name;
    return line + '::' + workerName;
  }
  return line + '::' + step.name;
}

/**
 * 塗装段取り係数（最適化ON時のみ意味あり）
 * @param {{paintType:string, color:string}|null} prev
 * @param {{paintType:string, color:string}} order
 * @param {boolean} optimize
 * @returns {number}
 */
function calcSetupFactor_(prev, order, optimize) {
  if (!optimize || !prev) return 1;
  var sameType = prev.paintType === order.paintType;
  var sameColor = prev.color === order.color;
  if (sameType && sameColor) return 0;
  if (sameType || sameColor) return 0.5;
  return 1;
}

/**
 * 最適化ONの投入順序: ライン→塗装タイプ→色→到着順
 * @param {Array} list
 * @returns {Array}
 */
function optimizeSequence_(list) {
  return list.slice().sort(function (a, b) {
    var lineA = String(a.line || '');
    var lineB = String(b.line || '');
    if (lineA !== lineB) return lineA.localeCompare(lineB, 'ja');
    var paintA = String(a.paintType || '');
    var paintB = String(b.paintType || '');
    if (paintA !== paintB) return paintA.localeCompare(paintB, 'ja');
    var colorA = String(a.color || '');
    var colorB = String(b.color || '');
    if (colorA !== colorB) return colorA.localeCompare(colorB, 'ja');
    var seqA = a.arrivalSeq != null ? Number(a.arrivalSeq) : 0;
    var seqB = b.arrivalSeq != null ? Number(b.arrivalSeq) : 0;
    if (seqA !== seqB) return seqA - seqB;
    return String(a.id || '').localeCompare(String(b.id || ''), 'ja');
  });
}

/**
 * ナイーブ順序: 受注No昇順（従来互換）
 * @param {Array} list
 * @returns {Array}
 */
function naiveSequenceById_(list) {
  return list.slice().sort(function (a, b) {
    var idA = String(a.id || '');
    var idB = String(b.id || '');
    if (idA < idB) return -1;
    if (idA > idB) return 1;
    return 0;
  });
}

/**
 * 単一受注を資源カレンダーへ配置
 * @param {Object} order
 * @param {{steps:Array}} master
 * @param {{cal:Object, carryover:Object, optimize:boolean, useWorkerKeys:boolean}} ctx
 * @returns {{timeline:Array, endDate:Date, totalHours:number, delayInfo:Object|null, planMeta:{setupSavedH:number, overlapCount:number}}}
 */
function scheduleOrderInto_(order, master, ctx) {
  var cal = ctx.cal;
  var carryover = ctx.carryover || {};
  var optimize = !!ctx.optimize;
  var useWorkerKeys = !!ctx.useWorkerKeys;

  var steps = master.steps;
  var qty = order.qty;
  var line = order.line;
  var desiredStart = new Date(order.startDate.getTime());

  var prevStepEnd = new Date(desiredStart.getTime());
  var prevStepStart = null;
  var prevStepDef = null;
  var prevSetupFactor = 1;
  var totalHours = 0;
  var setupSavedH = 0;
  var overlapCount = 0;
  var timeline = [];
  var activeSteps = steps.filter(isActiveStep);
  var delayInfo = null;

  for (var i = 0; i < activeSteps.length; i++) {
    var s = activeSteps[i];
    var isDry = s.name.indexOf('乾燥') !== -1;
    var sf = 1;

    if (s.name === '塗装' && optimize) {
      var paintResKey = getResourceKey(line, s, useWorkerKeys);
      var prev = carryover[paintResKey];
      sf = calcSetupFactor_(prev, order, optimize);
      if (sf < 1 && prev) {
        setupSavedH += (s.hours || 0) * (1 - sf);
      }
    }

    var durationH = stepDurationH(s, qty, sf);
    var resKey = getResourceKey(line, s, useWorkerKeys);
    var resFree = cal[resKey] ? new Date(cal[resKey].getTime()) : new Date(0);

    var chainStart;
    var usedOverlap = false;
    var prevIsLabor = prevStepDef && isLaborStep_(prevStepDef.name);
    var currIsLabor = isLaborStep_(s.name);

    if (optimize && qty >= OVERLAP_MIN_QTY && prevStepDef && prevIsLabor && currIsLabor && prevStepStart) {
      var batchQty = Math.min(OVERLAP_TRANSFER_QTY, qty);
      var predSetup = (prevStepDef.hours || 0) * prevSetupFactor;
      var predTakt = prevStepDef.taktMin || 0;
      var firstBatchH = predSetup + (batchQty / 50) * (predTakt / 60);
      var overlapStart = new Date(prevStepStart.getTime() + firstBatchH * 3600000);
      chainStart = Math.max(overlapStart.getTime(), resFree.getTime(), desiredStart.getTime());
      if (overlapStart.getTime() < prevStepEnd.getTime()) {
        overlapCount++;
        usedOverlap = true;
      }
    } else {
      chainStart = Math.max(prevStepEnd.getTime(), resFree.getTime(), desiredStart.getTime());
    }

    var start;
    var end;
    var actualDur;

    if (isDry) {
      start = new Date(chainStart);
      end = new Date(start.getTime() + durationH * 3600000);
      actualDur = durationH;
    } else {
      var fitted = fitWorkWindow(chainStart, durationH);
      start = fitted.start;
      end = fitted.end;
      actualDur = fitted.durationH;
    }

    // 先頭工程が希望開始より遅れた場合のみ原因を記録（工程調整シート向け）
    if (i === 0 && start.getTime() > desiredStart.getTime()) {
      if (resFree.getTime() > desiredStart.getTime()) {
        if (isDry) {
          delayInfo = {
            kind: 'equipment',
            stepName: s.name,
            equipment: s.equipment || '乾燥炉',
            desiredStart: desiredStart,
            actualStart: start,
          };
        } else {
          delayInfo = {
            kind: 'labor',
            stepName: s.name,
            line: line,
            desiredStart: desiredStart,
            actualStart: start,
          };
        }
      } else {
        delayInfo = {
          kind: 'offHours',
          stepName: s.name,
          desiredStart: desiredStart,
          actualStart: start,
        };
      }
    }

    cal[resKey] = end;

    if (s.name === '塗装') {
      carryover[resKey] = { paintType: order.paintType, color: order.color };
    }

    timeline.push({
      name: s.name,
      hours: s.hours,
      taktMin: s.taktMin,
      equipment: s.equipment,
      durationH: actualDur,
      start: start,
      end: end,
      setupFactor: sf,
      overlap: usedOverlap,
      setupSkipped: sf === 0,
      setupReduced: sf === 0.5,
    });

    prevStepEnd = end;
    prevStepStart = start;
    prevStepDef = s;
    prevSetupFactor = sf;
    totalHours += actualDur;
  }

  return {
    timeline: timeline,
    endDate: prevStepEnd,
    totalHours: totalHours,
    delayInfo: delayInfo,
    planMeta: { setupSavedH: setupSavedH, overlapCount: overlapCount },
  };
}

/**
 * 単一受注を資源カレンダーへ直列配置（ナイーブ版・工程調整用）
 * @param {{qty:number, line:string, startDate:Date}} order
 * @param {{steps:Array}} master
 * @param {{cal:Object}} ctx
 * @returns {{timeline:Array, endDate:Date, totalHours:number, delayInfo:Object|null}}
 */
function scheduleOrderNaive(order, master, ctx) {
  var result = scheduleOrderInto_(order, master, {
    cal: ctx.cal,
    carryover: ctx.carryover || {},
    optimize: false,
    useWorkerKeys: false,
  });
  return {
    timeline: result.timeline,
    endDate: result.endDate,
    totalHours: result.totalHours,
    delayInfo: result.delayInfo,
  };
}

/**
 * 全受注を計画
 * @param {Array} orderList
 * @param {{optimize?:boolean}|boolean} [options]
 * @returns {{orders:Array, metrics:{makespanH:number, setupSavedH:number, overlapCount:number}, optimize:boolean}}
 */
function planScheduleAll(orderList, options) {
  var optimize = false;
  if (typeof options === 'boolean') {
    optimize = options;
  } else if (options && options.optimize) {
    optimize = true;
  }

  var cal = {};
  var carryover = {};
  var ctx = {
    cal: cal,
    carryover: carryover,
    optimize: optimize,
    useWorkerKeys: optimize,
  };

  // 最適化ON: ライン確定のため先にマスタから line を付与してからソート
  var prepared = [];
  for (var i = 0; i < orderList.length; i++) {
    var order = orderList[i];
    var master = findMaster(order.product, order.paintType);
    if (!master) {
      prepared.push(Object.assign({}, order, {
        error: 'マスタ未登録: ' + order.product + ' / ' + order.paintType,
        timeline: [],
        endDate: null,
        totalHours: 0,
        planMeta: { setupSavedH: 0, overlapCount: 0 },
        _ready: false,
      }));
    } else {
      prepared.push(Object.assign({}, order, {
        line: master.line,
        _master: master,
        _ready: true,
      }));
    }
  }

  var ready = [];
  var failed = [];
  for (var p = 0; p < prepared.length; p++) {
    if (prepared[p]._ready) ready.push(prepared[p]);
    else failed.push(prepared[p]);
  }

  var sorted = optimize ? optimizeSequence_(ready) : naiveSequenceById_(ready);

  var globalStart = null;
  var globalEnd = null;
  var totalSetupSavedH = 0;
  var totalOverlapCount = 0;

  var plannedReady = sorted.map(function (ord) {
    var result = scheduleOrderInto_(ord, ord._master, ctx);

    if (!globalStart || ord.startDate < globalStart) {
      globalStart = new Date(ord.startDate.getTime());
    }
    if (!globalEnd || result.endDate > globalEnd) {
      globalEnd = result.endDate;
    }
    totalSetupSavedH += result.planMeta.setupSavedH;
    totalOverlapCount += result.planMeta.overlapCount;

    var out = Object.assign({}, ord, {
      timeline: result.timeline,
      endDate: result.endDate,
      totalHours: result.totalHours,
      error: null,
      delayInfo: result.delayInfo,
      planMeta: result.planMeta,
    });
    delete out._master;
    delete out._ready;
    return out;
  });

  var plannedFailed = failed.map(function (f) {
    var out = Object.assign({}, f);
    delete out._master;
    delete out._ready;
    return out;
  });

  var makespanH = 0;
  if (globalStart && globalEnd) {
    makespanH = (globalEnd.getTime() - globalStart.getTime()) / 3600000;
  }

  return {
    orders: plannedReady.concat(plannedFailed),
    metrics: {
      makespanH: makespanH,
      setupSavedH: totalSetupSavedH,
      overlapCount: totalOverlapCount,
    },
    optimize: optimize,
  };
}
