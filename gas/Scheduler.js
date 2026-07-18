/**
 * 塗装スケジュール計算エンジン（ナイーブ版）
 * index.html の optimize:false 経路に対応
 * - 受注順・段取りフル・直列
 * - AI最適化（同色グループ化・段取り短縮・先行流動）は未実装
 */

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
 * 資源キー（ライン×作業者 or 設備）
 * @param {string} line
 * @param {{name:string, equipment:string}} step
 * @returns {string}
 */
function getResourceKey(line, step) {
  if (step.name.indexOf('乾燥') !== -1) {
    return 'eq::' + (step.equipment || '乾燥炉');
  }
  return line + '::' + step.name;
}

/**
 * 単一受注を資源カレンダーへ直列配置（ナイーブ版）
 * @param {{qty:number, line:string, startDate:Date}} order
 * @param {{steps:Array}} master
 * @param {{cal:Object}} ctx
 * @returns {{timeline:Array, endDate:Date, totalHours:number, delayInfo:Object|null}}
 */
function scheduleOrderNaive(order, master, ctx) {
  var cal = ctx.cal;
  var steps = master.steps;
  var qty = order.qty;
  var line = order.line;
  var desiredStart = new Date(order.startDate.getTime());

  var prevStepEnd = new Date(desiredStart.getTime());
  var totalHours = 0;
  var timeline = [];
  var activeSteps = steps.filter(isActiveStep);
  var delayInfo = null;

  for (var i = 0; i < activeSteps.length; i++) {
    var s = activeSteps[i];
    var isDry = s.name.indexOf('乾燥') !== -1;
    var durationH = stepDurationH(s, qty, 1);
    var resKey = getResourceKey(line, s);
    var resFree = cal[resKey] ? new Date(cal[resKey].getTime()) : new Date(0);

    var chainStart = Math.max(
      prevStepEnd.getTime(),
      resFree.getTime(),
      desiredStart.getTime()
    );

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

    // 先頭工程が希望開始より遅れた場合のみ原因を記録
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

    timeline.push({
      name: s.name,
      hours: s.hours,
      taktMin: s.taktMin,
      equipment: s.equipment,
      durationH: actualDur,
      start: start,
      end: end,
    });

    prevStepEnd = end;
    totalHours += actualDur;
  }

  return {
    timeline: timeline,
    endDate: prevStepEnd,
    totalHours: totalHours,
    delayInfo: delayInfo,
  };
}

/**
 * 全受注を受注No順でナイーブ計画
 * @param {Array} orderList
 * @returns {{orders:Array, metrics:{makespanH:number}}}
 */
function planScheduleAll(orderList) {
  var cal = {};
  var ctx = { cal: cal };

  var sorted = orderList.slice().sort(function (a, b) {
    var idA = String(a.id || '');
    var idB = String(b.id || '');
    if (idA < idB) return -1;
    if (idA > idB) return 1;
    return 0;
  });

  var globalStart = null;
  var globalEnd = null;

  var planned = sorted.map(function (order) {
    var master = findMaster(order.product, order.paintType);
    if (!master) {
      return Object.assign({}, order, {
        error: 'マスタ未登録: ' + order.product + ' / ' + order.paintType,
        timeline: [],
        endDate: null,
        totalHours: 0,
      });
    }

    var enriched = Object.assign({}, order, { line: master.line });
    var result = scheduleOrderNaive(enriched, master, ctx);

    if (!globalStart || enriched.startDate < globalStart) {
      globalStart = new Date(enriched.startDate.getTime());
    }
    if (!globalEnd || result.endDate > globalEnd) {
      globalEnd = result.endDate;
    }

    return Object.assign({}, enriched, {
      timeline: result.timeline,
      endDate: result.endDate,
      totalHours: result.totalHours,
      error: null,
    });
  });

  var makespanH = 0;
  if (globalStart && globalEnd) {
    makespanH = (globalEnd.getTime() - globalStart.getTime()) / 3600000;
  }

  return {
    orders: planned,
    metrics: { makespanH: makespanH },
  };
}
