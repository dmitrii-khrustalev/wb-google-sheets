// ============================================
// WB FBS — сборка рабочих листов из сырой выгрузки
// Существующие файлы не меняет. API не дергает.
// Книга: пишет сырьё в лёгкий файл FBS, копии листов — в активную (главную).
//
// Берёт сырые FBS_* и собирает видимые (с префиксом FBS, чтобы не затереть 01):
//   FBS Поставки / FBS Поставка_состав / FBS Заказы / FBS Остатки
//   FBS Склады / FBS Офисы
// На «FBS Заказы», «FBS Остатки» и «FBS Поставка_состав» при сборке
// считаются: Артикул, Дата (где нет), Вес, кг за 1 шт, Вес, кг за 1 шт сумма.
// «FBS Остатки» — вся история снимков. Повтор за сегодня перезаписывает только этот день.
// Сырые FBS_* и «FBS Служебное» скрываются. Пробы и неиспользуемые листы удаляются.
//
// Функции:
//   composeFbsReports     — собрать рабочие листы (по шагам, с продолжением после обрыва)
//   unhideRawFbsSheets    — вернуть скрытые FBS_* на экран
//   updateFbsDaily        — ежедневное обновление: заказы → поставки → остатки
//   setupFbsDailyTrigger  — поставить триггер на 8:00 (после updateAllReports1/2)
// ============================================

var CMP_SUPPLY_COLS = [
  'id', 'name', 'done', 'done_name', 'isB2b',
  'createdAt', 'closedAt', 'scanDt',
  'cargoType', 'cargoType_name', 'crossBorderType', 'crossBorderType_name',
  'destinationOfficeId', 'ordersCount', 'trbxCount', 'trbxId',
  'barcode', 'rejectDt', 'recommendedWh', 'isPickupPointShipment'
];

var CMP_ORDER_COLS = [
  'id', 'rid', 'createdAt', 'article', 'nmId', 'chrtId', 'skus',
  'warehouseId', 'officeId', 'supplyId',
  'supplierStatus', 'supplierStatus_name', 'wbStatus', 'wbStatus_name',
  'price_rub', 'finalPrice_rub', 'salePrice_rub',
  'deliveryType', 'cargoType_name', 'isB2b',
  'sticker_partA', 'sticker_partB', 'sticker_barcode',
  'source', 'comment', 'isCancellable', 'orderUid', 'scanPrice',
  'Артикул', 'Дата', 'Вес, кг за 1 шт', 'Вес, кг за 1 шт сумма', 'Регион поставки'
];

var CMP_COMP_COLS = [
  'supplyId', 'supplyName', 'done_name', 'trbxId',
  'supplyCreatedAt', 'supplyClosedAt',
  'orderId', 'article', 'nmId', 'chrtId', 'skus',
  'supplierStatus_name', 'wbStatus_name',
  'price_rub', 'finalPrice_rub',
  'orderCreatedAt', 'warehouseId', 'есть_в_заказах',
  'Артикул', 'Дата', 'Вес, кг за 1 шт', 'Вес, кг за 1 шт сумма'
];

var CMP_DROP = [
  'FBS_Поставки_Probe', 'FBS_Поставки_карта', 'FBS_Поставки_детали',
  'FBS_Probe',
  'FBS_Заказы_Probe', 'FBS_Заказы_карта', 'FBS_Заказы_повтор',
  'FBS_Заказы_клиент', 'FBS_Заказы_история', 'FBS_Заказы_архив'
];

var CMP_HIDE = [
  'FBS_Поставки', 'FBS_Поставки_заказы', 'FBS_Поставки_короба',
  'FBS_Поставки_QR', 'FBS_Поставки_стикеры_коробов',
  'FBS_Офисы', 'FBS_Склады', 'FBS_Остатки',
  'FBS_Заказы', 'FBS_Заказы_новые', 'FBS_Заказы_статусы', 'FBS_Заказы_стикеры',
  'FBS Служебное'
];

var CMP_VISIBLE = [
  'FBS Поставки', 'FBS Поставка_состав', 'FBS Заказы', 'FBS Остатки',
  'FBS Склады', 'FBS Офисы'
];

var CMP_SUPPLIER = {
  new: 'новое',
  confirm: 'на сборке',
  complete: 'в доставке',
  cancel: 'отменено продавцом',
  cancel_carrier: 'отменено перевозчиком'
};

var CMP_WB = {
  waiting: 'ожидает поступления на склад WB',
  sorted: 'отсортировано складом WB',
  sold: 'продано',
  canceled: 'отменено продавцом',
  canceled_by_client: 'отменено покупателем при получении',
  declined_by_client: 'отменено покупателем в первый час',
  defect: 'брак',
  ready_for_pickup: 'в ПВЗ, ждёт клиента',
  postponed_delivery: 'доставка курьером отложена',
  accepted_by_carrier: 'принято перевозчиком',
  sent_to_carrier: 'передано перевозчику',
  canceled_by_carrier: 'отменено перевозчиком'
};

var WB_SILENT_UI = false;

function updateFbsDaily() {
  WB_SILENT_UI = true;
  var t0 = Date.now();
  var lines = [];
  if (typeof tgTakeNotes_ === 'function') tgTakeNotes_();
  PropertiesService.getScriptProperties().setProperty('WB_FBS_COMPOSE_BUSY', '1');
  try {
    Logger.log('updateFbsDaily старт');
    if (typeof morningTgPendingList_ === 'function') {
      morningTgPendingList_(['FBS заказы', 'FBS поставки']);
    }
    scheduleFbsStocks_(6.5 * 60 * 1000);

    if (typeof tgWatch_ === 'function') {
      tgRunStep_(lines, 'FBS заказы', function() {
        tgWatch_(lines, 'FBS_Заказы', function() {
          loadFbsOrders(true);
        });
      });
      Logger.log('заказы, мс: ' + (Date.now() - t0));

      tgRunStep_(lines, 'FBS поставки', function() {
        tgWatch_(lines, 'FBS_Поставки', function() {
          loadFbsSupplies(true);
        });
      });
      Logger.log('поставки, мс: ' + (Date.now() - t0));
    } else {
      loadFbsOrders(true);
      loadFbsSupplies(true);
    }

    scheduleFbsStocks_(20 * 1000);
    lines.push('FBS_Остатки: запланированы отдельно');
    lines.push('сборка FBS: после остатков');

    if (typeof tgTakeNotes_ === 'function') {
      var notes = tgTakeNotes_();
      for (var i = 0; i < notes.length; i++) lines.push(notes[i]);
    }
    Logger.log('готово, мс: ' + (Date.now() - t0));
    if (typeof tgSendJob_ === 'function') tgSendJob_('updateFbsDaily', true, lines, t0);
  } catch (e) {
    lines.push('❌ ' + e);
    if (typeof tgSendJob_ === 'function') tgSendJob_('updateFbsDaily', false, lines, t0);
  } finally {
    WB_SILENT_UI = false;
  }
}

function scheduleFbsStocks_(afterMs) {
  var props = PropertiesService.getScriptProperties();
  props.setProperty('WB_FBS_COMPOSE_BUSY', '1');
  props.deleteProperty('FBS_STOCKS_TRIES');
  if (typeof morningTgPending_ === 'function') morningTgPending_('FBS остатки');
  clearTriggersForHandler_('runFbsStocksJob_');
  wbNewTrigger_('runFbsStocksJob_', afterMs || 20 * 1000);
  Logger.log('FBS остатки: запуск через ' + (afterMs || 20000) + ' мс');
}

function runFbsStocksJob_() {
  if (typeof clearTriggersForHandler_ === 'function') {
    clearTriggersForHandler_('runFbsStocksJob_');
  }
  if (typeof morningChainSheetLockOrReschedule_ === 'function') {
    if (!morningChainSheetLockOrReschedule_('runFbsStocksJob_', 45 * 1000, function() {
      runFbsStocksJobCore_();
    })) return;
    return;
  }
  runFbsStocksJobCore_();
}

function runFbsStocksJobCore_() {
  var t0 = Date.now();
  var lines = [];
  var props = PropertiesService.getScriptProperties();
  var tries = Number(props.getProperty('FBS_STOCKS_TRIES') || '0') + 1;
  var err = '';
  WB_SILENT_UI = true;
  try {
    if (tries > CMP_MAX_TRIES) {
      err = 'запуск оборвался ' + CMP_MAX_TRIES + ' раза';
    } else {
      props.setProperty('FBS_STOCKS_TRIES', String(tries));
      // Страховка: если этот запуск оборвётся по лимиту, через 7 минут начнётся новый.
      wbNewTrigger_('runFbsStocksJob_', CMP_SAFETY_MS);
      Logger.log('FBS остатки старт, попытка ' + tries);
      if (typeof morningTgStage_ === 'function') morningTgStage_('FBS остатки', 'попытка ' + tries);
      try {
        var res = loadSellerWarehouseStocks(true);
        if (!res || !res.added) throw new Error('снимок не записан: WB не вернул склады или остатки');
        var info = res.added + ' строк за ' + res.date;
        lines.push('FBS остатки: ' + info);
        if (typeof morningTgNote_ === 'function') morningTgNote_(true, 'FBS остатки', info);
      } catch (e) {
        Logger.log('FBS остатки, попытка ' + tries + ': ' + e);
        if (tries < CMP_MAX_TRIES) {
          clearTriggersForHandler_('runFbsStocksJob_');
          wbNewTrigger_('runFbsStocksJob_', 60 * 1000);
          return;
        }
        err = String(e);
      }
    }
    if (err) {
      lines.push('❌ ' + err);
      if (typeof morningTgNote_ === 'function') morningTgNote_(false, 'FBS остатки', err);
    }
    props.deleteProperty('FBS_STOCKS_TRIES');
    scheduleComposeFbs_(20 * 1000);
    clearTriggersForHandler_('runFbsStocksJob_');
    lines.push('сборка FBS: запланирована отдельно');
    if (typeof tgSendJob_ === 'function') tgSendJob_('fbsStocks', !err, lines, t0);
  } finally {
    WB_SILENT_UI = false;
  }
}

/** Новая сборка с первого шага. */
function scheduleComposeFbs_(afterMs) {
  var props = PropertiesService.getScriptProperties();
  props.setProperty('WB_FBS_COMPOSE_BUSY', '1');
  props.deleteProperty('FBS_COMPOSE_STATE');
  if (typeof morningTgPending_ === 'function') morningTgPending_('Сборка FBS');
  cmpScheduleNext_(afterMs || 20 * 1000);
}

/** Следующий запуск сборки; продолжит с сохранённого шага. */
function cmpScheduleNext_(afterMs) {
  clearTriggersForHandler_('runComposeFbsJob_');
  wbNewTrigger_('runComposeFbsJob_', afterMs);
  Logger.log('FBS сборка: запуск через ' + afterMs + ' мс');
}

function runComposeFbsJob_() {
  if (typeof clearTriggersForHandler_ === 'function') {
    clearTriggersForHandler_('runComposeFbsJob_');
  }
  if (typeof morningChainSheetLockOrReschedule_ === 'function') {
    if (!morningChainSheetLockOrReschedule_('runComposeFbsJob_', 45 * 1000, function() {
      runComposeFbsJobCore_();
    })) return;
    return;
  }
  runComposeFbsJobCore_();
}

function runComposeFbsJobCore_() {
  WB_SILENT_UI = true;
  try {
    cmpRunSteps_();
  } finally {
    WB_SILENT_UI = false;
  }
}

// --------------------------------------------
// Сборка по шагам. После каждого шага место сохраняется в FBS_COMPOSE_STATE.
// Обрыв запуска: через 7 минут страховочный триггер продолжает с того же шага.
// Шаг, который не прошёл 3 раза, пропускаем и называем в итоге, остальные листы доезжают.
// --------------------------------------------
var CMP_MAX_TRIES = 3;
var CMP_SAFETY_MS = 7 * 60 * 1000;
var CMP_BUDGET_MS = 2.5 * 60 * 1000;

function cmpSteps_() {
  var steps = [
    { id: 'prepare', title: 'подготовка' },
    { id: 'supplies', title: 'поставки' },
    { id: 'orders', title: 'заказы' },
    { id: 'composition', title: 'состав поставок' },
    { id: 'stocks', title: 'остатки' },
    { id: 'refs', title: 'склады и офисы' },
    { id: 'service', title: 'служебный лист' }
  ];
  var names = CMP_VISIBLE.concat(['FBS Служебное']);
  for (var i = 0; i < names.length; i++) {
    steps.push({ id: 'copy', sheet: names[i], title: 'копия «' + names[i] + '»' });
  }
  steps.push({ id: 'finish', title: 'фильтры' });
  return steps;
}

function cmpStateNew_() {
  return { step: 0, tries: 0, running: false, startedMs: Date.now(), failed: [], info: {}, log: [['Шаг', 'Результат']] };
}

function cmpStateLoad_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty('FBS_COMPOSE_STATE');
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function cmpStateSave_(st) {
  // Свойство вмещает 9 КБ, кириллица занимает по 2 байта.
  while (JSON.stringify(st).length > 4000 && st.log.length > 1) st.log.splice(1, 1);
  PropertiesService.getScriptProperties().setProperty('FBS_COMPOSE_STATE', JSON.stringify(st));
}

/** true — сборка закончена, false — продолжится отдельным запуском. */
function cmpRunSteps_() {
  var props = PropertiesService.getScriptProperties();
  var steps = cmpSteps_();
  var st = cmpStateLoad_() || cmpStateNew_();
  var t0 = Date.now();
  var ctx = {};
  var first = true;

  props.setProperty('WB_FBS_COMPOSE_BUSY', '1');
  props.setProperty('WB_FBS_COMPOSE_RUN', '1');
  if (st.running) cmpStepFailed_(st, steps, 'запуск оборвался');
  st.running = true;
  cmpStateSave_(st);
  cmpScheduleNext_(CMP_SAFETY_MS);

  while (st.step < steps.length) {
    if (!first && Date.now() - t0 > CMP_BUDGET_MS) {
      st.running = false;
      cmpStateSave_(st);
      cmpScheduleNext_(20 * 1000);
      return false;
    }
    first = false;
    var step = steps[st.step];
    if (typeof morningTgStage_ === 'function') morningTgStage_('Сборка FBS', step.title);
    var ts = Date.now();
    try {
      cmpDoStep_(step, st, ctx);
      SpreadsheetApp.flush();
      Logger.log('FBS сборка: ' + step.title + ', мс: ' + (Date.now() - ts));
      st.step++;
      st.tries = 0;
      cmpStateSave_(st);
    } catch (e) {
      Logger.log('FBS сборка: ' + step.title + ': ' + e);
      var skipped = cmpStepFailed_(st, steps, String(e));
      cmpStateSave_(st);
      if (!skipped) {
        st.running = false;
        cmpStateSave_(st);
        cmpScheduleNext_(60 * 1000);
        return false;
      }
    }
  }
  cmpDone_(st);
  return true;
}

/** Считает неудачу шага. true — попытки кончились, шаг пропущен. */
function cmpStepFailed_(st, steps, reason) {
  st.tries = (st.tries || 0) + 1;
  if (st.tries < CMP_MAX_TRIES || st.step >= steps.length) return false;
  st.failed.push(steps[st.step].title + ' (' + String(reason).substring(0, 150) + ')');
  st.step++;
  st.tries = 0;
  return true;
}

function cmpDone_(st) {
  var props = PropertiesService.getScriptProperties();
  var ok = !st.failed.length;
  var detail = ok
    ? 'заказы ' + (st.info.orders || 0) + ', поставки ' + (st.info.supplies || 0) + ', остатки за ' + (st.info.stocksDay || '—')
    : 'не прошло: ' + st.failed.join('; ');
  if (typeof morningTgNote_ === 'function') morningTgNote_(ok, 'Сборка FBS', detail);
  props.deleteProperty('FBS_COMPOSE_STATE');
  props.deleteProperty('WB_FBS_COMPOSE_BUSY');
  props.deleteProperty('WB_FBS_COMPOSE_RUN');
  clearTriggersForHandler_('runComposeFbsJob_');
  Logger.log('FBS сборка: ' + detail);
  if (typeof tgSendJob_ === 'function') {
    tgSendJob_('composeFbsReports', ok, [(ok ? '' : '❌ ') + detail], st.startedMs);
  }
}

function cmpDoStep_(step, st, ctx) {
  var ss = ctx.ss || (ctx.ss = fbsSidecar_());
  var log = st.log;

  // В новом запуске таблицы собираются заново, в журнал второй раз не пишем.
  function supplies(lg) { return ctx.supplies || (ctx.supplies = cmpBuildSupplies_(ss, lg || [])); }
  function orders(lg) { return ctx.orders || (ctx.orders = cmpBuildOrders_(ss, lg || [])); }
  function write(name, rows, calc) {
    if (!rows || rows.length < 2) {
      log.push([name, 'нет данных — лист не писали']);
      return;
    }
    cmpWrite_(ss, name, rows, log);
    if (calc) cmpFormatOrderCalcCols_(ss, name);
  }

  if (step.id === 'prepare') {
    log.push(['Источник', ss.getUrl()]);
    if (typeof renameWbColumnHeaders_ === 'function') {
      try { renameWbColumnHeaders_(ss); } catch (eRen) {}
    }
    cmpDropJunk_(ss, log);
  } else if (step.id === 'supplies') {
    write('FBS Поставки', supplies(log), false);
    st.info.supplies = supplies().length - 1;
  } else if (step.id === 'orders') {
    write('FBS Заказы', orders(log), true);
    st.info.orders = orders().length - 1;
  } else if (step.id === 'composition') {
    write('FBS Поставка_состав', cmpBuildComposition_(ss, supplies(), orders(), log), true);
  } else if (step.id === 'stocks') {
    st.info.stocksDay = cmpSyncStocks_(ss, log);
  } else if (step.id === 'refs') {
    write('FBS Склады', cmpReadTable_(ss, ['FBS_Склады']), false);
    write('FBS Офисы', cmpReadTable_(ss, ['FBS_Офисы']), false);
  } else if (step.id === 'service') {
    cmpWrite_(ss, 'FBS Служебное', cmpBuildService_(ss, log.concat(st.failed.map(function(f) { return ['Не прошло', f]; }))), null);
  } else if (step.id === 'copy') {
    if (!wbCopySheetTo_(ss, step.sheet, fbsBook_(), null)) throw new Error('лист не скопирован в главную книгу');
  } else if (step.id === 'finish') {
    try { cmpHideRaw_(fbsBook_(), null); } catch (eH) {}
    try { wbEnsureFbsFilters_(fbsBook_(), null); } catch (eF) {}
  }
}

/** Ключи дней (yyyy-MM-dd) из первой колонки. */
function cmpDayKeys_(sheet, rows) {
  return sheet.getRange(2, 1, rows, 1).getValues().map(function(r) { return wbDateKey_(r[0]); });
}

/**
 * «FBS Остатки»: дописывает только то, чего на рабочем листе ещё нет, последний день обновляет.
 * Строки листа идут в том же порядке, что и в сыром FBS_Остатки.
 * Возвращает дату последнего снимка (dd.MM.yyyy).
 */
function cmpSyncStocks_(ss, log) {
  var name = 'FBS Остатки';
  var raw = ss.getSheetByName('FBS_Остатки');
  if (!raw || raw.getLastRow() < 2) {
    log.push([name, 'нет данных — лист не писали']);
    return '';
  }
  var rawRows = raw.getLastRow() - 1;
  var rawCols = raw.getLastColumn();
  var rawHead = raw.getRange(1, 1, 1, rawCols).getValues()[0];
  var rawDays = cmpDayKeys_(raw, rawRows);
  var lastDay = rawDays[rawRows - 1];
  var dayText = lastDay.split('-').reverse().join('.');

  var head = cmpEnrichStocks_(ss, [rawHead, []], null)[0];
  if (typeof wbMapHeaders_ === 'function') head = wbMapHeaders_(head, name);

  var work = ss.getSheetByName(name);
  var start = 0;
  if (work && work.getLastRow() > 1 && work.getLastColumn() === head.length) {
    var workHead = work.getRange(1, 1, 1, head.length).getValues()[0];
    if (workHead.join('|') === head.join('|')) {
      var workDays = cmpDayKeys_(work, work.getLastRow() - 1);
      while (start < rawRows && start < workDays.length && rawDays[start] === workDays[start]) start++;
      var dayStart = rawRows - 1;
      while (dayStart > 0 && rawDays[dayStart - 1] === lastDay) dayStart--;
      if (dayStart < start) start = dayStart;
    }
  }

  var part = raw.getRange(start + 2, 1, rawRows - start, rawCols).getValues();
  var table = cmpEnrichStocks_(ss, [rawHead].concat(part), null);
  if (!start) {
    cmpWrite_(ss, name, table, log);
    cmpFormatOrderCalcCols_(ss, name);
  } else {
    var rows = wbFormatSheetDates_(table).slice(1);
    wbClearFilter_(work);
    wbWriteRowsAt_(work, start + 2, rows, head.length);
    wbTrimBelow_(work, rawRows + 1);
    work.getRange(start + 2, 1, rows.length, 1).setNumberFormat('dd.mm.yyyy');
    ['Вес, кг за 1 шт', 'Вес, кг за 1 шт сумма'].forEach(function(h) {
      var c = head.indexOf(h);
      if (c >= 0) work.getRange(start + 2, c + 1, rows.length, 1).setNumberFormat('#,##0.00');
    });
    wbEnsureFilter_(work);
  }
  log.push([name, 'история ' + rawRows + ' строк, записано ' + (rawRows - start) + ', последний день ' + dayText]);
  return dayText;
}

function setupFbsDailyTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'updateFbsDaily') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('updateFbsDaily')
    .timeBased()
    .atHour(8)
    .everyDays(1)
    .create();
  var msg = 'Ежедневный триггер updateFbsDaily на 8:00 (' + Session.getScriptTimeZone() + ').';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

function composeFbsReports(silent) {
  PropertiesService.getScriptProperties().deleteProperty('FBS_COMPOSE_STATE');
  var done = cmpRunSteps_();
  var url = fbsSidecar_().getUrl();
  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert(done
        ? 'Сборка FBS закончена, листы в главной книге обновлены.'
        : 'Сборка FBS идёт по шагам и закончится сама через несколько минут.');
    } catch (e) {
      Logger.log('UI недоступен: ' + e);
    }
  }
  return url;
}

function unhideRawFbsSheets() {
  var ss = fbsBook_();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    try { sheets[i].showSheet(); } catch (e) {}
  }
}

function cmpBuildSupplies_(ss, log) {
  var raw = cmpReadMaps_(ss, 'FBS_Поставки');
  var qr = cmpIndexBy_(cmpReadMaps_(ss, 'FBS_Поставки_QR').rows, ['supplyId', 'id']);
  var boxes = cmpGroupBy_(cmpReadMaps_(ss, 'FBS_Поставки_короба').rows, ['supplyId']);
  var stickers = cmpIndexBy_(cmpReadMaps_(ss, 'FBS_Поставки_стикеры_коробов').rows, ['supplyId']);

  log.push(['Сырые поставки', String(raw.rows.length)]);
  log.push(['QR / короба / стикеры коробов', Object.keys(qr).length + ' / ' + Object.keys(boxes).length + ' / ' + Object.keys(stickers).length]);

  var rows = [CMP_SUPPLY_COLS.slice()];
  for (var i = 0; i < raw.rows.length; i++) {
    var s = raw.rows[i];
    var sid = String(cmpGet_(s, ['id', 'supplyId', 'ID поставки', 'supplyID', 'incomeID']) || '');
    if (!sid) continue;
    var boxList = boxes[sid] || [];
    var trbxIds = [];
    for (var b = 0; b < boxList.length; b++) {
      var tid = cmpGet_(boxList[b], ['trbxId', 'id']);
      if (tid !== '') trbxIds.push(String(tid));
    }
    var qrRow = qr[sid] || {};
    var stRow = stickers[sid] || {};
    var rec = {
      id: sid,
      name: cmpGet_(s, ['name']),
      done: cmpGet_(s, ['done']),
      done_name: cmpGet_(s, ['done_name']),
      isB2b: cmpGet_(s, ['isB2b']),
      createdAt: cmpGet_(s, ['createdAt']),
      closedAt: cmpGet_(s, ['closedAt']),
      scanDt: cmpGet_(s, ['scanDt']),
      cargoType: cmpGet_(s, ['cargoType']),
      cargoType_name: cmpGet_(s, ['cargoType_name']),
      crossBorderType: cmpGet_(s, ['crossBorderType']),
      crossBorderType_name: cmpGet_(s, ['crossBorderType_name']),
      destinationOfficeId: cmpGet_(s, ['destinationOfficeId']),
      ordersCount: cmpGet_(s, ['ordersCount']),
      trbxCount: trbxIds.length || cmpGet_(s, ['trbxCount']),
      trbxId: trbxIds.join(', '),
      barcode: cmpGet_(qrRow, ['barcode']) || cmpGet_(stRow, ['barcode']) || sid,
      rejectDt: cmpGet_(s, ['rejectDt']),
      recommendedWh: cmpGet_(s, ['recommendedWh']),
      isPickupPointShipment: cmpGet_(s, ['isPickupPointShipment'])
    };
    rows.push(cmpObjToRow_(rec, CMP_SUPPLY_COLS));
  }
  return rows;
}

function cmpBuildOrders_(ss, log) {
  var main = cmpReadMaps_(ss, 'FBS_Заказы');
  var news = cmpReadMaps_(ss, 'FBS_Заказы_новые');
  var statuses = cmpIndexBy_(cmpReadMaps_(ss, 'FBS_Заказы_статусы').rows, ['id']);
  var stickers = cmpIndexBy_(cmpReadMaps_(ss, 'FBS_Заказы_стикеры').rows, ['orderId', 'id']);
  var bridge = cmpReadMaps_(ss, 'FBS_Поставки_заказы').rows;

  var byId = {};
  var order = [];
  function addAll(list, fallbackSource) {
    for (var i = 0; i < list.length; i++) {
      var id = String(cmpGet_(list[i], ['id', 'orderId', 'orderID']) || '');
      if (!id) continue;
      if (!byId[id]) {
        byId[id] = list[i];
        if (fallbackSource && !cmpGet_(byId[id], ['source'])) byId[id].source = fallbackSource;
        order.push(id);
      }
    }
  }
  addAll(main.rows, 'orders_30d');
  addAll(news.rows, 'new');

  var supplyByOrder = {};
  for (var b = 0; b < bridge.length; b++) {
    var oid = String(cmpGet_(bridge[b], ['orderId', 'id']) || '');
    var sid = cmpGet_(bridge[b], ['supplyId']);
    if (oid && sid !== '') supplyByOrder[oid] = sid;
    if (oid && !byId[oid]) {
      byId[oid] = { id: oid, supplyId: sid, source: 'supply_order_ids' };
      order.push(oid);
    }
  }

  log.push(['Заказы журнал / новые / статусы / стикеры',
    main.rows.length + ' / ' + news.rows.length + ' / ' + Object.keys(statuses).length + ' / ' + Object.keys(stickers).length]);
  log.push(['Заказов после склейки', String(order.length)]);

  var calc = cmpLoadOrderCalcMaps_(ss);
  log.push(['Справочники артикул / вес / регион / склады',
    Object.keys(calc.nmIdToArticle).length + ' / ' +
    Object.keys(calc.weightByArticle).length + ' / ' +
    Object.keys(calc.warehouseToRegion).length + ' / ' +
    Object.keys(calc.warehouseIdToName).length]);

  var rows = [CMP_ORDER_COLS.slice()];
  for (var i = 0; i < order.length; i++) {
    var id = order[i];
    var o = byId[id] || {};
    var st = statuses[id] || {};
    var sk = stickers[id] || {};
    var supplier = cmpGet_(o, ['supplierStatus']) || cmpGet_(st, ['supplierStatus']);
    var wb = cmpGet_(o, ['wbStatus']) || cmpGet_(st, ['wbStatus']);
    var nmId = cmpGet_(o, ['nmId', 'nmID']);
    var sellerArticle = cmpGet_(o, ['article']);
    var createdAt = cmpGet_(o, ['createdAt']);
    var warehouseId = cmpGet_(o, ['warehouseId']);
    var officeId = cmpGet_(o, ['officeId']);
    var calcs = cmpCalcOrderRow_(calc, nmId, sellerArticle, createdAt, warehouseId, officeId, o);
    var rec = {
      id: id,
      rid: cmpGet_(o, ['rid']),
      createdAt: createdAt,
      article: sellerArticle,
      nmId: nmId,
      chrtId: cmpGet_(o, ['chrtId']),
      skus: cmpGet_(o, ['skus']),
      warehouseId: warehouseId,
      officeId: officeId,
      supplyId: cmpGet_(o, ['supplyId']) || supplyByOrder[id] || '',
      supplierStatus: supplier,
      supplierStatus_name: cmpGet_(o, ['supplierStatus_name']) || cmpGet_(st, ['supplierStatus_name']) || (CMP_SUPPLIER[supplier] || ''),
      wbStatus: wb,
      wbStatus_name: cmpGet_(o, ['wbStatus_name']) || cmpGet_(st, ['wbStatus_name']) || (CMP_WB[wb] || ''),
      price_rub: cmpGet_(o, ['price_rub']),
      finalPrice_rub: cmpGet_(o, ['finalPrice_rub']),
      salePrice_rub: cmpGet_(o, ['salePrice_rub']),
      deliveryType: cmpGet_(o, ['deliveryType']),
      cargoType_name: cmpGet_(o, ['cargoType_name']),
      isB2b: cmpGet_(o, ['isB2b']),
      sticker_partA: cmpGet_(sk, ['partA']),
      sticker_partB: cmpGet_(sk, ['partB']),
      sticker_barcode: cmpGet_(sk, ['barcode']),
      source: cmpGet_(o, ['source']),
      comment: cmpGet_(o, ['comment']),
      isCancellable: cmpGet_(o, ['isCancellable']) || cmpGet_(st, ['isCancellable']),
      orderUid: cmpGet_(o, ['orderUid']),
      scanPrice: cmpGet_(o, ['scanPrice']),
      'Артикул': calcs.article,
      'Дата': calcs.date,
      'Вес, кг за 1 шт': calcs.weightPerUnit,
      'Вес, кг за 1 шт сумма': calcs.totalWeight,
      'Регион поставки': calcs.region
    };
    rows.push(cmpObjToRow_(rec, CMP_ORDER_COLS));
  }
  return rows;
}

function cmpBuildComposition_(ss, supplyRows, orderRows, log) {
  var bridge = cmpReadMaps_(ss, 'FBS_Поставки_заказы').rows;
  var supplyMap = cmpIndexBy_(cmpRowsToMaps_(supplyRows), ['id']);
  var orderMap = cmpIndexBy_(cmpRowsToMaps_(orderRows), ['id']);

  var pairs = [];
  var seen = {};
  function addPair(sid, oid) {
    sid = String(sid || '');
    oid = String(oid || '');
    if (!sid || !oid) return;
    var key = sid + '|' + oid;
    if (seen[key]) return;
    seen[key] = true;
    pairs.push({ supplyId: sid, orderId: oid });
  }

  for (var i = 0; i < bridge.length; i++) {
    addPair(cmpGet_(bridge[i], ['supplyId']), cmpGet_(bridge[i], ['orderId', 'id']));
  }

  var orders = cmpRowsToMaps_(orderRows);
  for (var o = 0; o < orders.length; o++) {
    addPair(cmpGet_(orders[o], ['supplyId']), cmpGet_(orders[o], ['id']));
  }

  log.push(['Строк состава поставки', String(pairs.length)]);

  var rows = [CMP_COMP_COLS.slice()];
  for (var p = 0; p < pairs.length; p++) {
    var sid = pairs[p].supplyId;
    var oid = pairs[p].orderId;
    var s = supplyMap[sid] || {};
    var ord = orderMap[oid] || {};
    var rec = {
      supplyId: sid,
      supplyName: cmpGet_(s, ['name']),
      done_name: cmpGet_(s, ['done_name']),
      trbxId: cmpGet_(s, ['trbxId']),
      supplyCreatedAt: cmpGet_(s, ['createdAt']),
      supplyClosedAt: cmpGet_(s, ['closedAt']),
      orderId: oid,
      article: cmpGet_(ord, ['article']),
      nmId: cmpGet_(ord, ['nmId']),
      chrtId: cmpGet_(ord, ['chrtId']),
      skus: cmpGet_(ord, ['skus']),
      supplierStatus_name: cmpGet_(ord, ['supplierStatus_name']),
      wbStatus_name: cmpGet_(ord, ['wbStatus_name']),
      price_rub: cmpGet_(ord, ['price_rub']),
      finalPrice_rub: cmpGet_(ord, ['finalPrice_rub']),
      orderCreatedAt: cmpGet_(ord, ['createdAt']),
      warehouseId: cmpGet_(ord, ['warehouseId']),
      есть_в_заказах: cmpGet_(ord, ['article']) !== '' || cmpGet_(ord, ['nmId']) !== '' ? 'Да' : 'Нет',
      'Артикул': cmpGet_(ord, ['Артикул']),
      'Дата': cmpGet_(ord, ['Дата']),
      'Вес, кг за 1 шт': cmpGet_(ord, ['Вес, кг за 1 шт']),
      'Вес, кг за 1 шт сумма': cmpGet_(ord, ['Вес, кг за 1 шт сумма'])
    };
    rows.push(cmpObjToRow_(rec, CMP_COMP_COLS));
  }
  return rows;
}

function cmpBuildService_(ss, log) {
  var out = [['раздел', 'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8']];
  var width = 9;

  function addSection(title, table) {
    if (!table || table.length < 2) return;
    out.push([title]);
    for (var r = 0; r < table.length; r++) {
      var row = [r === 0 ? '  заголовок' : ''].concat(table[r]);
      while (row.length < width) row.push('');
      if (row.length > width) {
        width = row.length;
        for (var i = 0; i < out.length; i++) {
          while (out[i].length < width) out[i].push('');
        }
      }
      out.push(row);
    }
    out.push([]);
  }

  addSection('Сборка ' + new Date().toISOString(), log);
  return out;
}

function cmpReadMaps_(ss, name) {
  var table = cmpReadTable_(ss, [name]);
  if (!table || table.length < 2) return { name: name, headers: [], rows: [] };
  var headers = table[0].map(function(h) { return String(h || ''); });
  var rows = [];
  for (var i = 1; i < table.length; i++) {
    var obj = {};
    var empty = true;
    for (var c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      obj[headers[c]] = table[i][c];
      if (table[i][c] !== '' && table[i][c] !== null && table[i][c] !== undefined) empty = false;
    }
    if (!empty) rows.push(obj);
  }
  return { name: name, headers: headers, rows: rows };
}

function cmpReadTable_(ss, names) {
  var table = wbReadSheet_(ss, names);
  return table && table.length ? table : null;
}

function cmpRowsToMaps_(table) {
  if (!table || table.length < 2) return [];
  var headers = table[0];
  var out = [];
  for (var i = 1; i < table.length; i++) {
    var obj = {};
    for (var c = 0; c < headers.length; c++) obj[headers[c]] = table[i][c];
    out.push(obj);
  }
  return out;
}

function cmpIndexBy_(rows, keys) {
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var id = String(cmpGet_(rows[i], keys) || '');
    if (id) map[id] = rows[i];
  }
  return map;
}

function cmpGroupBy_(rows, keys) {
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var id = String(cmpGet_(rows[i], keys) || '');
    if (!id) continue;
    if (!map[id]) map[id] = [];
    map[id].push(rows[i]);
  }
  return map;
}

function cmpGet_(obj, names) {
  if (!obj) return '';
  if (typeof wbPickObj_ === 'function') return wbPickObj_(obj, names);
  if (typeof names === 'string') names = [names];
  var keys = Object.keys(obj);
  var lower = {};
  for (var k = 0; k < keys.length; k++) lower[String(keys[k]).toLowerCase()] = obj[keys[k]];

  for (var i = 0; i < names.length; i++) {
    var want = String(names[i]);
    var v = obj[want];
    if (v === undefined) v = lower[want.toLowerCase()];
    if (v === undefined || v === null || v === '') continue;
    return v;
  }
  for (var j = 0; j < names.length; j++) {
    var v2 = obj[names[j]];
    if (v2 === undefined) v2 = lower[String(names[j]).toLowerCase()];
    if (v2 === 0 || v2 === false) return v2;
  }
  return '';
}

function cmpObjToRow_(obj, cols) {
  var row = [];
  for (var i = 0; i < cols.length; i++) row.push(obj[cols[i]] !== undefined && obj[cols[i]] !== null ? obj[cols[i]] : '');
  return row;
}

var CMP_CALC_CACHE_ = null;
function cmpLoadOrderCalcMaps_(ss) {
  if (CMP_CALC_CACHE_) return CMP_CALC_CACHE_;
  var main = ss;
  try { main = SpreadsheetApp.getActiveSpreadsheet() || ss; } catch (e) {}
  var maps = {
    nmIdToArticle: {},
    weightByArticle: {},
    warehouseToRegion: {},
    warehouseIdToName: {},
    warehouseIdToOfficeId: {},
    officeById: {}
  };

  var products = cmpReadSheetValues_(main, 'Товары');
  if (products.length < 2) throw new Error('не прочитан лист «Товары»');
  if (products.length > 1) {
    var pH = products[0];
    var nmCol = cmpHeaderIndex_(pH, ['nmID', 'nmId', 'nm_id', 'Артикул WB'], 0);
    var artCol = cmpHeaderIndex_(pH, ['Ваш артикул', 'Арт. продавца', 'vendorCode'], 2);
    for (var i = 1; i < products.length; i++) {
      var nmId = cmpNormKey_(products[i][nmCol]);
      if (!nmId) continue;
      maps.nmIdToArticle[nmId] = products[i][artCol] || '';
    }
  }

  var weights = cmpReadSheetValues_(main, 'Товар+Вес');
  if (weights.length < 2) throw new Error('не прочитан лист «Товар+Вес»');
  if (weights.length > 1) {
    var wH = weights[0];
    var artWCol = cmpHeaderIndex_(wH, ['Артикул', 'артикул'], 0);
    var weightCol = -1;
    for (var c = 0; c < wH.length; c++) {
      if (String(wH[c] || '') === 'Вес, кг за 1 шт') {
        weightCol = c;
        break;
      }
    }
    if (weightCol < 0) weightCol = cmpHeaderIndex_(wH, ['Вес, кг за 1 шт'], 1);
    for (var r = 1; r < weights.length; r++) {
      var art = cmpNormKey_(weights[r][artWCol]);
      if (!art) continue;
      var wgt = parseFloat(weights[r][weightCol]);
      maps.weightByArticle[art] = isNaN(wgt) ? 0 : wgt;
    }
  }

  var regions = cmpReadSheetValues_(main, 'Регион поставки');
  if (regions.length > 1) {
    var rH = regions[0];
    var whCol = cmpHeaderIndex_(rH, ['Склад'], 0);
    var regCol = cmpHeaderIndex_(rH, ['Регион поставки'], 1);
    for (var g = 1; g < regions.length; g++) {
      var whName = cmpNormKey_(regions[g][whCol]);
      if (!whName) continue;
      maps.warehouseToRegion[whName] = regions[g][regCol] || '';
    }
  }

  var whRows = cmpReadMaps_(ss, 'FBS_Склады').rows;
  for (var w = 0; w < whRows.length; w++) {
    var wid = cmpNormKey_(cmpGet_(whRows[w], ['id', 'ID', 'warehouseId']));
    if (!wid) continue;
    maps.warehouseIdToName[wid] = cmpGet_(whRows[w], ['name']) || '';
    maps.warehouseIdToOfficeId[wid] = cmpGet_(whRows[w], ['officeId']) || '';
  }

  var ofRows = cmpReadMaps_(ss, 'FBS_Офисы').rows;
  for (var o = 0; o < ofRows.length; o++) {
    var oid = cmpNormKey_(cmpGet_(ofRows[o], ['id', 'officeId']));
    if (!oid) continue;
    maps.officeById[oid] = {
      name: cmpGet_(ofRows[o], ['name']) || '',
      city: cmpGet_(ofRows[o], ['city']) || '',
      federalDistrict: cmpGet_(ofRows[o], ['federalDistrict']) || ''
    };
  }

  CMP_CALC_CACHE_ = maps;
  return maps;
}

function cmpCalcOrderRow_(maps, nmId, sellerArticle, createdAt, warehouseId, officeId, raw) {
  var article = maps.nmIdToArticle[cmpNormKey_(nmId)] || '';
  var dateVal = '';
  if (typeof wbDate_ === 'function') dateVal = wbDate_(createdAt);
  else dateVal = createdAt || '';

  var qty = Number(cmpGet_(raw, ['qty', 'quantity']) || 1);
  if (!qty) qty = 1;

  var weightPerUnit = cmpWeightByArticle_(maps.weightByArticle, sellerArticle);
  if (!weightPerUnit) weightPerUnit = cmpWeightByArticle_(maps.weightByArticle, article);

  var region = cmpRegionForOrder_(maps, warehouseId, officeId);

  return {
    article: article,
    date: dateVal,
    weightPerUnit: weightPerUnit,
    totalWeight: weightPerUnit * qty,
    region: region
  };
}

function cmpWeightByArticle_(weightByArticle, article) {
  var key = cmpNormKey_(article);
  if (!key) return 0;
  var w = weightByArticle[key];
  return w ? w : 0;
}

function cmpRegionForOrder_(maps, warehouseId, officeId) {
  var whKey = cmpNormKey_(warehouseId);
  var whName = maps.warehouseIdToName[whKey] || '';
  var region = cmpRegionFromName_(whName, maps.warehouseToRegion);
  if (region) return region;

  var oid = cmpNormKey_(officeId) || maps.warehouseIdToOfficeId[whKey] || '';
  var office = maps.officeById[oid];
  if (!office) return '';
  region = cmpRegionFromName_(office.name, maps.warehouseToRegion);
  if (region) return region;
  region = cmpRegionFromName_(office.city, maps.warehouseToRegion);
  if (region) return region;
  return office.federalDistrict || office.city || '';
}

function cmpRegionFromName_(name, warehouseToRegion) {
  if (!name) return '';
  var key = cmpNormKey_(name);
  if (warehouseToRegion[key]) return warehouseToRegion[key];
  for (var k in warehouseToRegion) {
    if (!k) continue;
    if (key.indexOf(k) !== -1 || k.indexOf(key) !== -1) return warehouseToRegion[k];
  }
  return '';
}

function cmpReadSheetValues_(ss, name) {
  if (!ss) return [];
  try {
    var sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 0) return sheet.getDataRange().getValues();
  } catch (e) {}
  return [];
}

function cmpHeaderIndex_(headers, names, fallback) {
  if (typeof wbColIdx_ === 'function') {
    var found = wbColIdx_(headers, names);
    if (found >= 0) return found;
  }
  for (var i = 0; i < names.length; i++) {
    var want = String(names[i]).toLowerCase();
    for (var c = 0; c < headers.length; c++) {
      if (String(headers[c] || '').toLowerCase() === want) return c;
    }
  }
  return fallback;
}

function cmpNormKey_(value) {
  if (value === undefined || value === null || value === '') return '';
  return String(value).trim().toLowerCase();
}

function cmpEnrichStocks_(ss, table, log) {
  if (!table || table.length < 2) return table;
  var calc = cmpLoadOrderCalcMaps_(ss);
  var srcHeaders = table[0];
  var extra = ['Артикул', 'Вес, кг за 1 шт', 'Вес, кг за 1 шт сумма'];
  var headers = srcHeaders.slice();
  for (var e = 0; e < extra.length; e++) {
    if (headers.indexOf(extra[e]) < 0) headers.push(extra[e]);
  }
  var col = {};
  for (var c = 0; c < headers.length; c++) col[String(headers[c])] = c;
  var vendorCol = cmpHeaderIndex_(srcHeaders, ['vendorCode', 'article', 'Арт. продавца', 'Арт. в заказе'], -1);
  var nmCol = cmpHeaderIndex_(srcHeaders, ['nmID', 'nmId', 'nm_id', 'Артикул WB'], -1);
  var amountCol = cmpHeaderIndex_(srcHeaders, ['amount'], -1);
  var out = [headers];
  for (var i = 1; i < table.length; i++) {
    var row = table[i].slice();
    while (row.length < headers.length) row.push('');
    var vendor = vendorCol >= 0 ? row[vendorCol] : '';
    var nmId = nmCol >= 0 ? row[nmCol] : '';
    var amount = amountCol >= 0 ? Number(String(row[amountCol]).replace(',', '.')) || 0 : 0;
    var article = calc.nmIdToArticle[cmpNormKey_(nmId)] || vendor || '';
    var w = cmpWeightByArticle_(calc.weightByArticle, vendor);
    if (!w) w = cmpWeightByArticle_(calc.weightByArticle, article);
    row[col['Артикул']] = article;
    row[col['Вес, кг за 1 шт']] = w;
    row[col['Вес, кг за 1 шт сумма']] = w * amount;
    out.push(row);
  }
  if (log) log.push(['FBS Остатки расчёт', 'добавлены Артикул / вес']);
  return out;
}

function cmpFormatOrderCalcCols_(ss, name) {
  if (!ss) return;
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() < 2) return;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var last = sheet.getLastRow() - 1;
  var dateCol = headers.indexOf('Дата') + 1;
  if (dateCol > 0) sheet.getRange(2, dateCol, last, 1).setNumberFormat('dd.mm.yyyy');
  var numberCols = ['Вес, кг за 1 шт', 'Вес, кг за 1 шт сумма'];
  for (var i = 0; i < numberCols.length; i++) {
    var col = headers.indexOf(numberCols[i]) + 1;
    if (col > 0) sheet.getRange(2, col, last, 1).setNumberFormat('#,##0.00');
  }
}

function cmpWrite_(ss, name, rows, log) {
  wbWriteSheetSafe_(ss, name, rows, log);
}

function cmpHideRaw_(ss, log) {
  var hidden = wbHideSheets_(ss, CMP_HIDE);
  try { wbHideSheets_(fbsSidecar_(), CMP_HIDE); } catch (e) {}
  if (log) log.push(['Скрыты сырые листы', hidden.join(', ')]);
}

function cmpDropJunk_(ss, log) {
  var dropped = wbDeleteSheets_(ss, CMP_DROP);
  try { wbDeleteSheets_(fbsSidecar_(), CMP_DROP); } catch (e) {}
  if (log && dropped.length) log.push(['Удалены лишние листы', dropped.join(', ')]);
}

