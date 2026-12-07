// Развернуть как веб-приложение от имени Ильи; у аккаунта должен быть доступ
// на изменение таблицы и доступ к основному календарю.
const SPREADSHEET_ID = '1r5-hsnzBsU0tZzM8JGgqcF2dYw4hkSx2_hwACWsTZjs';
const SHEET_NAME = 'Илья Чурилов';

function result_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  try {
    // Страница запрашивает расписание каждые 30 секунд. Этот запрос запускает
    // календарную синхронизацию, но ошибка календаря не ломает показ слотов.
    try { syncConfirmedCalendar_(); }
    catch (calendarError) { Logger.log('Ошибка синхронизации календаря: ' + calendarError.message); }
    return result_({ok:true, slots:readSlots_().map(s=>({id:s.id,week:s.week,day:s.day,time:s.time,occupied:s.occupied,confirmed:s.status==='Подтверждён'}))});
  }
  catch (error) { return result_({ok:false, error:'Не удалось загрузить расписание.'}); }
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    return result_(change_(data));
  } catch (error) {
    return result_({ok:false, error:'Не удалось сохранить запись. Обновите страницу и попробуйте снова.'});
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}
function sheet_() { return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME); }
function readSlots_() {
  const rows = sheet_().getDataRange().getDisplayValues();
  let week='', day='', inSlots=false;
  const result=[];
  rows.forEach((cells, index) => {
    const a=String(cells[0]||'').trim();
    if (/^(?:НЕДЕЛЯ\s+\d|ФИНАЛ(?:\s|[|—–-]|$))/i.test(a)) { week=a; inSlots=false; }
    else if (/^(ПОНЕДЕЛЬНИК|ВТОРНИК|СРЕДА|ЧЕТВЕРГ|ПЯТНИЦА|СУББОТА|ВОСКРЕСЕНЬЕ),/i.test(a)) { day=a; inSlots=false; }
    else if (a==='№ слота') { inSlots=true; }
    else if (inSlots && /^\d+$/.test(a)) {
      const time=String(cells[1]||'').trim();
      if (time) result.push({id:index+1,week:week,day:day,time:time,team:String(cells[2]||''),name:String(cells[3]||''),status:String(cells[4]||''),comment:String(cells[5]||''), occupied:Boolean(cells[2]||cells[3]||cells[4]||cells[5])});
    } else if (a) { inSlots=false; }
  });
  return result;
}
function digest_(token) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,token,Utilities.Charset.UTF_8).map(n => ('0'+((n+256)%256).toString(16)).slice(-2)).join('');
}
function change_(data) {
  if (!data || !['book','cancel'].includes(data.action) || !Number.isInteger(data.id) || !/^[a-f0-9]{64}$/.test(data.token||'')) return {ok:false,error:'Некорректный запрос.'};
  const slot=readSlots_().find(s=>s.id===data.id);
  if (!slot) return {ok:false,error:'Слот больше недоступен.'};
  const props=PropertiesService.getScriptProperties();
  const key='slot_'+SPREADSHEET_ID+'_'+slot.id, previous=props.getProperty(key);
  const cell=sheet_().getRange(slot.id,3,1,4);
  if (data.action==='book') {
    if (slot.occupied) return {ok:false,error:'Этот слот уже занят. Обновите расписание.'};
    const team=String(data.team||'').trim(), name=String(data.name||'').trim(), comment=String(data.comment||'').trim();
    if (!/^\d{1,3}(?:\.\d{1,2})?$/.test(team) || !name || name.length>120 || comment.length>300) return {ok:false,error:'Укажите номер и название команды.'};
    // Предотвращаем внедрение формул через поля формы.
    const safe=s=>/^[=+\-@]/.test(s)?"'"+s:s;
    props.setProperty(key,JSON.stringify({hash:digest_(data.token),week:slot.week,day:slot.day,time:slot.time,team:team,name:name,comment:comment}));
    try { cell.setValues([[team,safe(name),'Забронирован',safe(comment)]]); SpreadsheetApp.flush(); }
    catch(error) { props.deleteProperty(key); throw error; }
    return {ok:true};
  }
  let saved; try { saved=JSON.parse(previous); } catch (_) { saved=null; }
  if (!slot.occupied || !saved || saved.hash!==digest_(data.token) || saved.week!==slot.week || saved.day!==slot.day || saved.time!==slot.time || saved.team!==slot.team || saved.name!==slot.name || saved.comment!==slot.comment) return {ok:false,error:'Запись изменилась или принадлежит другому браузеру. Обратитесь к эксперту.'};
  if (slot.status && slot.status!=='Забронирован') return {ok:false,error:'Запись уже подтверждена, для изменения обратитесь к трекеру в чате.'};
  cell.clearContent(); SpreadsheetApp.flush(); props.deleteProperty(key);
  return {ok:true};
}

// Календарная часть API сайта. Проект должен выполняться от аккаунта Ильи,
// чтобы события попадали в его основной календарь.
const BOOKING_CALENDAR_YEAR = 2026;
const BOOKING_CALENDAR_TIMEZONE = 'Europe/Moscow';
const BOOKING_CALENDAR_EVENT_MINUTES = 60;
const BOOKING_CALENDAR_EVENT_PREFIX = 'booking_site_event_v1_';
const BOOKING_CALENDAR_SYNC_MINUTES = 5;

function bookingCalendarDate_(day, time) {
  const months = {'января':1,'февраля':2,'марта':3,'апреля':4,'мая':5,'июня':6,'июля':7,'августа':8,'сентября':9,'октября':10,'ноября':11,'декабря':12};
  const dateMatch = String(day).toLowerCase().match(/,\s*(\d{1,2})\s+([а-яё]+)/);
  const timeMatch = String(time).match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (!dateMatch || !timeMatch || !months[dateMatch[2]]) throw new Error('Не удалось разобрать дату или время: ' + day + ' ' + time);
  const month = months[dateMatch[2]], date = Number(dateMatch[1]), hour = Number(timeMatch[1]), minute = Number(timeMatch[2]);
  if (date < 1 || date > 31 || hour > 23 || minute > 59) throw new Error('Некорректная дата или время.');
  const start = new Date(Date.UTC(BOOKING_CALENDAR_YEAR, month - 1, date, hour - 3, minute));
  const actual = Utilities.formatDate(start, BOOKING_CALENDAR_TIMEZONE, 'yyyy-MM-dd HH:mm');
  const expected = BOOKING_CALENDAR_YEAR + '-' + String(month).padStart(2, '0') + '-' + String(date).padStart(2, '0') + ' ' + String(hour).padStart(2, '0') + ':' + String(minute).padStart(2, '0');
  if (actual !== expected) throw new Error('Несуществующая дата: ' + day);
  return start;
}

function syncConfirmedCalendar_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const calendar = CalendarApp.getDefaultCalendar();
    const slots = readSlots_();
    if (!slots.length) throw new Error('В таблице не найдено ни одного слота.');
    const props = PropertiesService.getScriptProperties(), all = props.getProperties(), desired = {}, keep = {};
    slots.filter(slot => slot.status === 'Подтверждён').forEach(slot => {
      const key = BOOKING_CALENDAR_EVENT_PREFIX + digest_(slot.week + '|' + slot.day + '|' + slot.time);
      let start;
      try { start = bookingCalendarDate_(slot.day, slot.time); }
      catch (error) { Logger.log('Строка ' + slot.id + ' пропущена: ' + error.message); return; }
      if (start.getTime() + BOOKING_CALENDAR_EVENT_MINUTES * 60000 <= Date.now()) {
        if (all[key]) keep[key] = true;
        return;
      }
      if (!slot.team) { Logger.log('Строка ' + slot.id + ' пропущена: в подтверждённой строке не указан номер команды.'); return; }
      if (desired[key]) { Logger.log('Строка ' + slot.id + ' пропущена: совпадающий слот ' + slot.day + ' ' + slot.time); return; }
      desired[key] = {
        row: slot.id,
        title: 'Хакатон · № ' + slot.team + (slot.name ? ' · ' + slot.name : ''),
        start: start,
        end: new Date(start.getTime() + BOOKING_CALENDAR_EVENT_MINUTES * 60000),
        description: 'Встреча с командой. Подтверждено в таблице, лист «' + SHEET_NAME + '», строка ' + slot.id + '.\n' + (slot.comment || '')
      };
    });

    Object.keys(desired).forEach(key => {
      const item = desired[key];
      let event = all[key] && calendar.getEventById(all[key]);
      // При переносе из прежнего синхронизатора находим существующее событие,
      // чтобы первый запуск сайта не создал копию.
      if (!event) {
        const marker = 'лист «' + SHEET_NAME + '», строка ' + item.row + '.';
        event = calendar.getEvents(new Date(item.start.getTime() - 86400000), new Date(item.end.getTime() + 86400000))
          .find(candidate => String(candidate.getDescription() || '').includes(marker));
      }
      if (event) {
        event.setTitle(item.title); event.setTime(item.start, item.end); event.setDescription(item.description);
        props.setProperty(key, event.getId());
      } else {
        event = calendar.createEvent(item.title, item.start, item.end, {description:item.description});
        props.setProperty(key, event.getId());
      }
    });

    Object.keys(all).filter(key => key.startsWith(BOOKING_CALENDAR_EVENT_PREFIX) && !desired[key] && !keep[key]).forEach(key => {
      const event = calendar.getEventById(all[key]);
      if (event) event.deleteEvent();
      props.deleteProperty(key);
    });
  } finally { lock.releaseLock(); }
}

// Запуск страницы после ручного подтверждения тоже синхронизирует календарь.
// Эти триггеры в том же проекте покрывают сценарий, когда страница закрыта.
function onBookingCalendarSheetEdit_() { syncConfirmedCalendar_(); }

function setupBookingCalendarSync() {
  CalendarApp.getDefaultCalendar().getId(); // запрашивает доступ к календарю при первом запуске
  ScriptApp.getProjectTriggers().forEach(trigger => {
    const name = trigger.getHandlerFunction();
    if (name === 'onBookingCalendarSheetEdit_' || name === 'syncConfirmedCalendar_') ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('onBookingCalendarSheetEdit_').forSpreadsheet(SPREADSHEET_ID).onEdit().create();
  ScriptApp.newTrigger('syncConfirmedCalendar_').timeBased().everyMinutes(BOOKING_CALENDAR_SYNC_MINUTES).create();
  syncConfirmedCalendar_();
  Logger.log('Готово: сайт записи и календарь синхронизируются каждые ' + BOOKING_CALENDAR_SYNC_MINUTES + ' минут и при правке таблицы.');
}
