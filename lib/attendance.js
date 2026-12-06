const crypto = require('crypto');
const path = require('path');
const express = require('express');
const { readData, updateData } = require('./dataStore');

const ebd = 'sun_am';
const gatherings = {
  sun_am: { label: 'EBD', weekday: 'Sun' },
  sun_pm: { label: 'Culto de domingo à noite', weekday: 'Sun' },
  wed: { label: 'Culto de quarta-feira à noite', weekday: 'Wed' }
};
const churchClock = new Intl.DateTimeFormat('en', {
  timeZone: 'America/Porto_Velho',
  weekday: 'short', year: 'numeric', month: '2-digit', day: '2-digit'
});
const printDate = new Intl.DateTimeFormat('pt-BR', {
  timeZone: 'UTC', dateStyle: 'full'
});
const undoWindowMs = 12_000;

function churchDay(now = new Date()) {
  const { weekday, year, month, day } = Object.fromEntries(
    churchClock.formatToParts(now).map(({ type, value }) => [type, value])
  );
  return { date: `${year}-${month}-${day}`, weekday };
}

function canRecordEbd(date, type, today, canEditPast) {
  const selected = parseDate(date);
  return type === ebd && selected?.getUTCDay() === 0 &&
    (canEditPast ? date <= today : date === today);
}

function parseDate(value) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const date = new Date(value + 'T00:00:00Z');
  return Number.isFinite(+date) && date.toISOString().slice(0, 10) === value ? date : null;
}

function mostRecentSunday(date) {
  const sunday = parseDate(date);
  sunday.setUTCDate(sunday.getUTCDate() - sunday.getUTCDay());
  return sunday.toISOString().slice(0, 10);
}

function personDate(value) {
  if (!value) return '';
  if (parseDate(value)) return value;
  const stamp = new Date(value);
  return Number.isFinite(+stamp) ? churchDay(stamp).date : '';
}

function wasOnRoster(person, date) {
  const added = personDate(person.createdAt);
  const archived = String(person.archivedAt || '').trim();
  return (!added || added <= date) && (!archived || personDate(archived) > date);
}

function sortRoster(people) {
  return people.sort((a, b) => a.name.localeCompare(b.name, 'pt-BR'));
}

function attendanceFor(data, date, type) {
  return (data.attendanceCheckIns || []).filter((record) =>
    record.serviceDate === date && record.serviceType === type
  );
}

function localPhotoFilename(photo) {
  return String(photo || '').trim().match(
    /^(?:https:\/\/)?\/static\/uploads\/people\/([\w.-]+\.(?:jpe?g|png|webp|gif))$/i
  )?.[1];
}

function createAttendanceRouter({ photoDirectory, requireAdmin, normalizePersonTags, normalizeMembershipType }) {
  const router = express.Router();
  const belongsToEbd = (person) => ['Membro', 'Membro Votante'].includes(normalizeMembershipType(person.membershipType))
    || normalizePersonTags(person.tags).some((tag) => tag.toLowerCase() === 'ebd');
  const onEbdRoster = (person, date) => belongsToEbd(person) && wasOnRoster(person, date);

  router.use(['/presenca', '/metrics/presenca'], (req, res, next) => {
    res.set('Cache-Control', 'private, no-store');
    next();
  });

  router.use('/presenca', (req, res, next) => {
    res.locals.canEditPast = res.locals.isAdmin || req.session.role === 'volunteer';
    next();
  });

  router.get('/presenca', async (req, res) => {
    const today = churchDay().date;
    const { canEditPast } = res.locals;
    const requestedDate = canEditPast ? req.query.data ?? mostRecentSunday(today) : today;
    const requestedType = canEditPast ? req.query.culto ?? ebd : ebd;
    const date = parseDate(requestedDate) ? requestedDate : mostRecentSunday(today);
    const type = canRecordEbd(requestedDate, requestedType, today, canEditPast) ? ebd : '';
    const people = [];
    let namedCount = 0;
    let extraCount = null;
    req.session.attendanceToken ||= crypto.randomUUID();

    if (type) {
      const data = await readData();
      const present = new Set(attendanceFor(data, date, type).map((record) => record.personId));
      namedCount = present.size;
      extraCount = data.ebdExtraCounts[date] ?? null;
      for (const person of data.people.filter((entry) => onEbdRoster(entry, date))) {
        const name = String(person.name || '').trim() || 'Sem nome';
        const photo = String(person.photoUrl || '').trim();
        people.push({
          id: person.id, name, present: present.has(person.id),
          initials: name.split(/\s+/).filter((_, index, words) => index === 0 || index === words.length - 1)
            .map((word) => Array.from(word)[0]).join('').toLocaleUpperCase('pt-BR'),
          photo: localPhotoFilename(photo)
            ? '/presenca/foto?' + new URLSearchParams({ pessoa: person.id, data: date, culto: type })
            : /^(?:https?:\/\/|data:image\/(?:jpeg|png|webp|gif);base64,)/i.test(photo) ? photo : ''
        });
      }
    }

    res.render('attendance', {
      date, today, dateLabel: printDate.format(parseDate(date)), type, namedCount, extraCount,
      people: sortRoster(people), token: req.session.attendanceToken
    });
  });

  router.get('/presenca/foto', async (req, res, next) => {
    const { data: date, culto: type, pessoa: personId } = req.query;
    if (!canRecordEbd(date, type, churchDay().date, res.locals.canEditPast)) return res.sendStatus(404);
    const data = await readData();
    const person = data.people.find((entry) => entry.id === personId && onEbdRoster(entry, date));
    const filename = localPhotoFilename(person?.photoUrl);
    if (!filename) return res.sendStatus(404);
    res.set('X-Content-Type-Options', 'nosniff');
    res.sendFile(path.join(photoDirectory, filename), { cacheControl: false }, (error) => {
      if (error?.status === 404 && !res.headersSent) return res.sendStatus(404);
      if (error) next(error);
    });
  });

  router.post(['/presenca/marcar', '/presenca/desfazer'], async (req, res) => {
    const token = req.session.attendanceToken;
    if (!token || req.get('X-Attendance-Token') !== token) return res.sendStatus(403);

    const { date, type, personId, actionId } = req.body || {};
    if (typeof personId !== 'string' || typeof actionId !== 'string' ||
        !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(actionId)) {
      return res.sendStatus(400);
    }

    const undo = req.path === '/presenca/desfazer';
    const actionKey = crypto.createHash('sha256').update(token + actionId).digest('hex');
    let result;
    await updateData((data) => {
      const now = new Date();
      if (!canRecordEbd(date, type, churchDay(now).date, res.locals.canEditPast)) {
        result = { status: 409 };
        return;
      }
      const person = data.people.find((entry) => entry.id === personId && onEbdRoster(entry, date));
      if (!person) {
        result = { status: 404 };
        return;
      }
      const existing = attendanceFor(data, date, type).find((entry) => entry.personId === personId);
      const canUndo = existing?.actionKey === actionKey && +now - Date.parse(existing.markedAt) < undoWindowMs;

      if (undo) {
        if (canUndo) data.attendanceCheckIns = data.attendanceCheckIns.filter((entry) => entry !== existing);
        result = { present: Boolean(existing && !canUndo) };
      } else if (existing) {
        result = { present: true, undoMs: canUndo ? undoWindowMs - (+now - Date.parse(existing.markedAt)) : 0 };
      } else {
        data.attendanceCheckIns ||= [];
        data.attendanceCheckIns.push({
          serviceDate: date, serviceType: type, personId, name: person.name,
          actionKey, markedAt: now.toISOString()
        });
        result = { present: true, undoMs: undoWindowMs };
      }
    });
    if (result.status) return res.sendStatus(result.status);
    return res.json(result);
  });

  router.post('/presenca/contagem', async (req, res) => {
    const token = req.session.attendanceToken;
    if (!token || req.get('X-Attendance-Token') !== token) return res.sendStatus(403);

    const { date, type, count, previousCount } = req.body || {};
    if (!Number.isSafeInteger(count) || count < 0 ||
        (previousCount !== null && (!Number.isSafeInteger(previousCount) || previousCount < 0))) {
      return res.sendStatus(400);
    }

    let result;
    await updateData((data) => {
      if (!canRecordEbd(date, type, churchDay().date, res.locals.canEditPast)) {
        result = { status: 409 };
        return;
      }
      const savedCount = data.ebdExtraCounts[date] ?? null;
      if (savedCount !== previousCount && savedCount !== count) {
        result = { status: 409, count: savedCount };
        return;
      }
      data.ebdExtraCounts[date] = count;
      result = { status: 200, count };
    });
    return res.status(result.status).json({ count: result.count });
  });

  router.get('/metrics/presenca', requireAdmin, async (req, res) => {
    const today = churchDay();
    const date = parseDate(req.query.data) ? req.query.data : today.date;
    const type = req.query.culto || ebd;
    const weekday = parseDate(date).toUTCString().slice(0, 3);
    const validGathering = date <= today.date && gatherings[type]?.weekday === weekday;
    const present = [];
    const unmarked = [];
    let extraCount = null;
    if (validGathering) {
      const data = await readData();
      if (type === ebd) extraCount = data.ebdExtraCounts[date] ?? null;
      const records = attendanceFor(data, date, type);
      const people = new Map(data.people.map((person) => [person.id, person]));
      const presentIds = new Set(records.map((record) => record.personId));
      present.push(...records.map((record) => ({
        name: people.get(record.personId)?.name || record.name || 'Sem nome'
      })));
      unmarked.push(...data.people.filter((person) =>
        !presentIds.has(person.id) && (type !== ebd || belongsToEbd(person)) && wasOnRoster(person, date)
      ));
    }
    res.render('attendance-report', {
      activeTab: 'metrics', date, today: today.date, type, gatherings, validGathering, extraCount,
      present: sortRoster(present), unmarked: sortRoster(unmarked)
    });
  });

  return router;
}

module.exports = { createAttendanceRouter, gatherings, localPhotoFilename };
