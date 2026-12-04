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

function isTodayEbd(date, type, now) {
  const today = churchDay(now);
  return date === today.date && type === ebd && today.weekday === gatherings[ebd].weekday;
}

function parseDate(value) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const date = new Date(value + 'T00:00:00Z');
  return Number.isFinite(+date) && date.toISOString().slice(0, 10) === value ? date : null;
}

function activePerson(person) {
  return !String(person.archivedAt || '').trim();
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

function createAttendanceRouter({ photoDirectory, requireAdmin, normalizePersonTags }) {
  const router = express.Router();
  const hasEbdTag = (person) => normalizePersonTags(person.tags).some((tag) => tag.toLowerCase() === 'ebd');
  const onEbdRoster = (person) => activePerson(person) && hasEbdTag(person);

  router.use(['/presenca', '/metrics/presenca'], (req, res, next) => {
    res.set('Cache-Control', 'private, no-store');
    next();
  });

  router.get('/presenca', async (req, res) => {
    const { date, weekday } = churchDay();
    const type = weekday === gatherings[ebd].weekday ? ebd : '';
    const people = [];
    let namedCount = 0;
    let extraCount = null;
    req.session.attendanceToken ||= crypto.randomUUID();

    if (type) {
      const data = await readData();
      const present = new Set(attendanceFor(data, date, type).map((record) => record.personId));
      namedCount = present.size;
      extraCount = data.ebdExtraCounts[date] ?? null;
      for (const person of data.people.filter(onEbdRoster)) {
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
      date, dateLabel: printDate.format(parseDate(date)), type, namedCount, extraCount,
      people: sortRoster(people), token: req.session.attendanceToken
    });
  });

  router.get('/presenca/foto', async (req, res, next) => {
    if (!isTodayEbd(req.query.data, req.query.culto)) return res.sendStatus(404);
    const data = await readData();
    const person = data.people.find((entry) => entry.id === req.query.pessoa && onEbdRoster(entry));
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
      if (!isTodayEbd(date, type, now)) {
        result = { status: 409 };
        return;
      }
      const person = data.people.find((entry) => entry.id === personId && onEbdRoster(entry));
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
      if (!isTodayEbd(date, type)) {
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
      unmarked.push(...data.people.filter((person) => {
        const added = person.createdAt && new Date(person.createdAt);
        const archived = person.archivedAt && new Date(person.archivedAt);
        return !presentIds.has(person.id)
          && (type !== ebd || hasEbdTag(person))
          && (!Number.isFinite(+added) || churchDay(added).date <= date)
          && (Number.isFinite(+archived) ? churchDay(archived).date > date : activePerson(person));
      }));
    }
    res.render('attendance-report', {
      activeTab: 'metrics', date, today: today.date, type, gatherings, validGathering, extraCount,
      present: sortRoster(present), unmarked: sortRoster(unmarked)
    });
  });

  return router;
}

module.exports = { createAttendanceRouter, gatherings, localPhotoFilename };
