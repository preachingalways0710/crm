const attendance = document.querySelector('.attendance');
const { date, type, token } = attendance.dataset;
const headcount = attendance.querySelector('.headcount');

function postAttendance(endpoint, payload) {
  return fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-Attendance-Token': token },
    body: JSON.stringify({ date, type, ...payload }),
    redirect: 'error',
    signal: AbortSignal.timeout(10_000)
  });
}

let namedCount = Number(headcount?.dataset.named || 0);
let extraCount = headcount?.dataset.extra ? Number(headcount.dataset.extra) : null;

function refreshTotal() {
  headcount.querySelector('[data-named-count]').textContent = namedCount;
  headcount.querySelector('[data-ebd-total]').textContent = namedCount + (extraCount ?? 0);
}

if (headcount) {
  const input = headcount.querySelector('input');
  const submit = headcount.querySelector('button');
  const status = headcount.querySelector('[role="status"]');

  headcount.addEventListener('submit', async (event) => {
    event.preventDefault();
    const count = input.valueAsNumber;
    if (!Number.isSafeInteger(count) || count < 0) return;

    input.readOnly = true;
    submit.disabled = true;
    status.textContent = 'Salvando…';
    status.removeAttribute('data-error');
    try {
      const response = await postAttendance(headcount.action, { count, previousCount: extraCount });
      const result = await response.json();
      if (response.status === 409 && Number.isSafeInteger(result.count)) {
        extraCount = result.count;
        refreshTotal();
        status.setAttribute('data-error', '');
        status.textContent = `Outro aparelho salvou ${extraCount}. Confira o número antes de salvar novamente.`;
        return;
      }
      if (!response.ok) throw new Error();
      extraCount = result.count;
      refreshTotal();
      status.textContent = 'Contagem salva.';
    } catch {
      status.setAttribute('data-error', '');
      status.textContent = 'Não foi possível salvar. Tente novamente.';
    } finally {
      input.readOnly = false;
      submit.disabled = false;
    }
  });
}

window.addEventListener('pageshow', (event) => {
  if (event.persisted) window.location.reload();
});

for (const photo of document.querySelectorAll('.photo img')) {
  photo.addEventListener('error', () => photo.remove());
  if (photo.complete && !photo.naturalWidth) photo.remove();
}

for (const row of document.querySelectorAll('[data-person]')) {
  const mark = row.querySelector('.mark');
  const undo = row.querySelector('.undo');
  const status = row.querySelector('.status');
  let actionId;
  let undoTimer;

  async function save(reversing) {
    clearTimeout(undoTimer);
    mark.disabled = true;
    undo.disabled = true;
    status.textContent = '';
    const activeButton = reversing ? undo : mark;
    activeButton.textContent = 'Salvando…';

    try {
      const response = await postAttendance(reversing ? '/presenca/desfazer' : '/presenca/marcar', {
        personId: row.dataset.person, actionId
      });
      if (!response.ok) throw new Error();
      const result = await response.json();
      if (mark.hasAttribute('data-present') !== result.present) {
        namedCount += result.present ? 1 : -1;
        refreshTotal();
      }
      mark.toggleAttribute('data-present', result.present);
      mark.textContent = result.present ? '✓ Presente' : 'Presente';
      mark.disabled = result.present;
      undo.textContent = 'Desfazer';
      undo.hidden = !result.undoMs;
      if (result.undoMs) undoTimer = setTimeout(() => { undo.hidden = true; }, result.undoMs);
      if (!result.present) actionId = undefined;
      if (reversing && result.present) status.textContent = 'O prazo para desfazer terminou.';
    } catch {
      status.textContent = 'Não foi possível salvar.';
      activeButton.textContent = 'Tentar novamente';
      activeButton.disabled = false;
    } finally {
      undo.disabled = false;
    }
  }

  mark.addEventListener('click', () => {
    actionId ||= crypto.randomUUID();
    save(false);
  });
  undo.addEventListener('click', () => save(true));
}
