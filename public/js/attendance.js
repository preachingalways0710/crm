const attendance = document.querySelector('.attendance');
const { date, type, token } = attendance.dataset;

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
      const response = await fetch(reversing ? '/presenca/desfazer' : '/presenca/marcar', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-Attendance-Token': token },
        body: JSON.stringify({ date, type, personId: row.dataset.person, actionId }),
        redirect: 'error',
        signal: AbortSignal.timeout(10_000)
      });
      if (!response.ok) throw new Error();
      const result = await response.json();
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
