(() => {
  const editor = document.querySelector('[data-person-photo-editor]');
  if (!editor || !window.Cropper) return;

  const fileInput = editor.querySelector('[name="photoFile"]');
  const urlInput = editor.querySelector('[name="photoUrl"]');
  const dialog = editor.querySelector('dialog');
  const sourceImage = editor.querySelector('[data-photo-source]');
  const zoom = editor.querySelector('#person-crop-zoom');
  const title = editor.querySelector('#person-crop-title');
  const placeholder = editor.querySelector('[data-photo-placeholder]');
  const controls = editor.querySelector('[data-photo-controls]');
  const confirm = editor.querySelector('[data-photo-confirm]');
  const cancel = editor.querySelector('[data-photo-cancel]');
  const status = editor.querySelector('[data-photo-status]');
  const error = editor.querySelector('[data-photo-error]');
  const previews = document.querySelectorAll('[data-person-photo-preview] img');
  const saveUrl = editor.dataset.saveUrl;

  let cropper;
  let sourceUrl;
  let previewUrl;
  let pendingPhoto;
  let baseZoom;
  let saving = false;

  function updatePreviews(src) {
    for (const image of previews) {
      image.hidden = !src;
      if (src) image.src = src;
      else image.removeAttribute('src');
    }
  }

  for (const image of previews) {
    image.addEventListener('error', () => { image.hidden = true; });
  }
  urlInput.addEventListener('input', () => {
    if (!pendingPhoto) updatePreviews(urlInput.value.trim());
  });
  function showCrop(show) {
    title.textContent = show ? 'Crop photo' : 'Profile photo';
    placeholder.hidden = show;
    controls.hidden = confirm.hidden = !show;
  }

  for (const trigger of document.querySelectorAll('[data-photo-trigger]')) {
    trigger.addEventListener('click', () => {
      error.hidden = true;
      showCrop(false);
      dialog.showModal();
    });
  }

  function releaseSource() {
    cropper?.destroy();
    cropper = undefined;
    baseZoom = undefined;
    sourceImage.removeAttribute('src');
    if (sourceUrl) URL.revokeObjectURL(sourceUrl);
    sourceUrl = undefined;
  }

  fileInput.addEventListener('change', async () => {
    const file = fileInput.files[0];
    if (!file) return;

    // Let the user reselect the same photo and keep the uncropped file out of the form.
    fileInput.value = '';
    releaseSource();
    showCrop(false);
    error.hidden = true;
    confirm.disabled = true;
    zoom.value = '1';
    const selectedUrl = URL.createObjectURL(file);
    sourceUrl = selectedUrl;
    sourceImage.src = selectedUrl;

    try {
      await sourceImage.decode();
      if (sourceUrl !== selectedUrl) return;
      showCrop(true);
      cropper = new Cropper(sourceImage, {
        aspectRatio: 1,
        viewMode: 1,
        dragMode: 'move',
        autoCropArea: 1,
        guides: false,
        background: false,
        cropBoxMovable: false,
        cropBoxResizable: false,
        toggleDragModeOnDblclick: false,
        zoomOnWheel: false,
        ready() {
          const image = cropper.getImageData();
          baseZoom = image.width / image.naturalWidth;
          confirm.disabled = false;
        },
        zoom(event) {
          if (!baseZoom) return;
          const relativeZoom = event.detail.ratio / baseZoom;
          if (relativeZoom < 0.999 || relativeZoom > 3.001) event.preventDefault();
          else zoom.value = String(relativeZoom);
        }
      });
    } catch {
      if (sourceUrl !== selectedUrl) return;
      releaseSource();
      showCrop(false);
      error.textContent = 'Could not open this photo. Try a JPEG, PNG, or WebP image.';
      error.hidden = false;
    }
  });

  zoom.addEventListener('input', () => {
    if (baseZoom) cropper.zoomTo(baseZoom * Number(zoom.value));
  });

  cancel.addEventListener('click', () => dialog.close());
  dialog.addEventListener('cancel', (event) => {
    if (saving) event.preventDefault();
  });
  dialog.addEventListener('close', releaseSource);

  if (!saveUrl) {
    fileInput.form.addEventListener('formdata', (event) => {
      if (pendingPhoto) event.formData.set('photoFile', pendingPhoto, 'photo.jpg');
    });
  }

  confirm.addEventListener('click', async () => {
    if (!cropper || saving) return;
    saving = true;
    fileInput.disabled = confirm.disabled = cancel.disabled = true;
    error.hidden = true;
    try {
      const canvas = cropper.getCroppedCanvas({
        width: 512, height: 512, fillColor: '#fff', imageSmoothingQuality: 'high'
      });
      const photo = await new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.9));
      if (!photo) throw new Error('The cropped photo is empty.');

      if (saveUrl) {
        const body = new FormData();
        body.append('photoFile', photo, 'photo.jpg');
        const response = await fetch(saveUrl, {
          method: 'POST', body, headers: { Accept: 'application/json' }, redirect: 'error'
        });
        if (!response.ok) throw new Error();
        const { photoUrl } = await response.json();
        if (!photoUrl) throw new Error();
        urlInput.value = photoUrl;
        updatePreviews(photoUrl);
        status.textContent = 'Photo saved.';
      } else {
        if (previewUrl) URL.revokeObjectURL(previewUrl);
        pendingPhoto = photo;
        previewUrl = URL.createObjectURL(photo);
        updatePreviews(previewUrl);
        status.textContent = 'Photo ready. It will be saved when you create the profile.';
      }
      dialog.close();
    } catch {
      error.textContent = 'Could not save the photo. Please try again.';
      error.hidden = false;
    } finally {
      saving = false;
      fileInput.disabled = confirm.disabled = cancel.disabled = false;
    }
  });
})();
