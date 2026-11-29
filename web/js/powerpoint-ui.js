import {
  addSlide,
  duplicateSlide,
  deleteSlide,
  createDefaultTextElement,
  createDefaultShapeElement
} from '../core/pptx-engine.js';

export function createPowerPointController({ onDirty, onRequestImage, onToast }) {
  let deck = null;
  let selectedElementId = null;
  let editingElementId = null;
  let presentIndex = 0;

  const thumbsEl = document.getElementById('ppt-thumbnails');
  const stageEl = document.getElementById('ppt-stage');
  const notesInput = document.getElementById('ppt-notes-input');
  const slideBgInput = document.getElementById('ppt-slide-bg');
  const inspectorEl = document.getElementById('ppt-el-inspector');

  const elFont = document.getElementById('ppt-el-font');
  const elColor = document.getElementById('ppt-el-color');
  const elFill = document.getElementById('ppt-el-fill');

  const presenterOverlay = document.getElementById('presenter-overlay');
  const presenterStage = document.getElementById('presenter-stage');
  const presCounter = document.getElementById('pres-counter');

  function activeSlide() {
    if (!deck) return null;
    return deck.slides[deck.activeSlideIndex] || deck.slides[0];
  }

  function selectedElement() {
    const slide = activeSlide();
    if (!slide || !selectedElementId) return null;
    return slide.elements.find((e) => e.id === selectedElementId) || null;
  }

  function render() {
    if (!deck) return;
    const slide = activeSlide();
    if (!slide) return;

    slideBgInput.value = slide.bg || '#FFFFFF';
    notesInput.value = slide.notes || '';

    renderThumbnails();
    renderStage(slide);
    syncInspector();
  }

  function renderThumbnails() {
    thumbsEl.innerHTML = '';
    deck.slides.forEach((slide, idx) => {
      const card = document.createElement('div');
      card.className = `slide-thumb-card${idx === deck.activeSlideIndex ? ' active' : ''}`;
      card.addEventListener('click', () => {
        deck.activeSlideIndex = idx;
        selectedElementId = null;
        editingElementId = null;
        render();
      });

      const preview = document.createElement('div');
      preview.className = 'slide-thumb-preview';
      preview.style.background = slide.bg || '#FFFFFF';

      for (const el of slide.elements) {
        const box = document.createElement('div');
        box.style.position = 'absolute';
        box.style.left = `${el.x}%`;
        box.style.top = `${el.y}%`;
        box.style.width = `${el.w}%`;
        box.style.height = `${el.h}%`;
        if (el.kind === 'image') {
          const img = document.createElement('img');
          img.src = el.src;
          img.style.width = '100%';
          img.style.height = '100%';
          img.style.objectFit = 'contain';
          box.appendChild(img);
        } else {
          if (el.fill) box.style.background = el.fill;
          if (el.borderColor) box.style.border = `1px solid ${el.borderColor}`;
          if (el.shapeType === 'ellipse') box.style.borderRadius = '50%';
          else if (el.shapeType === 'roundRect') box.style.borderRadius = '4px';
          box.style.color = el.color || '#0F172A';
          box.style.overflow = 'hidden';
          box.style.padding = '1px 2px';
          box.textContent = el.kind === 'table' ? '[Table]' : (el.text || '');
        }
        preview.appendChild(box);
      }

      const meta = document.createElement('div');
      meta.className = 'slide-thumb-num';
      meta.innerHTML = `<span>Slide ${idx + 1}</span><span>${slide.elements.length} obj</span>`;

      card.appendChild(preview);
      card.appendChild(meta);
      thumbsEl.appendChild(card);
    });
  }

  function renderStage(slide) {
    stageEl.innerHTML = '';
    stageEl.style.background = slide.bg || '#FFFFFF';

    stageEl.onclick = (e) => {
      if (e.target === stageEl) {
        selectedElementId = null;
        editingElementId = null;
        render();
      }
    };

    for (const el of slide.elements) {
      const node = buildStageElementNode(el, true);
      stageEl.appendChild(node);
    }
  }

  function buildStageElementNode(el, interactive) {
    const node = document.createElement('div');
    const isSelected = interactive && el.id === selectedElementId;
    node.className = `slide-el${isSelected ? ' selected' : ''}`;
    node.style.left = `${el.x}%`;
    node.style.top = `${el.y}%`;
    node.style.width = `${el.w}%`;
    node.style.height = `${el.h}%`;

    if (el.fill) node.style.backgroundColor = el.fill;
    if (el.borderColor) node.style.border = `2px solid ${el.borderColor}`;
    if (el.shapeType === 'ellipse') node.style.borderRadius = '50%';
    else if (el.shapeType === 'roundRect') node.style.borderRadius = '10px';

    if (el.kind === 'image') {
      node.style.padding = '0';
      const img = document.createElement('img');
      img.src = el.src;
      img.alt = el.alt || 'Image';
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'contain';
      img.style.pointerEvents = 'none';
      node.appendChild(img);
    } else if (el.kind === 'table') {
      node.style.padding = '2px';
      const tbl = document.createElement('table');
      tbl.style.width = '100%';
      tbl.style.height = '100%';
      tbl.style.borderCollapse = 'collapse';
      tbl.style.fontSize = '12px';
      tbl.style.background = '#FFFFFF';
      tbl.style.color = '#0F172A';
      (el.rows || []).forEach((row) => {
        const tr = document.createElement('tr');
        row.forEach((cell) => {
          const td = document.createElement(cell.header ? 'th' : 'td');
          td.style.border = '1px solid #cbd5e1';
          td.style.padding = '4px 6px';
          if (cell.header) td.style.background = '#e2e8f0';
          td.textContent = cell.text || '';
          if (interactive) {
            td.contentEditable = 'true';
            td.addEventListener('input', () => {
              cell.text = td.textContent;
              onDirty();
            });
          }
          tr.appendChild(td);
        });
        tbl.appendChild(tr);
      });
      node.appendChild(tbl);
    } else {
      const stageScale = Math.max(0.45, stageEl.clientWidth / 900);
      node.style.fontSize = `${Math.round((el.fontSize || 18) * stageScale)}px`;
      node.style.fontWeight = el.bold ? '700' : '400';
      node.style.fontStyle = el.italic ? 'italic' : 'normal';
      node.style.color = el.color || '#0F172A';
      node.style.textAlign = el.align || 'left';

      if (interactive && editingElementId === el.id) {
        const ta = document.createElement('textarea');
        ta.className = 'slide-el-editor';
        ta.value = el.text || '';
        ta.style.fontSize = node.style.fontSize;
        ta.style.fontWeight = node.style.fontWeight;
        ta.style.fontStyle = node.style.fontStyle;
        ta.style.color = node.style.color;
        ta.style.textAlign = node.style.textAlign;
        ta.addEventListener('input', () => {
          el.text = ta.value;
          onDirty();
        });
        ta.addEventListener('blur', () => {
          editingElementId = null;
          renderThumbnails();
          renderStage(activeSlide());
        });
        node.appendChild(ta);
        setTimeout(() => ta.focus(), 0);
      } else {
        node.textContent = el.text || '';
      }
    }

    if (interactive) {
      node.addEventListener('pointerdown', (e) => {
        if (editingElementId === el.id) return;
        if (e.target.classList.contains('resize-handle')) return;
        e.stopPropagation();
        selectedElementId = el.id;
        syncInspector();
        highlightSelection(node);

        if (el.kind === 'table' && e.target.isContentEditable) return;

        const rect = stageEl.getBoundingClientRect();
        const startX = e.clientX;
        const startY = e.clientY;
        const origX = el.x;
        const origY = el.y;
        let moved = false;

        const onMove = (ev) => {
          const dxPct = ((ev.clientX - startX) / rect.width) * 100;
          const dyPct = ((ev.clientY - startY) / rect.height) * 100;
          if (Math.abs(dxPct) > 0.3 || Math.abs(dyPct) > 0.3) moved = true;
          el.x = clamp(origX + dxPct, 0, 100 - el.w);
          el.y = clamp(origY + dyPct, 0, 100 - el.h);
          node.style.left = `${el.x}%`;
          node.style.top = `${el.y}%`;
        };
        const onUp = () => {
          window.removeEventListener('pointermove', onMove);
          window.removeEventListener('pointerup', onUp);
          if (moved) {
            onDirty();
            renderThumbnails();
          }
        };
        window.addEventListener('pointermove', onMove);
        window.addEventListener('pointerup', onUp);
      });

      node.addEventListener('dblclick', (e) => {
        if (el.kind === 'text' || el.kind === 'shape') {
          e.stopPropagation();
          selectedElementId = el.id;
          editingElementId = el.id;
          renderStage(activeSlide());
        }
      });

      if (isSelected) {
        const handle = document.createElement('div');
        handle.className = 'resize-handle';
        handle.addEventListener('pointerdown', (e) => {
          e.stopPropagation();
          const rect = stageEl.getBoundingClientRect();
          const startX = e.clientX;
          const startY = e.clientY;
          const origW = el.w;
          const origH = el.h;

          const onMove = (ev) => {
            const dwPct = ((ev.clientX - startX) / rect.width) * 100;
            const dhPct = ((ev.clientY - startY) / rect.height) * 100;
            el.w = clamp(origW + dwPct, 6, 100 - el.x);
            el.h = clamp(origH + dhPct, 6, 100 - el.y);
            node.style.width = `${el.w}%`;
            node.style.height = `${el.h}%`;
          };
          const onUp = () => {
            window.removeEventListener('pointermove', onMove);
            window.removeEventListener('pointerup', onUp);
            onDirty();
            renderThumbnails();
          };
          window.addEventListener('pointermove', onMove);
          window.addEventListener('pointerup', onUp);
        });
        node.appendChild(handle);
      }
    }

    return node;
  }

  function highlightSelection(activeNode) {
    stageEl.querySelectorAll('.slide-el').forEach((n) => n.classList.remove('selected'));
    activeNode.classList.add('selected');
    if (!activeNode.querySelector('.resize-handle')) {
      renderStage(activeSlide());
    }
  }

  function syncInspector() {
    const el = selectedElement();
    if (!el) {
      inspectorEl.classList.add('hidden');
      return;
    }
    inspectorEl.classList.remove('hidden');
    if (el.fontSize) elFont.value = String(closestFontOption(el.fontSize));
    if (el.color) elColor.value = el.color;
    if (el.fill) elFill.value = el.fill;
  }

  function closestFontOption(sz) {
    const opts = [12, 16, 20, 26, 32, 40];
    return opts.reduce((prev, curr) => (Math.abs(curr - sz) < Math.abs(prev - sz) ? curr : prev), 20);
  }

  function clamp(v, min, max) {
    return Math.round(Math.max(min, Math.min(max, v)) * 100) / 100;
  }

  // Ribbon bindings
  document.getElementById('ppt-add-slide').addEventListener('click', () => {
    const preset = document.getElementById('ppt-new-preset').value;
    addSlide(deck, preset);
    selectedElementId = null;
    editingElementId = null;
    onDirty();
    render();
  });

  document.getElementById('ppt-dup-slide').addEventListener('click', () => {
    duplicateSlide(deck, deck.activeSlideIndex);
    selectedElementId = null;
    onDirty();
    render();
  });

  document.getElementById('ppt-del-slide').addEventListener('click', () => {
    if (deleteSlide(deck, deck.activeSlideIndex)) {
      selectedElementId = null;
      onDirty();
      render();
    } else {
      onToast('Presentation must contain at least 1 slide.');
    }
  });

  document.getElementById('ppt-add-text').addEventListener('click', () => {
    const slide = activeSlide();
    if (!slide) return;
    const el = createDefaultTextElement({ text: 'Double-click to edit text' });
    slide.elements.push(el);
    selectedElementId = el.id;
    editingElementId = el.id;
    onDirty();
    render();
  });

  document.getElementById('ppt-add-shape').addEventListener('click', () => {
    const slide = activeSlide();
    if (!slide) return;
    const el = createDefaultShapeElement({ text: 'Callout Box' });
    slide.elements.push(el);
    selectedElementId = el.id;
    onDirty();
    render();
  });

  document.getElementById('ppt-add-image').addEventListener('click', () => {
    onRequestImage((dataUrl, filename) => {
      const slide = activeSlide();
      if (!slide) return;
      const el = {
        id: `img_${Date.now()}`,
        kind: 'image',
        x: 20,
        y: 20,
        w: 40,
        h: 45,
        src: dataUrl,
        alt: filename || 'Image'
      };
      slide.elements.push(el);
      selectedElementId = el.id;
      onDirty();
      render();
      onToast('Added image to slide');
    });
  });

  document.getElementById('ppt-add-table').addEventListener('click', () => {
    const slide = activeSlide();
    if (!slide) return;
    const el = {
      id: `tbl_${Date.now()}`,
      kind: 'table',
      x: 12,
      y: 28,
      w: 76,
      h: 42,
      rows: [
        [{ text: 'Item', header: true }, { text: 'Q1', header: true }, { text: 'Q2', header: true }],
        [{ text: 'Users' }, { text: '1,200' }, { text: '2,450' }],
        [{ text: 'Revenue' }, { text: '$18k' }, { text: '$34k' }]
      ]
    };
    slide.elements.push(el);
    selectedElementId = el.id;
    onDirty();
    render();
  });

  slideBgInput.addEventListener('input', () => {
    const slide = activeSlide();
    if (!slide) return;
    slide.bg = slideBgInput.value;
    onDirty();
    render();
  });

  notesInput.addEventListener('input', () => {
    const slide = activeSlide();
    if (!slide) return;
    slide.notes = notesInput.value;
    onDirty();
  });

  // Inspector bindings
  elFont.addEventListener('change', () => {
    const el = selectedElement();
    if (!el) return;
    el.fontSize = Number(elFont.value);
    onDirty();
    render();
  });
  document.getElementById('ppt-el-bold').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.bold = !el.bold;
    onDirty();
    render();
  });
  document.getElementById('ppt-el-italic').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.italic = !el.italic;
    onDirty();
    render();
  });
  document.getElementById('ppt-el-align-l').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.align = 'left';
    onDirty();
    render();
  });
  document.getElementById('ppt-el-align-c').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.align = 'center';
    onDirty();
    render();
  });
  document.getElementById('ppt-el-align-r').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.align = 'right';
    onDirty();
    render();
  });
  elColor.addEventListener('input', () => {
    const el = selectedElement();
    if (!el) return;
    el.color = elColor.value;
    onDirty();
    render();
  });
  elFill.addEventListener('input', () => {
    const el = selectedElement();
    if (!el) return;
    el.fill = elFill.value;
    onDirty();
    render();
  });
  document.getElementById('ppt-el-clear-fill').addEventListener('click', () => {
    const el = selectedElement();
    if (!el) return;
    el.fill = '';
    onDirty();
    render();
  });
  document.getElementById('ppt-el-delete').addEventListener('click', () => {
    const slide = activeSlide();
    if (!slide || !selectedElementId) return;
    slide.elements = slide.elements.filter((e) => e.id !== selectedElementId);
    selectedElementId = null;
    editingElementId = null;
    onDirty();
    render();
  });

  // Presenter mode
  function renderPresenterSlide() {
    if (!deck) return;
    const slide = deck.slides[presentIndex] || deck.slides[0];
    presenterStage.innerHTML = '';
    presenterStage.style.background = slide.bg || '#FFFFFF';
    for (const el of slide.elements) {
      presenterStage.appendChild(buildStageElementNode(el, false));
    }
    presCounter.textContent = `${presentIndex + 1} / ${deck.slides.length}`;
  }

  document.getElementById('ppt-present').addEventListener('click', () => {
    if (!deck) return;
    presentIndex = deck.activeSlideIndex || 0;
    presenterOverlay.classList.remove('hidden');
    renderPresenterSlide();
  });
  document.getElementById('pres-exit').addEventListener('click', () => presenterOverlay.classList.add('hidden'));
  document.getElementById('pres-prev').addEventListener('click', () => {
    if (presentIndex > 0) { presentIndex--; renderPresenterSlide(); }
  });
  document.getElementById('pres-next').addEventListener('click', () => {
    if (deck && presentIndex < deck.slides.length - 1) { presentIndex++; renderPresenterSlide(); }
  });
  window.addEventListener('keydown', (e) => {
    if (presenterOverlay.classList.contains('hidden')) return;
    if (e.key === 'Escape') presenterOverlay.classList.add('hidden');
    else if (e.key === 'ArrowRight' || e.key === ' ') {
      if (deck && presentIndex < deck.slides.length - 1) { presentIndex++; renderPresenterSlide(); }
    } else if (e.key === 'ArrowLeft') {
      if (presentIndex > 0) { presentIndex--; renderPresenterSlide(); }
    }
  });

  return {
    load(newDeck) {
      deck = newDeck;
      selectedElementId = null;
      editingElementId = null;
      render();
    },
    getDeck() {
      return deck;
    }
  };
}
