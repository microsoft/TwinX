// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// ImageAttachment — the image(s) attached to a single message.
//
// Fixes the reported bug class: a plain `<img>` with only `max-width:
// min(320px,100%)` still leaked its NATURAL intrinsic size into ancestor
// flex/grid track sizing whenever an ancestor's `overflow-x` was left at
// the default `visible` (the CSS "automatic minimum size" rule only zeroes
// out once overflow is non-visible on that axis) — see MessageViewport.tsx
// for the matching container-side fix. This component's own container adds
// `min-width: 0` + `max-inline-size: 100%` so it can NEVER be the thing
// that grows the grid, regardless of what the ancestor chain does; the
// containment is redundant with (not a replacement for) the viewport fix,
// on purpose — defense in depth against a future ancestor regressing.
import { useId, useState } from 'react';
import { Button } from '@fluentui/react-components';
import type { ImageAttachmentData } from '../types';

export interface ImageAttachmentGalleryProps {
  images: ImageAttachmentData[];
}

// Native modal focus containment and restoration avoid hidden Tabster focus stops.
function showLightbox(dialog: HTMLDialogElement | null) {
  dialog?.showModal();
}

export function ImageAttachmentGallery({ images }: ImageAttachmentGalleryProps) {
  const [openIndex, setOpenIndex] = useState<number | null>(null);
  const titleId = useId();
  if (!images || images.length === 0) return null;
  const selected = openIndex != null ? images[openIndex] : null;

  return (
    <div className="msg-images tw-image-attachment">
      {images.map((im, i) => (
        <button
          key={`${im.url}-${i}`}
          type="button"
          className="tw-image-attachment-btn"
          onClick={() => setOpenIndex(i)}
          title={im.alt || 'View image'}
        >
          <img
            className="msg-image"
            src={im.url}
            alt={im.alt || 'image'}
            loading="lazy"
          />
        </button>
      ))}
      {selected && openIndex != null && (
        <dialog
          ref={showLightbox}
          className="tw-modal tw-image-lightbox-surface"
          aria-labelledby={titleId}
          closedby="any"
          onKeyDown={event => event.stopPropagation()}
          onClose={() => setOpenIndex(null)}
        >
          <div className="tw-modal-head">
            <div className="tw-modal-title" id={titleId}>{selected.alt || 'Image'}</div>
            <button type="button" className="tw-modal-x" onClick={event => event.currentTarget.closest('dialog')?.close()} aria-label="Close">×</button>
          </div>
          <div className="tw-modal-body">
            <img className="tw-image-lightbox-img" src={selected.url} alt={selected.alt || 'image'} />
            {images.length > 1 && (
              <div className="tw-image-lightbox-nav">
                <Button appearance="subtle" disabled={openIndex === 0} onClick={() => setOpenIndex(openIndex - 1)}>
                  ‹ Prev
                </Button>
                <span className="small muted">{openIndex + 1} / {images.length}</span>
                <Button appearance="subtle" disabled={openIndex === images.length - 1} onClick={() => setOpenIndex(openIndex + 1)}>
                  Next ›
                </Button>
              </div>
            )}
          </div>
        </dialog>
      )}
    </div>
  );
}
