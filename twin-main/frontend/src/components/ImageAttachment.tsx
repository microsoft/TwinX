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
import { useState } from 'react';
import {
  Button,
  Dialog,
  DialogSurface,
  DialogBody,
  DialogContent,
  DialogTitle,
} from '@fluentui/react-components';
import type { ImageAttachmentData } from '../types';

export interface ImageAttachmentGalleryProps {
  images: ImageAttachmentData[];
}

export function ImageAttachmentGallery({ images }: ImageAttachmentGalleryProps) {
  const [openIndex, setOpenIndex] = useState<number | null>(null);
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
      <Dialog
        open={selected != null}
        onOpenChange={(_e, data) => {
          if (!data.open) setOpenIndex(null);
        }}
      >
        <DialogSurface className="tw-image-lightbox-surface">
          <DialogBody>
            <DialogTitle
              action={
                <Button appearance="subtle" onClick={() => setOpenIndex(null)} aria-label="Close">
                  ×
                </Button>
              }
            >
              {selected?.alt || 'Image'}
            </DialogTitle>
            <DialogContent>
              {selected && (
                <img className="tw-image-lightbox-img" src={selected.url} alt={selected.alt || 'image'} />
              )}
              {images.length > 1 && openIndex != null && (
                <div className="tw-image-lightbox-nav">
                  <Button
                    appearance="subtle"
                    disabled={openIndex <= 0}
                    onClick={() => setOpenIndex((i) => (i != null ? Math.max(0, i - 1) : i))}
                  >
                    ‹ Prev
                  </Button>
                  <span className="small muted">
                    {openIndex + 1} / {images.length}
                  </span>
                  <Button
                    appearance="subtle"
                    disabled={openIndex >= images.length - 1}
                    onClick={() =>
                      setOpenIndex((i) => (i != null ? Math.min(images.length - 1, i + 1) : i))
                    }
                  >
                    Next ›
                  </Button>
                </div>
              )}
            </DialogContent>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
}
