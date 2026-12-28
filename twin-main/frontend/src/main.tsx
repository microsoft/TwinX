// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Conversation-detail React island — public bridge to the vanilla SPA.
//
// This is the ONLY module app.js imports (dynamically, via
// `import(withBase('/conv/main.js'))` — see `renderChatPage()`). Two
// imperative entry points are exported:
//
//   mountConversationShell(container, props) — mounts the whole
//     ConversationLayout (header, ThreadRail, MessageViewport/DetailsPanel)
//     into `container`, replacing its children.
//
//   createImageAttachmentElement(images) — returns a detached DOM node
//     that renders the ImageAttachment gallery. Called from app.js's
//     `renderImageBody()` for every message that carries image
//     attachments, so images get real containment + lightbox without
//     the rest of message rendering (markdown, adaptive cards, footers)
//     needing to move to React.
//
// Both are implemented as custom elements (`<twin-conversation-shell>`,
// `<twin-image-attachment>`) whose connectedCallback/disconnectedCallback
// create/tear down a React root. That lifecycle hook is what makes this
// safe to embed inside code that does `container.innerHTML = ''` to wipe
// old content (as `renderTimeline()` does on every SSE update, and as
// `navigate()` does between routes) — disconnectedCallback still fires
// when a custom element is removed via `innerHTML = ''`, so the React
// root always gets unmounted instead of leaking.
import { createRoot, type Root } from 'react-dom/client';
import { TwinFluentProvider } from './theme';
import { ConversationLayout } from './components/ConversationLayout';
import { ImageAttachmentGallery } from './components/ImageAttachment';
import { Transcript } from './transcript/Transcript';
import type { TranscriptProps } from './transcript/types';
import type { ConversationIslandProps, ImageAttachmentData } from './types';

class TwinConversationShellElement extends HTMLElement {
  private root: Root | null = null;
  private props: ConversationIslandProps | null = null;

  connectedCallback() {
    this.root = createRoot(this);
    this.renderNow();
  }

  disconnectedCallback() {
    this.root?.unmount();
    this.root = null;
  }

  setProps(props: ConversationIslandProps) {
    this.props = props;
    this.renderNow();
  }

  private renderNow() {
    if (!this.root || !this.props) return;
    this.root.render(
      <TwinFluentProvider style={{ height: '100%', display: 'contents' }}>
        <ConversationLayout {...this.props} />
      </TwinFluentProvider>,
    );
  }
}

class TwinImageAttachmentElement extends HTMLElement {
  private root: Root | null = null;
  private images: ImageAttachmentData[] = [];

  connectedCallback() {
    this.root = createRoot(this);
    this.renderNow();
  }

  disconnectedCallback() {
    this.root?.unmount();
    this.root = null;
  }

  setImages(images: ImageAttachmentData[]) {
    this.images = images;
    this.renderNow();
  }

  private renderNow() {
    if (!this.root) return;
    this.root.render(
      <TwinFluentProvider style={{ display: 'contents' }}>
        <ImageAttachmentGallery images={this.images} />
      </TwinFluentProvider>,
    );
  }
}

class TwinNativeTranscriptElement extends HTMLElement {
  private root: Root | null = null;
  private props: TranscriptProps | null = null;

  connectedCallback() {
    this.root = createRoot(this);
    this.renderNow();
  }

  disconnectedCallback() {
    this.root?.unmount();
    this.root = null;
  }

  setProps(props: TranscriptProps) {
    this.props = props;
    this.renderNow();
  }

  private renderNow() {
    if (!this.root || !this.props) return;
    this.root.render(
      <TwinFluentProvider style={{ height: '100%', display: 'contents' }}>
        <Transcript {...this.props} />
      </TwinFluentProvider>,
    );
  }
}

if (!customElements.get('twin-conversation-shell')) {
  customElements.define('twin-conversation-shell', TwinConversationShellElement);
}
if (!customElements.get('twin-image-attachment')) {
  customElements.define('twin-image-attachment', TwinImageAttachmentElement);
}
if (!customElements.get('twin-native-transcript')) {
  customElements.define('twin-native-transcript', TwinNativeTranscriptElement);
}

export interface ConversationShellHandle {
  /** Re-render with fresh props (not used by the current app.js caller —
   *  it fully re-mounts on every navigation — but kept for a future
   *  incremental-update caller instead of a full remount). */
  update(props: ConversationIslandProps): void;
  destroy(): void;
}

/** Mount the Conversation-detail shell into `container`, replacing its
 *  existing children (mirrors the legacy `main.innerHTML = ''` convention
 *  the vanilla router already uses between routes). */
export function mountConversationShell(
  container: HTMLElement,
  props: ConversationIslandProps,
): ConversationShellHandle {
  container.replaceChildren();
  const el = document.createElement('twin-conversation-shell') as TwinConversationShellElement;
  el.style.height = '100%';
  el.style.minHeight = '0';
  el.style.display = 'contents';
  container.appendChild(el);
  el.setProps(props);
  return {
    update(next) {
      el.setProps(next);
    },
    destroy() {
      el.remove();
    },
  };
}

/** Build a self-contained DOM node that renders the image-attachment
 *  gallery for one message. Safe to call many times per timeline render —
 *  each call gets its own custom element / React root, torn down cleanly
 *  when `renderTimeline()` clears the transcript on the next update. */
export function createImageAttachmentElement(images: ImageAttachmentData[]): HTMLElement {
  const el = document.createElement('twin-image-attachment') as TwinImageAttachmentElement;
  el.setImages(images);
  return el;
}

export function createTranscriptElement(props: TranscriptProps): HTMLElement {
  const el = document.createElement('twin-native-transcript') as TwinNativeTranscriptElement;
  el.setProps(props);
  return el;
}

// ---- Global bridge surface for the vanilla SPA -------------------------
//
// app.js is NOT part of this Rollup build (it's a plain static file, loaded
// via a bare dynamic `import()`), so it cannot destructure named ESM
// exports by their SOURCE-level names: Rollup's minifier is free to rename
// any export binding that isn't referenced from INSIDE its own module
// graph (fixture-entry.tsx importing `createImageAttachmentElement`
// happens to keep that one legible; `mountConversationShell` — used only
// by app.js, invisible to Rollup — got minified to a single-letter export
// alias in production builds). A plain global object with runtime STRING
// keys sidesteps that entirely: object property names are never renamed by
// a minifier. app.js's `loadConvIsland()` awaits the dynamic import (to
// force this module to evaluate) and then reads `window.__twinConvIsland`.
declare global {
  interface Window {
    __twinConvIsland?: {
      mountConversationShell: typeof mountConversationShell;
      createImageAttachmentElement: typeof createImageAttachmentElement;
      createTranscriptElement: typeof createTranscriptElement;
    };
  }
}
window.__twinConvIsland = {
  mountConversationShell,
  createImageAttachmentElement,
  createTranscriptElement,
};
