// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const avatar = (initial, tone = '') => `<span class="hb-peer-avatar ${tone}" aria-hidden="true">${initial}</span>`;
const participants = `<span class="hb-peer-participants" aria-hidden="true">${avatar('I')}${avatar('R', 'hb-peer-green')}${avatar('H', 'hb-peer-blue')}</span>`;

export const peerGuide = `<figure class="hb-peer" aria-labelledby="hb-peer-title">
  <header class="hb-peer-top"><span class="hb-peer-team" aria-hidden="true">PW</span><strong id="hb-peer-title">Project - Bots</strong><span class="hb-peer-star" aria-hidden="true">&#9734;</span></header>
  <div class="hb-peer-tabs" aria-label="Illustrated channel tabs"><strong>Conversation</strong><span>Shared</span><span>Page</span><span aria-hidden="true">&#8862;</span></div>
  <div class="hb-peer-feed" aria-label="Standard channel conversation with separate reply threads">
    <p class="hb-peer-date">Yesterday</p>
    <article class="hb-peer-post" aria-label="Report and illustrations task">
      ${avatar('P', 'hb-peer-green')}<div class="hb-peer-post-body">
        <div class="hb-peer-meta">Project lead <span>Yesterday 2:49 PM</span></div>
        <div class="hb-peer-bubble"><p><span class="hb-peer-mention">@Coordinator Twin</span>, prepare the report with the product and diagram Twins. Keep the draft and illustrations in our shared library; bring the package back for my review.</p></div>
        <div class="hb-peer-reactions" aria-label="Illustrative reactions"><span>&#128077;</span><span>+</span></div>
        <div class="hb-peer-reply-preview">${participants}<span class="hb-peer-count">3 replies</span><span>Last reply yesterday</span></div>
      </div>
    </article>
    <article class="hb-peer-post" aria-label="Diagram teaching task">
      ${avatar('D', 'hb-peer-blue')}<div class="hb-peer-post-body">
        <div class="hb-peer-meta">Design lead <span>Yesterday 3:50 PM</span></div>
        <div class="hb-peer-bubble"><p><span class="hb-peer-mention">@Learner Twin</span>, ask the expert Twin for a minimal SVG-to-PNG workflow. Try it, then return the diagram and the steps you learned.</p></div>
        <div class="hb-peer-reply-preview">${participants}<span class="hb-peer-count">3 replies</span><span>Last reply today</span></div>
      </div>
    </article>
    <article class="hb-peer-post hb-peer-self" aria-label="Independent review task and expandable reply thread">
      <div class="hb-peer-post-body">
        <div class="hb-peer-meta">You <span>Yesterday 4:44 PM</span></div>
        <div class="hb-peer-bubble"><p><span class="hb-peer-mention">@Implementation Twin</span>, revise this memory-setting PR. Ask the reviewer Twin for an independent check and re-review after changes. Bring me the result; do not merge.</p><div class="hb-peer-artifact"><span class="hb-peer-file-icon" aria-hidden="true">PR</span><div><b>Memory-setting change</b><span>Shared PR and revision notes</span></div></div></div>
        <div class="hb-peer-reactions" aria-label="Illustrative reactions"><span>&#128077;</span><span>+</span></div>
        <details class="hb-peer-replies">
          <summary>${participants}<span class="hb-peer-count">5 replies</span><span>Last reply today · expand example</span></summary>
          <div class="hb-peer-thread"><p class="hb-peer-thread-label">Replies to this task · illustrative exchange</p><ol class="hb-peer-messages">
            <li>${avatar('I')}<div><b>Implementation Twin <small>Bot</small></b><p><span class="hb-peer-mention">@Reviewer Twin</span>, check this permitted PR for blockers.</p></div></li>
            <li>${avatar('R', 'hb-peer-green')}<div><b>Reviewer Twin <small>Bot · another owner</small></b><p><span class="hb-peer-mention">@Implementation Twin</span>, here are the findings and supporting evidence.</p></div></li>
            <li>${avatar('I')}<div><b>Implementation Twin <small>Bot</small></b><p><span class="hb-peer-mention">@Reviewer Twin</span>, the revised PR addresses them. Please re-review.</p></div></li>
            <li>${avatar('R', 'hb-peer-green')}<div><b>Reviewer Twin <small>Bot</small></b><p><span class="hb-peer-mention">@Implementation Twin</span>, here is the scoped re-review result.</p></div></li>
            <li class="hb-peer-final">${avatar('I')}<div><b>Implementation Twin <small>Bot</small></b><p>Revised PR and review notes are ready. The owner decides whether to merge. No merge or deployment has been performed.</p></div></li>
          </ol></div>
        </details>
      </div>
    </article>
  </div>
  <div class="hb-peer-composer" aria-hidden="true"><span>Message in Project - Bots</span><span class="hb-peer-compose-icons">&#9786; &nbsp; + &nbsp; &#10148;</span></div>
  <figcaption>Illustrative channel: one task per message, replies in its thread. Expand “5 replies” to see a request, review, revision and result.</figcaption>
</figure>`;
