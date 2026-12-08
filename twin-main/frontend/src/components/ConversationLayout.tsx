// ConversationLayout — the top-level shell for the Conversation detail
// route: selected-parent navigation + main pane (header, transcript, composer)
// + details rail (Config/SDK/Context tabs), plus the mobile one-pane-at-a-time
// switch. Replaces the old `.chat-shell` div built inline in
// `renderChatPage()` — every child that participates in the main/details
// split gets an explicit `min-width: 0` here (and in styles-pages.css for the
// pieces that are plain CSS) so content can never cross the pane boundary,
// which is the "resilient main/details split" contract this component
// exists to guarantee.
import { useEffect, useState } from 'react';
import { Button } from '@fluentui/react-components';
import { ThreadRail } from './ThreadRail';
import { MessageViewport, ChannelRootIntro } from './MessageViewport';
import { DetailsPanel } from './DetailsPanel';
import { NodeSlot } from './NodeSlot';
import type { ConversationIslandProps } from '../types';

export interface ConversationLayoutProps extends ConversationIslandProps {}

export function ConversationLayout(props: ConversationLayoutProps) {
  const [mobilePane, setMobilePane] = useState<'navigation' | 'chat' | 'details'>('chat');
  const [activeTabId, setActiveTabId] = useState(props.initialActiveTabId);
  // The island root persists across selections, so picking a session from the
  // one-pane Navigation view must bring its transcript into view.
  const activePillId = props.branchPills.find((pill) => pill.active)?.id;
  useEffect(() => {
    setMobilePane('chat');
  }, [activePillId]);
  useEffect(() => {
    setActiveTabId(props.initialActiveTabId);
  }, [props.initialActiveTabId, props.tabs]);

  const handleTabChange = (id: string) => {
    setActiveTabId(id);
    props.onTabChange(id);
  };

  return (
    <div className={`chat-shell show-${mobilePane}`}>
      <div className="pane-switch">
        <Button
          appearance="transparent"
          className={`pane-switch-btn${mobilePane === 'navigation' ? ' active' : ''}`}
          onClick={() => setMobilePane('navigation')}
        >
          Navigation
        </Button>
        <Button
          appearance="transparent"
          className={`pane-switch-btn${mobilePane === 'chat' ? ' active' : ''}`}
          onClick={() => setMobilePane('chat')}
        >
          Conversation
        </Button>
        <Button
          appearance="transparent"
          className={`pane-switch-btn${mobilePane === 'details' ? ' active' : ''}`}
          onClick={() => setMobilePane('details')}
        >
          Details
        </Button>
      </div>

      <ThreadRail title={props.parentTitle} pills={props.branchPills} />

      <div className="chat-main">
        <div className="chat-header">
          <div className="conv-title">{props.title}</div>
          <NodeSlot node={props.headerActionNodes} />
          <NodeSlot node={props.headerMetaNode} className="chat-header-meta-slot" />
        </div>

        <div className="chrome-strip">
          <NodeSlot node={props.dateStripNode} className="date-strip-slot" />
        </div>

        {props.main.mode === 'intro' ? (
          <ChannelRootIntro text={props.main.introText} />
        ) : (
          <MessageViewport
            eventsLogNode={props.main.eventsLogNode}
            jumpButtonNode={props.main.jumpButtonNode}
          />
        )}

        <NodeSlot node={props.composerNode} />
      </div>

      <DetailsPanel tabs={props.tabs} activeTabId={activeTabId} onTabChange={handleTabChange} />
    </div>
  );
}
