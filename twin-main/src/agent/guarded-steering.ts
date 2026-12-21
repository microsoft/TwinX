// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export interface GuardedSteeringIdentity {
  aadId?: string;
  mri?: string;
  source?: string;
  sponsored?: boolean;
}

function sameAadId(left: string, right: string): boolean {
  return left.toLowerCase() === right.toLowerCase();
}

export function canGuardedSteer(input: {
  ownerAadId?: string;
  opener: GuardedSteeringIdentity;
  incoming: GuardedSteeringIdentity;
}): boolean {
  // Sponsored Peer reply runs are strictly isolated in both directions:
  // neither can enter an active Owner/other run nor accept later steering.
  if (input.opener.sponsored || input.incoming.sponsored) return false;
  if (
    input.opener.source === 'test-chat'
    && input.incoming.source === 'test-chat'
    && input.incoming.aadId
    && input.ownerAadId
    && sameAadId(input.incoming.aadId, input.ownerAadId)
  ) {
    return true;
  }
  // Guarded steering asks WHO may join the active turn — the original
  // requester or the owner — which is an identity question, not a
  // conversation-type one. It therefore applies to channel threads, group
  // chats and 1:1s alike; in a 1:1 both identity checks below hold trivially.
  if (!['teams', 'web-ui'].includes(input.incoming.source ?? '')) return false;

  if (
    input.incoming.aadId
    && input.ownerAadId
    && sameAadId(input.incoming.aadId, input.ownerAadId)
  ) {
    return true;
  }

  // A native continuation may have no human opener. Only the authenticated
  // incoming Owner is independent of that opener; requester matching is not.
  if (!['teams', 'web-ui'].includes(input.opener.source ?? '')) return false;

  if (input.opener.aadId && input.incoming.aadId) {
    return sameAadId(input.opener.aadId, input.incoming.aadId);
  }

  return input.opener.source === 'teams'
    && input.incoming.source === 'teams'
    && !!input.opener.mri
    && !!input.incoming.mri
    && input.opener.mri === input.incoming.mri;
}

export function parseGuardedStopCommand(input: {
  controlText: string;
  botMentioned: boolean;
}): boolean {
  if (!input.botMentioned) return false;
  const withoutOwnMention = input.controlText.replace(
    /<at>[^<]* \(You\)<\/at>/gi,
    '',
  );
  return /^\s*,?\s*\/stop\s*$/i.test(withoutOwnMention);
}
