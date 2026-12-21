// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';

const log = getLogger('diagnose-tools');
const schema = z.object({
  instruction: z.string().trim().min(1).max(2048)
    .describe('The symptom and any owner-specified read-only evidence boundaries.'),
}).strict();
interface Actor { aadId?: string; source?: string; turnId?: string; botId?: string; mri?: string }

export function buildDiagnoseTools(input: {
  conversationId: string;
  ownerAadId: string;
  actor: () => Actor | undefined;
  sessionId: () => string | undefined;
  enabled: () => boolean;
  diagnose: (instruction: string, authorize: () => void, parentToolCallId?: string) => Promise<string>;
}): Tool[] {
  return [{
    name: 'twin_diagnose', defer: 'auto', skipPermission: true,
    description: 'Start an independent read-only local background Twin diagnosis after the owner agrees or directly asks. '
      + 'It returns a running-task receipt. '
      + 'Expandable progress, free of raw output, and the later result appear here. '
      + 'The owner need not type /diagnose or open another thread. '
      + 'It makes no code or configuration changes. '
      + 'Do not call it recursively or retry failures.',
    parameters: z.toJSONSchema(schema, { io: 'input' }),
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      const actor = input.actor();
      const authorize = () => {
        const current = input.actor();
        if (!actor || !current || actor.botId || current.botId
          || actor.mri?.startsWith('28:') || current.mri?.startsWith('28:')
          || !actor.turnId || current.turnId !== actor.turnId
          || actor.aadId?.toLowerCase() !== input.ownerAadId.toLowerCase()
          || current.aadId?.toLowerCase() !== input.ownerAadId.toLowerCase()
          || !['teams', 'web-ui'].includes(actor.source ?? '')
          || current.source !== actor.source) {
          throw new Error('Diagnosis requires a current, identified owner request.');
        }
        if (invocation.agentId !== undefined || !invocation.toolCallId || !invocation.sessionId
          || invocation.sessionId !== input.sessionId() || !input.enabled()) {
          throw new Error('Run diagnosis in the current enabled main conversation session.');
        }
      };
      try {
        authorize();
        const { instruction } = schema.parse(raw);
        log.info('diagnosis started', { conversationId: input.conversationId,
          originEventId: actor!.turnId, toolCallId: invocation.toolCallId });
        const receipt = await input.diagnose(instruction, authorize, invocation.toolCallId);
        authorize();
        if (!receipt.trim()) throw new Error('The diagnostic investigation returned no background-task receipt.');
        log.info('diagnosis dispatched', { conversationId: input.conversationId,
          originEventId: actor!.turnId, toolCallId: invocation.toolCallId });
        return { resultType: 'success', textResultForLlm: JSON.stringify({
          status: 'running', nativeTask: receipt,
        }) };
      } catch (error) {
        log.warn('diagnosis failed', { conversationId: input.conversationId, toolCallId: invocation.toolCallId,
          error: error instanceof Error ? error.stack : String(error) });
        return { resultType: 'failure', textResultForLlm: JSON.stringify({
          error: 'DIAGNOSIS_FAILED', message: error instanceof Error ? error.message : String(error),
        }) };
      }
    },
  }];
}
