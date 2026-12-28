import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStringArray } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { WRITABLE_SIEVE_BLOCKS, assembleLocalSieve, parseSieveRuleSummary, sieveDir } from '../sieve-client.js';
import { type ToolContext, type ToolResult, jsonResult, textResult } from './context.js';

const CUSTOM_BLOCKS = Object.keys(WRITABLE_SIEVE_BLOCKS);
const CUSTOM_FIELDS = Object.values(WRITABLE_SIEVE_BLOCKS);
const REDIRECT_NOTE = 'Fastmail forbids the "redirect" action in custom blocks; set up forwarding in the Fastmail Rules UI.';
const DEFAULT_TEST_EMAIL = 'From: test@example.com\r\nTo: user@example.com\r\nSubject: Test message\r\nDate: Thu, 20 Mar 2026 12:00:00 +0000\r\n\r\nThis is a test email.\r\n';

export function getSieveToolDefinitions(): any[] {
  return [
    {
      name: 'pull_sieve_filters',
      description: `Save every Sieve filter block to local files, replacing earlier copies (the result lists the paths). rules.sieve, blocked.sieve and require.sieve are read-only on the server. custom-start.sieve, custom-middle.sieve and custom-end.sieve are editable: change them, then use push_sieve_filters. custom-end runs after Fastmail's own rules and is the usual place for custom filters. ${REDIRECT_NOTE}`,
      inputSchema: { type: 'object', properties: {} },
    },
    {
      name: 'push_sieve_filters',
      description: `Replace custom Sieve blocks on Fastmail with the local files from pull_sieve_filters. Always pull first. Needs a browser session (--firefox-token). ${REDIRECT_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          blocks: {
            type: 'array',
            items: { type: 'string', enum: CUSTOM_BLOCKS },
            description: 'Which blocks to push, e.g. ["custom-end"]',
          },
        },
        required: ['blocks'],
      },
    },
    {
      name: 'list_sieve_rules',
      description: 'List the rules made in Fastmail settings, with their search queries and actions. Read-only; add custom logic through the custom Sieve blocks.',
      inputSchema: { type: 'object', properties: {} },
    },
    {
      name: 'get_sieve_blocks',
      description: 'Get every raw Sieve block from Fastmail without saving files.',
      inputSchema: { type: 'object', properties: {} },
    },
    {
      name: 'update_sieve_block',
      description: `Replace one custom Sieve block with the given script; an empty string clears it. For larger edits use pull, edit, push. Needs a browser session (--firefox-token). ${REDIRECT_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          block: { type: 'string', enum: CUSTOM_FIELDS, description: 'Which custom block to replace' },
          content: { type: 'string', description: 'The complete script for this block' },
        },
        required: ['block', 'content'],
      },
    },
    {
      name: 'test_sieve_script',
      description: 'Run a Sieve script against a test email on Fastmail, without changing any filter. Takes about 20 seconds. Without sieveScript, tests the local files from pull_sieve_filters. Needs a browser session (--firefox-token).',
      inputSchema: {
        type: 'object',
        properties: {
          sieveScript: { type: 'string', description: 'Complete script to test (default: the pulled local files)' },
          rawEmail: { type: 'string', description: 'Raw RFC 5322 message to test against (default: a minimal message)' },
        },
      },
    },
  ];
}

export async function handleSieveTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'pull_sieve_filters': {
      const paths = await ctx.getSieveClient().pullSieveToFiles(sieveDir());
      return textResult(`Sieve filters saved:\n${paths.map((path) => `  ${path}`).join('\n')}\n\nEdit the custom-*.sieve files, then use push_sieve_filters.`);
    }

    case 'push_sieve_filters': {
      requireConfirmation(args?.confirm, 'replace these Sieve filters');
      const blocks = coerceStringArray(args?.blocks);
      if (!blocks?.length) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'blocks is required and must not be empty');
      }
      const unknown = blocks.find((block) => !CUSTOM_BLOCKS.includes(block));
      if (unknown !== undefined) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Invalid block: ${unknown}. Allowed: ${CUSTOM_BLOCKS.join(', ')}`);
      }
      await ctx.getSieveClient().pushSieveFromFiles(sieveDir(), blocks);
      return textResult(`Sieve blocks updated on Fastmail: ${blocks.join(', ')}`);
    }

    case 'list_sieve_rules': {
      const blocks = await ctx.getSieveClient().getSieveBlocks();
      return jsonResult(parseSieveRuleSummary(blocks.sieveForRules || ''));
    }

    case 'get_sieve_blocks':
      return jsonResult(await ctx.getSieveClient().getSieveBlocks());

    case 'update_sieve_block': {
      requireConfirmation(args?.confirm, 'replace this Sieve block');
      const { block, content } = args ?? {};
      if (!CUSTOM_FIELDS.includes(block)) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `block must be one of: ${CUSTOM_FIELDS.join(', ')}`);
      }
      if (typeof content !== 'string') {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'content is required and must be a string');
      }
      await ctx.getSieveClient().updateSieveBlocks({ [block]: content });
      return textResult(`Sieve block ${block} updated.`);
    }

    case 'test_sieve_script': {
      const script = args?.sieveScript || await assembleLocalSieve(sieveDir());
      const result = await ctx.getSieveClient().testSieveScript(script, args?.rawEmail || DEFAULT_TEST_EMAIL);
      return textResult(`Sieve test result (some jmapquery tests report unsupported or serverFail in test mode):\n\n${result}`);
    }

    default:
      return null;
  }
}
