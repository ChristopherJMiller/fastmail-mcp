import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { ConfigError } from '../config.js';
import { confirmationRequired } from '../confirm.js';
import { applyToolPolicy } from '../tool-policy.js';
import { type ToolContext, type ToolResult, testToolsEnabled } from './context.js';
import { getEmailReadToolDefinitions, handleEmailReadTool } from './email-read.js';
import { getEmailWriteToolDefinitions, handleEmailWriteTool } from './email-write.js';
import { getContactToolDefinitions, handleContactTool } from './contacts.js';
import { getCalendarToolDefinitions, handleCalendarTool } from './calendar.js';
import { getSystemToolDefinitions, handleSystemTool } from './system.js';
import { getFileToolDefinitions, handleFileTool } from './files.js';

type ToolHandler = (name: string, args: any, ctx: ToolContext) => Promise<ToolResult | null>;

interface ToolGroupSpec {
  definitions: () => any[];
  handler: ToolHandler;
  /** Whether any tool in the group talks JMAP (and so needs FASTMAIL_API_TOKEN). */
  needsJmap: boolean;
}

/**
 * Tool groups, one per src/tools module, in tools/list order. FASTMAIL_TOOLS
 * selects a subset by these names.
 */
const GROUPS = {
  'email-read': { definitions: getEmailReadToolDefinitions, handler: handleEmailReadTool, needsJmap: true },
  'email-write': { definitions: getEmailWriteToolDefinitions, handler: handleEmailWriteTool, needsJmap: true },
  contacts: { definitions: getContactToolDefinitions, handler: handleContactTool, needsJmap: true },
  // Calendar tools run over CalDAV only.
  calendar: { definitions: getCalendarToolDefinitions, handler: handleCalendarTool, needsJmap: false },
  // check_function_availability reads the JMAP session.
  system: { definitions: getSystemToolDefinitions, handler: handleSystemTool, needsJmap: true },
  // Read-only WebDAV file tools.
  files: { definitions: getFileToolDefinitions, handler: handleFileTool, needsJmap: false },
} satisfies Record<string, ToolGroupSpec>;

export type ToolGroup = keyof typeof GROUPS;
export const TOOL_GROUPS = Object.keys(GROUPS) as ToolGroup[];

const ALL_GROUPS: ReadonlySet<ToolGroup> = new Set(TOOL_GROUPS);

function isToolGroup(name: string): name is ToolGroup {
  return Object.prototype.hasOwnProperty.call(GROUPS, name);
}

/**
 * The tool groups FASTMAIL_TOOLS enables: a comma-separated list of group
 * names. Unset (or blank) enables every group, which is the behaviour from
 * before the setting existed. An unknown name throws ConfigError, so a typo
 * stops startup instead of silently exposing less (or more) than intended.
 */
export function enabledToolGroups(env: NodeJS.ProcessEnv = process.env): ReadonlySet<ToolGroup> {
  if (!toolGroupsExplicit(env)) return ALL_GROUPS;
  const names = (env.FASTMAIL_TOOLS as string).split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
  if (names.length === 0) {
    throw new ConfigError(`FASTMAIL_TOOLS names no tool groups. Known groups: ${TOOL_GROUPS.join(', ')}.`);
  }
  const groups = new Set<ToolGroup>();
  for (const name of names) {
    if (!isToolGroup(name)) {
      throw new ConfigError(`FASTMAIL_TOOLS: unknown tool group "${name}". Known groups: ${TOOL_GROUPS.join(', ')}.`);
    }
    groups.add(name);
  }
  return groups;
}

/** True when FASTMAIL_TOOLS is set, i.e. the operator chose the groups explicitly. */
export function toolGroupsExplicit(env: NodeJS.ProcessEnv = process.env): boolean {
  const raw = env.FASTMAIL_TOOLS;
  return typeof raw === 'string' && raw.trim() !== '';
}

/**
 * FASTMAIL_API_TOKEN is required exactly when an enabled group talks JMAP.
 * With every group enabled (FASTMAIL_TOOLS unset) that is always true, as it
 * was before groups existed.
 */
export function jmapRequired(groups: ReadonlySet<ToolGroup>): boolean {
  return [...groups].some((group) => GROUPS[group].needsJmap);
}

let toolGroupIndex: Map<string, ToolGroup> | null = null;

/** The group a tool belongs to, or undefined for a name no group defines. */
export function toolGroupOf(name: string): ToolGroup | undefined {
  if (!toolGroupIndex) {
    const index = new Map<string, ToolGroup>();
    for (const group of TOOL_GROUPS) {
      for (const tool of GROUPS[group].definitions()) {
        if (index.has(tool.name)) {
          throw new Error(`Tool ${tool.name} is defined by two groups`);
        }
        index.set(tool.name, group);
      }
    }
    toolGroupIndex = index;
  }
  return toolGroupIndex.get(name);
}

export function buildToolDefinitions(groups: ReadonlySet<ToolGroup> = enabledToolGroups()): any[] {
  const confirmRequired = confirmationRequired();
  const tools = TOOL_GROUPS.filter((group) => groups.has(group)).flatMap((group) => GROUPS[group].definitions());
  const visibleTools = testToolsEnabled()
    ? tools
    : tools.filter((tool) => tool.name !== 'test_bulk_operations');
  return visibleTools.map((tool) => applyToolPolicy(tool as any, confirmRequired));
}

/**
 * Route a call to the one group that defines the tool. Only that group's
 * handler runs, so a files-only server never touches the JMAP client, and a
 * tool from a disabled group is unknown here as well as in tools/list.
 */
export async function dispatchToolCall(
  name: string,
  args: Record<string, unknown> | undefined,
  ctx: ToolContext,
  groups: ReadonlySet<ToolGroup> = enabledToolGroups(),
): Promise<ToolResult> {
  const group = toolGroupOf(name);
  if (group && groups.has(group)) {
    const result = await GROUPS[group].handler(name, args, ctx);
    if (result !== null) return result;
  }
  throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
}
