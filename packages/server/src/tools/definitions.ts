import { CALENDAR_TOOLS } from './calendar.ts';
import type { ToolDefinition } from './define.ts';
import { MAIL_TOOLS } from './mail.ts';
import { PROFILE_TOOLS } from './profile.ts';

/** Every tool, in the order agents and the setup page list them. */
export const TOOLS: readonly ToolDefinition[] = [
  PROFILE_TOOLS[0],
  ...MAIL_TOOLS,
  ...CALENDAR_TOOLS,
  PROFILE_TOOLS[1],
].filter((tool): tool is ToolDefinition => tool !== undefined);
