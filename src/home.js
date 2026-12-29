import { realpathSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

/** Where Claude-office keeps what it writes. The same place for every copy of the program, so chats are not lost. */
export const home = () => process.env.CLAUDE_OFFICE_HOME || join(homedir(), 'Library/Application Support/claude-office');
/** Claude's working folder. Claude Code finds earlier chats by this path. */
export const workspace = () => join(home(), 'workspace');
/** Whether this file was started itself, and not imported. Also true when the path goes through a link. */
export function isStarted(url) {
  try { return realpathSync(process.argv[1]) === fileURLToPath(url); } catch { return false; }
}
