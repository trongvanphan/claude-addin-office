import { homedir } from 'node:os';
import { join } from 'node:path';

/** Where Claude-office keeps what it writes. The same place for every copy of the program, so chats are not lost. */
export const home = () => process.env.CLAUDE_OFFICE_HOME || join(homedir(), 'Library/Application Support/claude-office');
/** Claude's working folder. Claude Code finds earlier chats by this path. */
export const workspace = () => join(home(), 'workspace');
