// A stand-in for the Claude API. The real Claude Code talks to it, so everything on this computer is real.
import { createServer } from 'node:http';

const TOOL = 'mcp__office__run_office_js';

/**
 * `replies` are given in order: a text, a step for the pane ({ summary, code, ... }), a number (an HTTP
 * error), or 'hang' for an answer that never ends. `asked` has every request as Claude would get it.
 */
export async function startClaude() {
  const claude = { replies: [], asked: [], hungUp: 0 };
  const server = createServer(async (req, res) => {
    req.setEncoding('utf8'); // otherwise a letter that is split between two chunks breaks
    let text = '';
    for await (const c of req) text += c;
    const path = req.url.split('?')[0];
    if (req.method !== 'POST' || path !== '/v1/messages') return res.writeHead(404).end('{}');
    const body = JSON.parse(text);
    claude.asked.push(body);
    const failing = typeof claude.replies[0] === 'number'; // it fails each time, because Claude Code tries again
    const reply = (failing ? claude.replies[0] : claude.replies.shift()) ?? 'Nothing more to say.';
    if (failing) {
      return res.writeHead(reply, { 'content-type': 'application/json' }).end(JSON.stringify({ type: 'error', error: { type: 'authentication_error', message: 'stand-in error' } }));
    }
    const event = (type, data) => res.write(`event: ${type}\ndata: ${JSON.stringify({ type, ...data })}\n\n`);
    res.writeHead(200, { 'content-type': 'text/event-stream' });
    event('message_start', { message: { id: `msg_${claude.asked.length}`, type: 'message', role: 'assistant', model: body.model, content: [], stop_reason: null, stop_sequence: null, usage: { input_tokens: 1, output_tokens: 1 } } });
    if (reply === 'hang') return res.on('close', () => { claude.hungUp++; });
    const step = typeof reply !== 'string';
    event('content_block_start', { index: 0, content_block: step ? { type: 'tool_use', id: `toolu_${claude.asked.length}`, name: TOOL, input: {} } : { type: 'text', text: '' } });
    event('content_block_delta', { index: 0, delta: step ? { type: 'input_json_delta', partial_json: JSON.stringify(reply) } : { type: 'text_delta', text: reply } });
    event('content_block_stop', { index: 0 });
    event('message_delta', { delta: { stop_reason: step ? 'tool_use' : 'end_turn', stop_sequence: null }, usage: { output_tokens: 1 } });
    event('message_stop', {});
    res.end();
  });
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  return Object.assign(claude, {
    url: `http://127.0.0.1:${server.address().port}`,
    close() { server.closeAllConnections(); server.close(); },
  });
}

/** What the step before this request gave back. */
export function stepResult(body) {
  const blocks = body.messages.flatMap((m) => (Array.isArray(m.content) ? m.content : []));
  const { is_error: failed = false, content } = blocks.findLast((b) => b.type === 'tool_result');
  const parts = Array.isArray(content) ? content : [{ type: 'text', text: content }];
  return { failed, text: parts.filter((p) => p.type === 'text').map((p) => p.text).join('\n'), images: parts.filter((p) => p.type === 'image').map((p) => p.source.data) };
}
/** Everything the user and the pane said, oldest first. */
export const saidByUser = (body) => body.messages.filter((m) => m.role === 'user')
  .flatMap((m) => (typeof m.content === 'string' ? [m.content] : m.content.filter((b) => b.type === 'text').map((b) => b.text)));
