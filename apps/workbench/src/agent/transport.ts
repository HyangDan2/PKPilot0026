/** MCP over WebSocket — 텍스트 프레임 하나에 JSON-RPC 하나. 연결은 페이지가 열고, MCP 역할은 Server다. */
import type { Transport } from '@modelcontextprotocol/sdk/shared/transport.js';
import { JSONRPCMessageSchema, type JSONRPCMessage } from '@modelcontextprotocol/sdk/types.js';

export class PageSocketTransport implements Transport {
  onclose?: () => void;
  onerror?: (error: Error) => void;
  onmessage?: (message: JSONRPCMessage) => void;
  readonly #socket: WebSocket;

  constructor(url: URL, ticket: string) {
    this.#socket = new WebSocket(url, ['mcp', `ticket.${ticket}`]);
  }

  start(): Promise<void> {
    return new Promise((resolve, reject) => {
      const socket = this.#socket;
      socket.onopen = () => resolve();
      socket.onerror = () => reject(new Error('연결할 수 없습니다.'));
      socket.onclose = () => {
        reject(new Error('연결이 닫혔습니다.')); // 연결된 뒤에는 이미 resolve되어 영향이 없다.
        this.onclose?.();
      };
      socket.onmessage = (event) => {
        try {
          this.onmessage?.(JSONRPCMessageSchema.parse(JSON.parse(String(event.data))));
        } catch (cause) {
          this.onerror?.(cause instanceof Error ? cause : new Error(String(cause)));
        }
      };
    });
  }

  async send(message: JSONRPCMessage): Promise<void> {
    this.#socket.send(JSON.stringify(message));
  }

  async close(): Promise<void> {
    this.#socket.close();
  }
}
