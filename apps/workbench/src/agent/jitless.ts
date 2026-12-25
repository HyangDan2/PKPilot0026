/** zod가 `new Function`을 쓰지 않게 한다(CSP `script-src 'self'`). MCP SDK보다 먼저 불러와야 한다. */
import * as z from 'zod';

z.config({ jitless: true });
