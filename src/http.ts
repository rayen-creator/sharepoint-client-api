import ky, { isHTTPError } from 'ky';
import { SharePointResponseType } from './interfaces/response-type';

/**
 * Merge header sets, later ones winning. Names are case-insensitive and a
 * null/undefined value removes the header.
 */
export function mergeHeaders(...sets: Record<string, any>[]): Headers {
  const merged = new Headers();
  for (const set of sets) {
    for (const [name, value] of Object.entries(set ?? {})) {
      if (value === undefined || value === null) merged.delete(name);
      else merged.set(name, String(value));
    }
  }
  return merged;
}

/** Read a response body. By default parses JSON, falling back to the raw text. */
async function readBody(response: Response, type?: SharePointResponseType): Promise<any> {
  // Looked up at runtime so that browser bundles don't pull in Node polyfills.
  const { Buffer: NodeBuffer, process: nodeProcess } = globalThis as any;

  if (type === 'blob') return response.blob();
  if (type === 'arraybuffer') {
    const buffer = await response.arrayBuffer();
    return NodeBuffer ? NodeBuffer.from(buffer) : buffer;
  }
  if (type === 'stream') {
    const body = response.body ?? new Blob([]).stream();
    const nodeStream = nodeProcess?.getBuiltinModule?.('node:stream');
    return nodeStream ? nodeStream.Readable.fromWeb(body) : body;
  }

  const text = await response.text();
  if (type === 'text') return text;
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}

/**
 * Send a request and return its body ('' for empty responses such as 204).
 *
 * Throttled requests (429) are retried, honouring Retry-After: they were
 * rejected before being processed. Requests without side effects are also
 * retried on 503 and network errors, where a write may already have been applied.
 */
export async function send(
  url: string,
  options: {
    method: string;
    headers: Headers;
    body?: string | URLSearchParams;
    /** Whether repeating the request is harmless (default: GET only) */
    repeatable?: boolean;
    responseType?: SharePointResponseType;
  }
): Promise<any> {
  const { method, headers, body, repeatable = method === 'GET' } = options;
  if (!headers.has('Accept')) {
    headers.set('Accept', 'application/json, text/plain, */*');
  }

  const response = await ky(url, {
    method,
    headers,
    body,
    timeout: false,
    retry: {
      limit: 2,
      methods: [method.toLowerCase() as 'get'],
      statusCodes: [429, 503],
      // undefined applies the rules above, false never retries
      shouldRetry: ({ error }) =>
        repeatable || (isHTTPError(error) && error.response.status === 429)
          ? undefined
          : false,
    },
  });
  return readBody(response, options.responseType);
}

/** Extract the status, response body and message from a failed `send` call. */
export function describeError(error: any): {
  status?: number;
  data?: any;
  message?: string;
} {
  if (isHTTPError(error)) {
    const { status } = error.response;
    return {
      status,
      data: error.data,
      message: `Request failed with status code ${status}`,
    };
  }
  // fetch hides the actual reason (DNS, TLS, refused...) in nested causes.
  let root = error;
  while (root?.cause) root = root.cause;
  const reason = root === error ? '' : root.message || root.code;
  return { message: [error?.message, reason].filter(Boolean).join(': ') };
}
