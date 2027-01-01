/**
 * How a response body is returned. In Node.js, 'arraybuffer' gives a Buffer and
 * 'stream' a Readable; elsewhere they give an ArrayBuffer and a ReadableStream.
 */
export type SharePointResponseType = 'json' | 'text' | 'arraybuffer' | 'blob' | 'stream';
