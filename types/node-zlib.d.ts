// Only the part of node:zlib this plugin uses (src/xlsx/zipBudget.ts). Obsidian desktop runs on Electron, which has it.
declare module 'node:zlib' {
  interface InflateRaw extends AsyncIterable<unknown> {
    readonly bytesWritten: number;
    end(chunk: Uint8Array): this;
    destroy(error?: Error): this;
  }
  export function createInflateRaw(options?: { chunkSize?: number }): InflateRaw;
}
