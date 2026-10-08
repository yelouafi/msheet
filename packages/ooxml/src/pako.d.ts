declare module "pako" {
  export interface InflateOptions {
    raw?: boolean;
    chunkSize?: number;
  }

  export class Inflate {
    err: number;
    msg: string;
    ended: boolean;
    strm: { avail_in: number };
    onData: (chunk: Uint8Array) => void;

    constructor(options?: InflateOptions);
    push(data: Uint8Array, mode?: boolean | number): boolean;
  }
}
