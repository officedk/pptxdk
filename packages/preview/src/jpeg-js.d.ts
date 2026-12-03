export interface RawImageData<T> {
  width: number;
  height: number;
  data: T;
}

export type BufferLike =
  | Uint8Array
  | ArrayLike<number>
  | Iterable<number>
  | ArrayBuffer;

export declare function decode(
  jpegData: BufferLike,
  opts: {
    useTArray: true;
    colorTransform?: boolean;
    formatAsRGBA?: boolean;
    tolerantDecoding?: boolean;
    maxResolutionInMP?: number;
    maxMemoryUsageInMB?: number;
  },
): RawImageData<Uint8Array> & { comments?: string[] };
