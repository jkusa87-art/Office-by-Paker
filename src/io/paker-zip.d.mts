// Typy do paker-zip.mjs (pakersoft.com)
export type ZipData = string | Uint8Array | ArrayBuffer | Blob | Promise<string | Uint8Array | ArrayBuffer | Blob>;
export interface ZipPart {
  readonly name: string; readonly dir: boolean; readonly date: Date;
  async(type: 'string' | 'text' | 'base64', limit?: number): Promise<string>;
  async(type: 'uint8array', limit?: number): Promise<Uint8Array<ArrayBuffer>>;
  async(type: 'arraybuffer', limit?: number): Promise<ArrayBuffer>;
}
export interface ZipFileOptions { base64?: boolean; compression?: 'STORE' | 'DEFLATE'; date?: Date }
export interface ZipOutput { uint8array: Uint8Array<ArrayBuffer>; arraybuffer: ArrayBuffer; blob: Blob; base64: string }
export declare class PakerZip {
  files: Record<string, ZipPart>;
  static loadAsync(data: Exclude<ZipData, string>): Promise<PakerZip>;
  file(name: string): ZipPart | null;
  file(name: string, data: ZipData, options?: ZipFileOptions): this;
  remove(name: string): this;
  generateAsync<T extends keyof ZipOutput>(options: { type: T; compression?: 'STORE' | 'DEFLATE'; mimeType?: string }): Promise<ZipOutput[T]>;
}
export declare function crc32(data: Uint8Array, previous?: number): number;
export declare function deflate(data: Uint8Array): Uint8Array<ArrayBuffer>;
export declare function inflate(data: Uint8Array, limit?: number): Uint8Array<ArrayBuffer>;
export default PakerZip;
