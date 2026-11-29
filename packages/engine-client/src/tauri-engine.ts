import { EngineError, type AppKind, type DocumentEngine, type FileInfo } from './types';
import type { AddedImage, DisplayList, OpenedWriter, SaveRequest } from './word';

/** The shape of Tauri's `invoke`, passed in so this package has no Tauri dependency. */
export type Invoke = <T>(
  command: string,
  args?: Record<string, unknown> | Uint8Array,
  options?: { headers: Record<string, string> },
) => Promise<T>;

/** The document engine backed by the Rust core, through Tauri commands. */
export function createTauriEngine(invoke: Invoke): DocumentEngine {
  const call = async <T>(
    command: string,
    args: Record<string, unknown> | Uint8Array,
    options?: { headers: Record<string, string> },
  ): Promise<T> => {
    try {
      return await invoke<T>(command, args, options);
    } catch (error) {
      throw EngineError.from(error);
    }
  };
  return {
    inspect: (path) => call<FileInfo>('inspect_file', { path }),
    createBlank: (kind: AppKind, path) => call<FileInfo>('create_blank', { kind, path }),
    saveCopy: (source, destination) => call<FileInfo>('save_copy', { source, destination }),
    writer: {
      open: (path) => call<OpenedWriter>('writer_open', { path }),
      create: () => call<OpenedWriter>('writer_new', {}),
      close: (handle) => call<void>('writer_close', { handle }),
      async media(handle, name) {
        const result = await call<ArrayBuffer | number[]>('writer_media', { handle, name });
        return result instanceof ArrayBuffer ? new Uint8Array(result) : Uint8Array.from(result);
      },
      addImageFile: (handle, path) => call<AddedImage>('writer_add_image', { handle, path }),
      addImageData: (handle, bytes) =>
        call<AddedImage>('writer_add_image_data', bytes, {
          headers: { 'x-handle': String(handle) },
        }),
      save: (handle, request: SaveRequest, path) =>
        call<FileInfo>('writer_save', { handle, request, path }),
      exportPdf: (handle, list: DisplayList, path) =>
        call<void>('writer_export_pdf', { handle, list, path }),
    },
  };
}
