import { EngineError, type AppKind, type DocumentEngine, type FileInfo } from './types';

/** The shape of Tauri's `invoke`, passed in so this package has no Tauri dependency. */
export type Invoke = <T>(command: string, args?: Record<string, unknown>) => Promise<T>;

/** The document engine backed by the Rust core, through Tauri commands. */
export function createTauriEngine(invoke: Invoke): DocumentEngine {
  const call = async <T>(command: string, args: Record<string, unknown>): Promise<T> => {
    try {
      return await invoke<T>(command, args);
    } catch (error) {
      throw EngineError.from(error);
    }
  };
  return {
    inspect: (path) => call<FileInfo>('inspect_file', { path }),
    createBlank: (kind: AppKind, path) => call<FileInfo>('create_blank', { kind, path }),
    saveCopy: (source, destination) => call<FileInfo>('save_copy', { source, destination }),
  };
}
