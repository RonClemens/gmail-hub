/** A file store the filing tools can work on (Nextcloud, Google Drive). Paths are "/a/b" relative to the store's root. */
export interface StoreEntry {
  path: string;
  name: string;
  type: "file" | "folder";
  size: number;
  contentType?: string;
  modified?: string; // ISO
  id?: string;
  tags?: string[];
  link?: string;
}

export interface StoreSearch {
  name?: string;
  under?: string;
  contentType?: string;
  modifiedAfter?: string;
  limit: number;
}

export class StoreError extends Error {
  constructor(message: string, readonly status: number) {
    super(message);
  }
}

export interface FileStore {
  /** Shown in tool descriptions, e.g. "Nextcloud" or "Google Drive (main)". */
  readonly label: string;
  /** Whether a move/upload may replace an existing item. */
  readonly canOverwrite: boolean;
  stat(path: string): Promise<StoreEntry>;
  exists(path: string): Promise<boolean>;
  list(path: string): Promise<{ folder: StoreEntry; entries: StoreEntry[] }>;
  search(opts: StoreSearch): Promise<StoreEntry[]>;
  download(path: string): Promise<{ bytes: Buffer; contentType: string }>;
  /** Image preview (photo downscale or PDF page 1); undefined when the store can't make one. */
  preview(entry: StoreEntry, size: number): Promise<{ bytes: Buffer; contentType: string } | undefined>;
  upload(path: string, bytes: Buffer, contentType: string, overwrite: boolean): Promise<void>;
  /** Returns the folders it created. */
  mkdir(path: string, parents: boolean): Promise<string[]>;
  move(from: string, to: string, overwrite: boolean): Promise<void>;
  listTags(): Promise<string[]>;
  /** Returns the item's tags afterwards and the tags newly created on the server. */
  setTags(path: string, add: string[], remove: string[]): Promise<{ tags: string[]; created: string[] }>;
}
