import type {WorkbookFileAccess, WorkbookFileHandle} from "../browser-persistence/workbook-file-access";

/** A plain-data handle (structured-cloneable into IndexedDB like a real one); `token` names the file in the registry. */
export interface FakeFileHandle extends WorkbookFileHandle {readonly name: string; readonly token: string}
interface FakeFile {name: string; bytes: Uint8Array; lastModified: number; permission: "granted" | "prompt" | "denied"; removed: boolean}

const domError = (name: string, message: string) => new DOMException(message, name);

/**
 * An in-memory stand-in for the File System Access API, strict like the browser where msheet depends on it:
 * - a permission request rejects (SecurityError) unless it starts inside `gesture()`, i.e. synchronously in the user's
 *   click or key press; a prompt is answered with `answerPermissions` (granted by default);
 * - pickers also need a gesture; their results are queued with `queuePick`;
 * - `write` rejects (NotAllowedError) unless read-write permission was granted; its bytes are invisible until the
 *   writable closes, and the original stays intact after a failure (`failNextWrite`) or abort;
 * - a removed file (`remove`) makes `read` and `write` reject with NotFoundError.
 * `lastModified` comes from a counter that advances on every change.
 */
export class FakeFileSystemAccess implements WorkbookFileAccess {
  private readonly files = new Map<string, FakeFile>();
  private clock = 1_000;
  private tokens = 0;
  private userGesture = false;
  private answer: "granted" | "denied" = "granted";
  private writeFailure: Error | undefined;
  private writeGate: {staged(): void; closing: Promise<void>} | undefined;
  private afterClose: (() => void) | undefined;
  private readonly picks: (FakeFileHandle | null | Error)[] = [];
  /** Every permission request, in order, with whether it started inside a gesture. */
  readonly permissionRequests: {name: string; gesture: boolean}[] = [];
  /** Every picker call, in order, with whether it started inside a gesture. */
  readonly pickerCalls: {gesture: boolean}[] = [];

  /** A file on "disk". Permission starts at "prompt", as for a handle restored from storage. */
  addFile(name: string, bytes: Uint8Array, {permission = "prompt" as FakeFile["permission"]} = {}): FakeFileHandle {
    const token = `file-${++this.tokens}`;
    this.files.set(token, {name, bytes: new Uint8Array(bytes), lastModified: ++this.clock, permission, removed: false});
    return {name, token};
  }
  /** The bytes on disk (a copy). */
  bytes(handle: WorkbookFileHandle) {return new Uint8Array(this.file(handle).bytes);}
  lastModified(handle: WorkbookFileHandle) {return this.file(handle).lastModified;}
  /** Another application rewrote the file. */
  replaceExternally(handle: WorkbookFileHandle, bytes: Uint8Array) {const file = this.file(handle); file.bytes = new Uint8Array(bytes); file.lastModified = ++this.clock;}
  /** The file was moved or deleted. */
  remove(handle: WorkbookFileHandle) {this.file(handle).removed = true;}
  /** The browser forgot the permission (a reload). */
  resetPermission(handle: WorkbookFileHandle) {this.file(handle).permission = "prompt";}
  answerPermissions(answer: "granted" | "denied") {this.answer = answer;}
  /** The next write fails after its data was written to the swap file; the original stays intact. */
  failNextWrite(error: Error = domError("InvalidStateError", "Write failed.")) {this.writeFailure = error;}
  /**
   * Holds the next write after its bytes are staged in the swap file, before it closes: `staged` resolves once the write
   * is held there, `release` lets it close.
   */
  holdWrites() {
    let release!: () => void, signal!: () => void;
    const staged = new Promise<void>(resolve => {signal = resolve;});
    this.writeGate = {staged: signal, closing: new Promise<void>(resolve => {release = resolve;})};
    return {staged, release};
  }
  /** Runs `run` right after the next write closes, before the writer sees it finish (another application acting then). */
  afterNextClose(run: () => void) {this.afterClose = run;}
  queuePick(result: FakeFileHandle | null | Error) {this.picks.push(result);}
  /** Runs `run` as the user's gesture: calls it makes synchronously count as user-activated. */
  gesture<T>(run: () => T): T {
    this.userGesture = true;
    try {return run();} finally {this.userGesture = false;}
  }

  pickOpen(): Promise<{file: File; handle: WorkbookFileHandle} | null> {
    this.pickerCalls.push({gesture: this.userGesture});
    if (!this.userGesture) return Promise.reject(domError("SecurityError", "Must be handling a user gesture to show a file picker."));
    const pick = this.picks.shift();
    if (pick instanceof Error) return Promise.reject(pick);
    if (!pick) return Promise.resolve(null);
    return this.read(pick).then(file => ({file, handle: pick}));
  }

  permission(handle: WorkbookFileHandle, request: boolean): Promise<boolean> {
    let file: FakeFile;
    try {file = this.file(handle);} catch (error) {return Promise.reject(error);}
    if (!request) return Promise.resolve(file.permission === "granted");
    this.permissionRequests.push({name: file.name, gesture: this.userGesture});
    if (!this.userGesture) return Promise.reject(domError("SecurityError", "User activation is required to request permissions."));
    if (file.permission === "prompt") file.permission = this.answer;
    return Promise.resolve(file.permission === "granted");
  }

  async read(handle: WorkbookFileHandle): Promise<File> {
    const file = this.live(handle), bytes = new Uint8Array(file.bytes);
    const result = new File([bytes], file.name, {lastModified: file.lastModified});
    // jsdom's File has no arrayBuffer.
    Object.defineProperty(result, "arrayBuffer", {value: async () => new Uint8Array(bytes).buffer});
    return result;
  }

  async write(handle: WorkbookFileHandle, bytes: Uint8Array): Promise<void> {
    const file = this.live(handle);
    if (file.permission !== "granted") throw domError("NotAllowedError", "Write permission was not granted.");
    // createWritable() + write(): the data goes to a swap file; the file on disk is unchanged until close().
    // Only the next write is held: a write started meanwhile goes through.
    const swap = new Uint8Array(bytes), gate = this.writeGate;
    this.writeGate = undefined;
    if (gate) {gate.staged(); await gate.closing;}
    const failure = this.writeFailure; this.writeFailure = undefined;
    if (failure) throw failure;
    this.live(handle);
    file.bytes = swap; file.lastModified = ++this.clock;
    const after = this.afterClose; this.afterClose = undefined;
    after?.();
  }

  private file(handle: WorkbookFileHandle) {
    const file = this.files.get((handle as FakeFileHandle).token);
    if (!file) throw new Error("Unknown fake file handle.");
    return file;
  }
  private live(handle: WorkbookFileHandle) {
    const file = this.file(handle);
    if (file.removed) throw domError("NotFoundError", "A requested file or directory could not be found.");
    return file;
  }
}
