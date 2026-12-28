// Internal minimal Node.js built-in ambient type declarations used only during
// `@rspreadsheet/server` compilation so `tsc` succeeds cleanly without requiring
// `@types/node` in offline/isolated builds.
// Not emitted to `dist/` and not included in the published npm tarball.

declare namespace NodeJS {
  interface ProcessEnv {
    [key: string]: string | undefined;
  }

  type Signals = 'SIGINT' | 'SIGTERM' | 'SIGKILL' | 'SIGHUP' | 'SIGQUIT';

  interface ReadableStream {
    setEncoding?(encoding: string): this;
    on(event: 'data', listener: (chunk: string | Uint8Array) => void): this;
    on(event: 'end' | 'close', listener: () => void): this;
    on(event: 'error', listener: (err: Error) => void): this;
    destroy?(error?: Error): this;
  }

  interface WritableStream {
    write(chunk: string | Uint8Array): boolean;
    end(): this;
    on(event: 'error', listener: (err: Error) => void): this;
    destroy?(error?: Error): this;
  }

  interface Process {
    readonly argv: string[];
    readonly env: ProcessEnv;
    readonly platform: string;
    readonly arch: string;
    readonly stdout: WritableStream;
    readonly stderr: WritableStream;
    exitCode: number | undefined;
    cwd(): string;
    exit(code?: number): never;
    kill(pid: number, signal?: Signals | 0): true;
    on(event: Signals, listener: () => void): this;
    off(event: Signals, listener: () => void): this;
    once(event: Signals, listener: () => void): this;
  }
}

declare const process: NodeJS.Process;

interface NodeTimer {
  unref?(): void;
}

declare module 'node:child_process' {
  export interface SpawnOptions {
    cwd?: string;
    env?: NodeJS.ProcessEnv;
    shell?: boolean;
    stdio?:
      | 'inherit'
      | 'pipe'
      | 'ignore'
      | Array<'inherit' | 'pipe' | 'ignore'>;
    windowsHide?: boolean;
  }

  export interface ChildProcess {
    readonly pid: number | undefined;
    readonly exitCode: number | null;
    readonly signalCode: NodeJS.Signals | null;
    readonly killed: boolean;
    readonly stdin: NodeJS.WritableStream | null;
    readonly stdout: NodeJS.ReadableStream | null;
    readonly stderr: NodeJS.ReadableStream | null;
    kill(signal?: NodeJS.Signals | number): boolean;
    on(event: 'error', listener: (err: Error) => void): this;
    on(
      event: 'exit' | 'close',
      listener: (code: number | null, signal: NodeJS.Signals | null) => void,
    ): this;
    once(event: 'error', listener: (err: Error) => void): this;
    once(
      event: 'exit' | 'close',
      listener: (code: number | null, signal: NodeJS.Signals | null) => void,
    ): this;
    off(event: 'error', listener: (err: Error) => void): this;
    off(
      event: 'exit' | 'close',
      listener: (code: number | null, signal: NodeJS.Signals | null) => void,
    ): this;
  }

  export function spawn(
    command: string,
    args?: readonly string[],
    options?: SpawnOptions,
  ): ChildProcess;

  export interface ExecFileOptions {
    shell?: boolean;
    windowsHide?: boolean;
    timeout?: number;
  }

  export function execFile(
    file: string,
    args: readonly string[],
    options: ExecFileOptions,
    callback: (error: Error | null, stdout: string, stderr: string) => void,
  ): ChildProcess;
}

declare module 'node:fs' {
  export const constants: {
    readonly F_OK: number;
    readonly X_OK: number;
  };

  export interface Stats {
    isFile(): boolean;
  }

  export function statSync(path: string): Stats;
  export function accessSync(path: string, mode?: number): void;
  export function readFileSync(path: string, encoding: 'utf8'): string;
}

declare module 'node:path' {
  export const delimiter: string;
  export const sep: string;
  export function dirname(p: string): string;
  export function join(...paths: string[]): string;
  export function resolve(...paths: string[]): string;
}

declare module 'node:url' {
  export function fileURLToPath(url: string | URL): string;
}

declare module 'node:os' {
  export interface NetworkInterfaceInfo {
    readonly address: string;
    readonly family: 'IPv4' | 'IPv6' | 4 | 6;
    readonly internal: boolean;
  }

  export function networkInterfaces(): Record<string, NetworkInterfaceInfo[] | undefined>;
}

declare module 'node:crypto' {
  export function randomInt(min: number, max: number): number;
}

declare module 'node:http' {
  export interface IncomingMessage {
    readonly statusCode?: number;
    setEncoding(encoding: string): void;
    on(event: 'data', listener: (chunk: string) => void): this;
    on(event: 'end', listener: () => void): this;
    on(event: 'error', listener: (err: Error) => void): this;
    resume(): void;
  }

  export interface ClientRequest {
    on(event: 'error', listener: (err: Error) => void): this;
    on(event: 'timeout', listener: () => void): this;
    setTimeout(msecs: number, callback?: () => void): this;
    destroy(error?: Error): this;
    end(): void;
  }

  export interface RequestOptions {
    protocol?: string;
    hostname?: string;
    port?: number | string;
    path?: string;
    method?: string;
    headers?: Record<string, string>;
    timeout?: number;
  }

  export function request(
    options: RequestOptions,
    callback?: (res: IncomingMessage) => void,
  ): ClientRequest;
}
