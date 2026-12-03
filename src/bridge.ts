import { spawn, execFileSync, ChildProcessWithoutNullStreams } from 'child_process';
import { createInterface } from 'readline';
import { fileURLToPath } from 'url';
import { resolve, dirname } from 'path';

export interface ReadEmailsRequest {
  action: 'read_emails';
  limit: number;
  folder: string;
  unread_only: boolean;
  since_hours?: number;
  search?: string;
  include_body: boolean;
}

export interface CreateEmailRequest {
  action: 'create_email';
  to: string[];
  cc?: string[];
  bcc?: string[];
  subject: string;
  body: string;
  is_html: boolean;
  importance?: 'low' | 'normal' | 'high';
  send: boolean;
  /** Windows-side absolute paths. */
  attachments?: string[];
}

export interface ExitRequest {
  action: 'exit';
}

export type BridgeRequest = ReadEmailsRequest | CreateEmailRequest | ExitRequest;

export interface EmailMessage {
  id: string;
  subject: string;
  fromName: string;
  fromEmail: string;
  receivedDateTime: string;
  isRead: boolean;
  body?: string;
  preview?: string;
}

export interface CreatedEmail {
  entryId: string;
  subject: string;
  to: string;
  cc: string;
  bcc: string;
  status: 'draft' | 'sent';
  folderPath: string;
  attachments: number;
  createdDateTime: string;
}

export type ReadEmailsResponse =
  | { success: true; messages: EmailMessage[] }
  | { success: false; error: string };

export type CreateEmailResponse =
  | { success: true; email: CreatedEmail }
  | { success: false; error: string };

export type BridgeResponse =
  | ReadEmailsResponse
  | CreateEmailResponse
  | { success: true; message?: string }
  | { success: false; error: string };

type PendingRequest = {
  resolve: (value: unknown) => void;
  reject: (err: Error) => void;
};

const WINDOWS_PATH = /^[a-zA-Z]:[\\/]|^\\\\/;

/** Convert a WSL/POSIX path to a Windows path; leaves Windows paths untouched. */
export function toWindowsPath(input: string): string {
  const trimmed = input.trim();
  if (!trimmed || WINDOWS_PATH.test(trimmed)) {
    return trimmed;
  }
  try {
    const converted = execFileSync('wslpath', ['-w', trimmed], { encoding: 'utf8' }).trim();
    if (converted) {
      return converted;
    }
  } catch {
    // Not a WSL environment or the path is not translatable.
  }
  return trimmed;
}

export class OutlookBridge {
  private process?: ChildProcessWithoutNullStreams;
  private readyPromise: Promise<void>;
  private resolveReady!: () => void;
  private rejectReady!: (err: Error) => void;
  private pending?: PendingRequest;
  private queue: Array<{ req: BridgeRequest; resolve: (value: BridgeResponse) => void; reject: (err: Error) => void }> = [];
  private closed = false;
  private stderrBuffer = '';

  constructor() {
    this.readyPromise = new Promise((resolve, reject) => {
      this.resolveReady = resolve;
      this.rejectReady = reject;
    });
  }

  async start(): Promise<void> {
    const scriptPath = resolve(
      dirname(fileURLToPath(import.meta.url)),
      '..',
      'bridge',
      'outlook-bridge.ps1'
    );

    const winPath = toWindowsPath(scriptPath);

    const child = spawn(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', winPath],
      { stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true }
    );

    this.process = child;

    child.on('error', (err) => {
      this.rejectReady(err);
      this.flushError(err);
    });

    child.on('exit', (code, signal) => {
      const message = `Outlook bridge exited (code=${code ?? 'none'}, signal=${signal ?? 'none'}). ${this.stderrBuffer}`;
      const err = new Error(message.trim());
      this.rejectReady(err);
      this.flushError(err);
      this.closed = true;
    });

    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (data: string) => {
      this.stderrBuffer += data;
      if (this.stderrBuffer.length > 2000) {
        this.stderrBuffer = this.stderrBuffer.slice(-2000);
      }
      // eslint-disable-next-line no-console
      console.error('[outlook-bridge]', data.trimEnd());
    });

    const reader = createInterface({
      input: child.stdout,
      crlfDelay: Infinity,
    });

    reader.on('line', (line) => {
      if (!line.trim()) return;
      this.handleLine(line);
    });

    reader.on('close', () => {
      const message = `Outlook bridge stdout closed. ${this.stderrBuffer}`;
      const err = new Error(message.trim());
      this.rejectReady(err);
      this.flushError(err);
    });

    await this.readyPromise;
  }

  private handleLine(line: string): void {
    let parsed: unknown;
    try {
      parsed = JSON.parse(line);
    } catch {
      const err = new Error(`Bridge returned invalid JSON: ${line}`);
      if (this.pending) {
        const { reject } = this.pending;
        this.pending = undefined;
        reject(err);
      } else {
        // eslint-disable-next-line no-console
        console.error('[outlook-bridge] Invalid JSON:', line);
      }
      this.processQueue();
      return;
    }

    if (parsed && typeof parsed === 'object' && 'ready' in parsed) {
      const readyPayload = parsed as { ready: boolean; error?: string };
      if (readyPayload.ready) {
        this.resolveReady();
      } else {
        this.rejectReady(new Error(readyPayload.error || 'Bridge failed to initialize'));
      }
      return;
    }

    if (this.pending) {
      const { resolve, reject } = this.pending;
      this.pending = undefined;
      const response = parsed as BridgeResponse;
      if ('success' in response && response.success === false) {
        reject(new Error(response.error || 'Bridge returned an error'));
      } else {
        resolve(response);
      }
      this.processQueue();
    } else {
      // eslint-disable-next-line no-console
      console.error('[outlook-bridge] Unexpected response:', parsed);
    }
  }

  private flushError(err: Error): void {
    if (this.pending) {
      this.pending.reject(err);
      this.pending = undefined;
    }
    while (this.queue.length) {
      const item = this.queue.shift()!;
      item.reject(err);
    }
  }

  private processQueue(): void {
    if (this.pending || this.queue.length === 0 || this.closed) return;
    const { req, resolve, reject } = this.queue.shift()!;
    this.send(req, resolve, reject);
  }

  private send(
    req: BridgeRequest,
    resolve: (value: BridgeResponse) => void,
    reject: (err: Error) => void
  ): void {
    if (!this.process || this.closed) {
      reject(new Error('Bridge is not running'));
      return;
    }
    this.pending = { resolve: resolve as (value: unknown) => void, reject };
    this.process.stdin.write(JSON.stringify(req) + '\n');
  }

  async request(req: BridgeRequest): Promise<BridgeResponse> {
    await this.readyPromise;
    return new Promise<BridgeResponse>((resolve, reject) => {
      this.queue.push({ req, resolve, reject });
      this.processQueue();
    });
  }

  async readEmails(req: Omit<ReadEmailsRequest, 'action'>): Promise<ReadEmailsResponse> {
    return (await this.request({ action: 'read_emails', ...req })) as ReadEmailsResponse;
  }

  async createEmail(req: Omit<CreateEmailRequest, 'action'>): Promise<CreateEmailResponse> {
    return (await this.request({ action: 'create_email', ...req })) as CreateEmailResponse;
  }

  stop(): void {
    this.closed = true;
    if (this.process && !this.process.killed) {
      try {
        this.process.stdin.end();
      } catch {
        // ignore
      }
      this.process.kill();
    }
  }
}
