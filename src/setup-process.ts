import { spawn } from 'node:child_process';
import { join } from 'node:path';

export interface SetupProcessOptions {
  cwd?: string;
  env: NodeJS.ProcessEnv;
  signal?: AbortSignal;
  timeoutMs?: number;
  maxOutputBytes?: number;
  onOutput?: (stream: 'stdout' | 'stderr', text: string) => void;
}
export interface SetupProcessResult { stdout: string; stderr: string; exitCode: number }

export class SetupProcessError extends Error {
  constructor(public code: 'cancelled' | 'timeout' | 'output-limit' | 'spawn' | 'cleanup', message: string) {
    super(message); this.name = 'SetupProcessError';
  }
}

const WINDOWS_JOB_RUNNER = String.raw`
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
try {
  $settings = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::ReadLine())) | ConvertFrom-Json
  Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class DocioSetupJob {
  public static bool Failed=false;
  static int Fail(int code) { Failed=true; return code; }
  [StructLayout(LayoutKind.Sequential)] struct STARTUPINFO {
    public uint cb; public string reserved; public string desktop; public string title;
    public uint x,y,xSize,ySize,xChars,yChars,fill,flags; public ushort show,reservedSize;
    public IntPtr reserved2,input,output,error;
  }
  [StructLayout(LayoutKind.Sequential)] struct PROCESS_INFORMATION { public IntPtr process,thread; public uint pid,tid; }
  [StructLayout(LayoutKind.Sequential)] struct BASIC_LIMITS {
    public long processTime,jobTime; public uint flags; public UIntPtr minSet,maxSet; public uint active;
    public UIntPtr affinity; public uint priority,scheduling;
  }
  [StructLayout(LayoutKind.Sequential)] struct IO_COUNTERS { public ulong readOps,writeOps,otherOps,readBytes,writeBytes,otherBytes; }
  [StructLayout(LayoutKind.Sequential)] struct EXTENDED_LIMITS {
    public BASIC_LIMITS basic; public IO_COUNTERS io; public UIntPtr processMemory,jobMemory,peakProcessMemory,peakJobMemory;
  }
  [StructLayout(LayoutKind.Sequential)] struct ACCOUNTING {
    public long userTime,kernelTime,periodUserTime,periodKernelTime; public uint pageFaults,total,active,terminated;
  }
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern IntPtr CreateJobObject(IntPtr attributes,string name);
  [DllImport("kernel32.dll", SetLastError=true)] static extern bool SetInformationJobObject(IntPtr job,int type,ref EXTENDED_LIMITS value,uint length);
  [DllImport("kernel32.dll", SetLastError=true)] static extern bool QueryInformationJobObject(IntPtr job,int type,out ACCOUNTING value,uint length,IntPtr returned);
  [DllImport("kernel32.dll", SetLastError=true)] static extern bool AssignProcessToJobObject(IntPtr job,IntPtr process);
  [DllImport("kernel32.dll", SetLastError=true)] static extern bool TerminateJobObject(IntPtr job,uint code);
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern bool CreateProcess(string app,StringBuilder command,IntPtr processAttributes,IntPtr threadAttributes,bool inherit,uint flags,IntPtr environment,string cwd,ref STARTUPINFO startup,out PROCESS_INFORMATION info);
  [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int kind);
  [DllImport("kernel32.dll")] static extern uint ResumeThread(IntPtr thread);
  [DllImport("kernel32.dll")] static extern uint WaitForSingleObject(IntPtr handle,uint milliseconds);
  [DllImport("kernel32.dll")] static extern bool GetExitCodeProcess(IntPtr process,out uint code);
  [DllImport("kernel32.dll")] static extern bool TerminateProcess(IntPtr process,uint code);
  [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
  static string Quote(string value) {
    StringBuilder quoted = new StringBuilder("\""); int slashes=0;
    foreach(char c in value) {
      if(c=='\\') { slashes++; continue; }
      if(c=='"') { quoted.Append('\\',slashes*2+1); quoted.Append('"'); }
      else { quoted.Append('\\',slashes); quoted.Append(c); }
      slashes=0;
    }
    quoted.Append('\\',slashes*2); quoted.Append('"'); return quoted.ToString();
  }
  public static int Run(string executable,string[] args,string cwd) {
    IntPtr job=CreateJobObject(IntPtr.Zero,null); if(job==IntPtr.Zero) return Fail(254);
    PROCESS_INFORMATION process=new PROCESS_INFORMATION(); bool assigned=false;
    try {
      EXTENDED_LIMITS limits=new EXTENDED_LIMITS(); limits.basic.flags=0x2000;
      if(!SetInformationJobObject(job,9,ref limits,(uint)Marshal.SizeOf(typeof(EXTENDED_LIMITS)))) return Fail(254);
      StringBuilder command=new StringBuilder(Quote(executable));
      foreach(string arg in args) { command.Append(' '); command.Append(Quote(arg)); }
      STARTUPINFO startup=new STARTUPINFO(); startup.cb=(uint)Marshal.SizeOf(typeof(STARTUPINFO)); startup.flags=0x100;
      startup.input=IntPtr.Zero; startup.output=GetStdHandle(-11); startup.error=GetStdHandle(-12);
      if(!CreateProcess(executable,command,IntPtr.Zero,IntPtr.Zero,true,0x08000004,IntPtr.Zero,String.IsNullOrEmpty(cwd)?null:cwd,ref startup,out process)) return Fail(253);
      if(!AssignProcessToJobObject(job,process.process)) { TerminateProcess(process.process,254); WaitForSingleObject(process.process,10000); return Fail(254); }
      assigned=true;
      int cancel=0;
      Thread reader=new Thread(delegate() { try { Console.ReadLine(); } catch {} Interlocked.Exchange(ref cancel,1); }); reader.IsBackground=true; reader.Start();
      if(ResumeThread(process.thread)==0xffffffff) return Fail(254);
      while(WaitForSingleObject(process.process,50)==258 && Interlocked.CompareExchange(ref cancel,0,0)==0) {}
      uint exitCode=1; GetExitCodeProcess(process.process,out exitCode);
      if(!TerminateJobObject(job,1)) return Fail(252);
      DateTime deadline=DateTime.UtcNow.AddSeconds(10);
      while(true) {
        ACCOUNTING accounting;
        if(!QueryInformationJobObject(job,1,out accounting,(uint)Marshal.SizeOf(typeof(ACCOUNTING)),IntPtr.Zero)) return Fail(252);
        if(accounting.active==0) break;
        if(DateTime.UtcNow>=deadline) return Fail(252);
        Thread.Sleep(20);
      }
      return unchecked((int)exitCode);
    } finally {
      if(process.thread!=IntPtr.Zero) CloseHandle(process.thread);
      if(process.process!=IntPtr.Zero) { if(!assigned) TerminateProcess(process.process,254); CloseHandle(process.process); }
      CloseHandle(job);
    }
  }
}
'@
  $result = [DocioSetupJob]::Run([string]$settings.executable, [string[]]@($settings.args), [string]$settings.cwd)
  if ([DocioSetupJob]::Failed) { [Console]::Error.WriteLine('DOCIO_SETUP_FAILURE:' + $result) }
  exit $result
} catch { [Console]::Error.WriteLine('DOCIO_SETUP_FAILURE:254'); exit 254 }
`;

export async function runSetupProcess(executable: string, args: readonly string[], options: SetupProcessOptions): Promise<SetupProcessResult> {
  if (options.signal?.aborted) throw new SetupProcessError('cancelled', 'Preparation was cancelled.');
  const timeoutMs = options.timeoutMs ?? 15_000;
  const maxOutputBytes = options.maxOutputBytes ?? 128 * 1024;
  if (!Number.isSafeInteger(timeoutMs) || timeoutMs < 1 || !Number.isSafeInteger(maxOutputBytes) || maxOutputBytes < 1) throw new Error('Invalid preparation process limits.');
  return new Promise((resolve, reject) => {
    const windows = process.platform === 'win32';
    const child = spawn(windows ? join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe') : executable,
      windows ? ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(WINDOWS_JOB_RUNNER, 'utf16le').toString('base64')] : [...args],
      { cwd: options.cwd, env: options.env, windowsHide: true, detached: !windows, shell: false, stdio: [windows ? 'pipe' : 'ignore', 'pipe', 'pipe'] });
    if (windows) {
      child.stdin?.on('error', () => {});
      child.stdin?.write(`${Buffer.from(JSON.stringify({ executable, args, cwd: options.cwd ?? '' })).toString('base64')}\n`);
    }
    const output: Record<'stdout' | 'stderr', Buffer[]> = { stdout: [], stderr: [] };
    let bytes = 0;
    let failure: SetupProcessError | undefined;
    let stopping: Promise<void> | undefined;
    let closed = false;
    const cleanup = () => { clearTimeout(timer); options.signal?.removeEventListener('abort', cancel); };
    const stop = (error: SetupProcessError) => {
      failure ??= error;
      stopping ??= (async () => {
        if (!child.pid) return;
        if (windows) {
          child.stdin?.end('cancel\n');
          await new Promise<void>((done, fail) => {
            const killTimer = setTimeout(() => { child.kill(); fail(new SetupProcessError('cleanup', 'Could not confirm preparation process tree termination.')); }, 12_000);
            child.once('close', () => { clearTimeout(killTimer); done(); });
          });
        } else {
          try { process.kill(-child.pid, 'SIGKILL'); }
          catch (error) { if ((error as NodeJS.ErrnoException).code !== 'ESRCH') throw new SetupProcessError('cleanup', 'Could not terminate preparation process group.'); }
          const deadline = Date.now() + 10_000;
          for (;;) {
            try { process.kill(-child.pid, 0); }
            catch (error) { if ((error as NodeJS.ErrnoException).code === 'ESRCH') break; throw new SetupProcessError('cleanup', 'Could not verify preparation process group termination.'); }
            if (Date.now() >= deadline) throw new SetupProcessError('cleanup', 'Preparation process group did not finish terminating.');
            await new Promise(done => setTimeout(done, 20));
          }
        }
      })();
      void stopping.catch(error => { child.kill(); cleanup(); reject(error); });
    };
    const cancel = () => stop(new SetupProcessError('cancelled', 'Preparation was cancelled.'));
    const timer = setTimeout(() => stop(new SetupProcessError('timeout', 'Preparation process exceeded its time limit.')), timeoutMs);
    options.signal?.addEventListener('abort', cancel, { once: true });
    if (options.signal?.aborted) cancel();
    for (const stream of ['stdout', 'stderr'] as const) child[stream]!.on('data', (chunk: Buffer) => {
      bytes += chunk.length;
      if (bytes > maxOutputBytes) { stop(new SetupProcessError('output-limit', 'Preparation process exceeded its output limit.')); return; }
      output[stream].push(chunk);
      try { options.onOutput?.(stream, chunk.toString('utf8')); }
      catch { stop(new SetupProcessError('output-limit', 'Preparation output observer failed.')); }
    });
    child.once('error', () => { failure ??= new SetupProcessError('spawn', 'Could not start the selected preparation executable.'); });
    child.once('close', async code => {
      closed = true; cleanup();
      try {
        const stderr = Buffer.concat(output.stderr).toString('utf8');
        if (windows && code === 252 && stderr.includes('DOCIO_SETUP_FAILURE:252')) throw new SetupProcessError('cleanup', 'Could not confirm preparation process tree termination.');
        if (windows && (code === 253 || code === 254) && stderr.includes(`DOCIO_SETUP_FAILURE:${code}`)) throw new SetupProcessError('spawn', 'Controlled preparation process isolation is unavailable.');
        await stopping;
        if (failure) reject(failure);
        else resolve({ stdout: Buffer.concat(output.stdout).toString('utf8'), stderr: Buffer.concat(output.stderr).toString('utf8'), exitCode: code ?? -1 });
      } catch (error) { reject(error); }
    });
  });
}
