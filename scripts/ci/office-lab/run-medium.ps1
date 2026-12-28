# Test machines only. Starts one command as the same user but without administrator rights (medium integrity),
# the way Office runs on a person's own computer. The cloud test machine's account is always elevated, and an elevated
# Office does not see add-ins that are registered for the current user only.
# The command line is read from a text file so that no quoting gets lost on the way.
param([Parameter(Mandatory = $true)][string]$CommandFile, [string]$WorkDir = 'C:\', [int]$WaitMinutes = 50)
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System; using System.Text; using System.ComponentModel; using System.Runtime.InteropServices;
using System.Security.AccessControl; using System.Security.Principal;
public static class MediumLauncher {
  [StructLayout(LayoutKind.Sequential)] struct SID_AND_ATTRIBUTES { public IntPtr Sid; public uint Attributes; }
  [StructLayout(LayoutKind.Sequential)] struct TOKEN_MANDATORY_LABEL { public SID_AND_ATTRIBUTES Label; }
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct STARTUPINFO {
    public int cb; public string lpReserved; public string lpDesktop; public string lpTitle;
    public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
    public short wShowWindow, cbReserved2; public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
  }
  [StructLayout(LayoutKind.Sequential)] struct PROCESS_INFORMATION { public IntPtr hProcess, hThread; public int dwProcessId, dwThreadId; }
  [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
  [DllImport("user32.dll")] static extern void keybd_event(byte key, byte scan, uint flags, UIntPtr extra);
  [DllImport("user32.dll", SetLastError = true)] static extern bool SystemParametersInfo(uint action, uint param, IntPtr value, uint change);
  [DllImport("user32.dll", SetLastError = true)] static extern bool SystemParametersInfo(uint action, uint param, out uint value, uint change);
  // The desktop of this machine runs with administrator rights. While it is in front, Windows takes no mouse clicks from the lab, and an Office
  // that starts may not come to the front by itself. On a person's computer a double-clicked file does come to the front: allow that here.
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindow(string cls, string title);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  // Presses the "x" of the machine's own message about the paging file whenever it shows up, as long as this launcher runs.
  public static void CloseMachineNotes() {
    var t = new System.Threading.Thread(delegate() {
      while (true) {
        IntPtr h = FindWindow("#32770", "System Properties");
        if (h != IntPtr.Zero) {
          uint pid; GetWindowThreadProcessId(h, out pid); string who = pid.ToString();
          try { using (var p = System.Diagnostics.Process.GetProcessById((int)pid)) who = p.ProcessName; } catch (Exception) { }
          Notes += DateTime.Now.ToString("HH:mm:ss") + " closed the paging file message of " + who + "; "; PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
        }
        System.Threading.Thread.Sleep(400);
      }
    });
    t.IsBackground = true; t.Start();
  }
  public static string LetWindowsComeToTheFront() {
    keybd_event(0x12, 0, 0, UIntPtr.Zero); keybd_event(0x12, 0, 2, UIntPtr.Zero);
    bool ok = SystemParametersInfo(0x2001, 0, IntPtr.Zero, 2); uint now; SystemParametersInfo(0x2000, 0, out now, 0);
    return "windows may come to the front: " + ok + ", lock time now " + now;
  }
  [DllImport("kernel32.dll", SetLastError = true)] static extern uint WaitForSingleObject(IntPtr h, uint ms);
  [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetExitCodeProcess(IntPtr h, out uint code);
  [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);
  [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
  [DllImport("advapi32.dll", SetLastError = true)] static extern bool CreateRestrictedToken(IntPtr token, uint flags, uint disableSidCount, IntPtr sidsToDisable, uint deletePrivilegeCount, IntPtr privilegesToDelete, uint restrictedSidCount, IntPtr sidsToRestrict, out IntPtr newToken);
  [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool ConvertStringSidToSid(string sid, out IntPtr psid);
  [DllImport("advapi32.dll")] static extern int GetLengthSid(IntPtr sid);
  [DllImport("advapi32.dll", SetLastError = true)] static extern bool SetTokenInformation(IntPtr token, int infoClass, ref TOKEN_MANDATORY_LABEL info, int length);
  [DllImport("advapi32.dll", SetLastError = true)] static extern bool SetTokenInformation(IntPtr token, int infoClass, IntPtr info, int length);
  [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int infoClass, IntPtr info, int length, out int returned);
  [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool CreateProcessAsUser(IntPtr token, string app, StringBuilder commandLine, IntPtr pa, IntPtr ta, bool inherit, uint flags, IntPtr env, string cwd, ref STARTUPINFO si, out PROCESS_INFORMATION pi);
  static Exception Fail(string what) { int e = Marshal.GetLastWin32Error(); return new Exception(what + " failed: " + e + " " + new Win32Exception(e).Message); }
  public static string Notes = "";
  // What Windows also does for an everyday token: new objects belong to the user (not to the Administrators group,
  // which the token can no longer use), and the user may open them.
  static void MakeUserTheOwner(IntPtr limited) {
    SecurityIdentifier user = WindowsIdentity.GetCurrent().User;
    byte[] sidBytes = new byte[user.BinaryLength]; user.GetBinaryForm(sidBytes, 0);
    IntPtr pSid = Marshal.AllocHGlobal(sidBytes.Length); Marshal.Copy(sidBytes, 0, pSid, sidBytes.Length);
    IntPtr owner = Marshal.AllocHGlobal(IntPtr.Size); Marshal.WriteIntPtr(owner, pSid);
    if (!SetTokenInformation(limited, 4, owner, IntPtr.Size)) Notes += "owner not set: " + Marshal.GetLastWin32Error() + "; "; else Notes += "owner = user; ";
    int len; GetTokenInformation(limited, 6, IntPtr.Zero, 0, out len);
    if (len <= 0) { Notes += "default DACL not read; "; return; }
    IntPtr buf = Marshal.AllocHGlobal(len);
    if (!GetTokenInformation(limited, 6, buf, len, out len)) { Notes += "default DACL not read: " + Marshal.GetLastWin32Error() + "; "; return; }
    IntPtr pAcl = Marshal.ReadIntPtr(buf);
    RawAcl acl;
    if (pAcl != IntPtr.Zero) { int size = (ushort)Marshal.ReadInt16(pAcl, 2); byte[] bytes = new byte[size]; Marshal.Copy(pAcl, bytes, 0, size); acl = new RawAcl(bytes, 0); }
    else acl = new RawAcl(2, 1);
    acl.InsertAce(0, new CommonAce(AceFlags.None, AceQualifier.AccessAllowed, 0x10000000, user, false, null));
    byte[] nb = new byte[acl.BinaryLength]; acl.GetBinaryForm(nb, 0);
    IntPtr pNew = Marshal.AllocHGlobal(nb.Length); Marshal.Copy(nb, 0, pNew, nb.Length);
    IntPtr tdd = Marshal.AllocHGlobal(IntPtr.Size); Marshal.WriteIntPtr(tdd, pNew);
    if (!SetTokenInformation(limited, 6, tdd, IntPtr.Size)) Notes += "default DACL not set: " + Marshal.GetLastWin32Error() + "; "; else Notes += "default DACL has the user; ";
  }
  public static int Run(string commandLine, string cwd, int waitMs) {
    IntPtr token, limited, sid;
    if (!OpenProcessToken(GetCurrentProcess(), 0x02000000, out token)) throw Fail("OpenProcessToken");
    // LUA_TOKEN (0x4): the same kind of token Windows gives a signed-in administrator for everyday programs.
    if (!CreateRestrictedToken(token, 0x4, 0, IntPtr.Zero, 0, IntPtr.Zero, 0, IntPtr.Zero, out limited)) throw Fail("CreateRestrictedToken");
    try { MakeUserTheOwner(limited); } catch (Exception ex) { Notes += "owner step: " + ex.Message + "; "; }
    if (!ConvertStringSidToSid("S-1-16-8192", out sid)) throw Fail("ConvertStringSidToSid");
    var label = new TOKEN_MANDATORY_LABEL(); label.Label.Sid = sid; label.Label.Attributes = 0x20;
    if (!SetTokenInformation(limited, 25, ref label, Marshal.SizeOf(typeof(TOKEN_MANDATORY_LABEL)) + GetLengthSid(sid))) throw Fail("SetTokenInformation(integrity)");
    var si = new STARTUPINFO(); si.cb = Marshal.SizeOf(typeof(STARTUPINFO)); si.lpDesktop = "winsta0\\default";
    si.dwFlags = 1; si.wShowWindow = 0;   // a console of its own, hidden: command-line tools it starts then show no window either
    PROCESS_INFORMATION pi;
    // 0x10 = new console; the child inherits this process's environment.
    if (!CreateProcessAsUser(limited, null, new StringBuilder(commandLine), IntPtr.Zero, IntPtr.Zero, false, 0x00000010, IntPtr.Zero, cwd, ref si, out pi)) throw Fail("CreateProcessAsUser");
    uint waited = WaitForSingleObject(pi.hProcess, (uint)waitMs);
    uint code = 259; GetExitCodeProcess(pi.hProcess, out code);
    CloseHandle(pi.hThread); CloseHandle(pi.hProcess); CloseHandle(limited); CloseHandle(token);
    return waited == 0 ? (int)code : -1;
  }
}
'@
$commandLine = [IO.File]::ReadAllText($CommandFile).Trim()
'medium launcher: ' + $commandLine
# The test machine shows a message of its own about the paging file. It belongs to an administrator's program, and while it holds the keyboard
# Windows lets nothing without administrator rights use the mouse. A person's computer has no such message: put it away as long as the lab runs.
[MediumLauncher]::CloseMachineNotes(); Start-Sleep -Seconds 1
[MediumLauncher]::LetWindowsComeToTheFront()
try {
  $code = [MediumLauncher]::Run($commandLine, $WorkDir, $WaitMinutes * 60000)
  'medium launcher: ' + [MediumLauncher]::Notes
  'medium launcher: process ended, exit code ' + $code + ' (-1 = still running when the wait ended)'
  exit 0
} catch {
  'medium launcher FAILED: ' + $_.Exception.Message + ' / ' + $_.Exception.InnerException + ' / ' + [MediumLauncher]::Notes
  exit 3
}
