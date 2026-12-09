param([switch]$RequireUnlocked)
$ErrorActionPreference='Stop'
$sessionProbeSource=@'
using System;
using System.Runtime.InteropServices;
public static class ReadOnlySessionStateProbe {
 [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
 public struct Level1 {
  public UInt32 SessionId; public Int32 SessionState; public Int32 SessionFlags;
  [MarshalAs(UnmanagedType.ByValTStr,SizeConst=33)] public string WinStationName;
  [MarshalAs(UnmanagedType.ByValTStr,SizeConst=21)] public string UserName;
  [MarshalAs(UnmanagedType.ByValTStr,SizeConst=18)] public string DomainName;
  public Int64 LogonTime,ConnectTime,DisconnectTime,LastInputTime,CurrentTime;
  public UInt32 IncomingBytes,OutgoingBytes,IncomingFrames,OutgoingFrames,IncomingCompressedBytes,OutgoingCompressedBytes;
 }
 [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
 public struct InfoEx {public UInt32 Level; public Level1 Data;}
 [DllImport("wtsapi32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
 static extern bool WTSQuerySessionInformationW(IntPtr server,Int32 sessionId,Int32 infoClass,out IntPtr buffer,out Int32 bytes);
 [DllImport("wtsapi32.dll")] static extern void WTSFreeMemory(IntPtr buffer);
 [DllImport("kernel32.dll")] public static extern UInt32 WTSGetActiveConsoleSessionId();
 public static string Query(Int32 sessionId) {
  IntPtr buffer=IntPtr.Zero; Int32 bytes=0;
  try {
   if(!WTSQuerySessionInformationW(IntPtr.Zero,sessionId,25,out buffer,out bytes))return "Unknown; Win32Error="+Marshal.GetLastWin32Error();
   if(buffer==IntPtr.Zero || bytes<Marshal.SizeOf<InfoEx>())return "Unknown; incomplete buffer; bytes="+bytes;
   InfoEx value=Marshal.PtrToStructure<InfoEx>(buffer);
   if(value.Level!=1 || value.Data.SessionId!=(UInt32)sessionId)return "Unknown; session or structure level mismatch";
   string state=value.Data.SessionFlags==0?"Locked":value.Data.SessionFlags==1?"Unlocked":"Unknown";
   return state+"; SessionFlags="+value.Data.SessionFlags+"; ConnectionState="+value.Data.SessionState+"; BufferBytes="+bytes+"; StructureBytes="+Marshal.SizeOf<InfoEx>();
  }finally{if(buffer!=IntPtr.Zero)WTSFreeMemory(buffer);}
 }
}
'@
if (-not ('ReadOnlySessionStateProbe' -as [type])) { Add-Type -TypeDefinition $sessionProbeSource }
$probeTimer=[Diagnostics.Stopwatch]::StartNew()
$processSession=[Diagnostics.Process]::GetCurrentProcess().SessionId
$consoleSession=[ReadOnlySessionStateProbe]::WTSGetActiveConsoleSessionId()
$samples=@()
for($i=0;$i -lt 3;$i++){
 $samples += [pscustomobject]@{
  CheckedUTC=[DateTime]::UtcNow.ToString('o')
  ProcessSession=$processSession
  ProcessSessionState=[ReadOnlySessionStateProbe]::Query($processSession)
  ConsoleSession=$consoleSession
  ConsoleSessionState=if($consoleSession -eq [uint32]::MaxValue){'Unknown; no active console session'}else{[ReadOnlySessionStateProbe]::Query([int]$consoleSession)}
 }
}
# Lock state is a prerequisite only; it does not establish user presence or consent.
$preflightPassed=$consoleSession -eq $processSession -and @($samples | Where-Object {
 $_.ProcessSessionState -notmatch '^Unlocked; SessionFlags=1; ConnectionState=0;' -or
 $_.ConsoleSessionState -notmatch '^Unlocked; SessionFlags=1; ConnectionState=0;'
}).Count -eq 0
[pscustomobject]@{
 UnlockedPreflightPassed=[bool]$preflightPassed
 Samples=$samples
 QueryMilliseconds=[Math]::Round($probeTimer.Elapsed.TotalMilliseconds,2)
 DesktopCaptureUsed=$false
 InputSent=$false
 SettingsChanged=$false
}|ConvertTo-Json -Depth 5
if($RequireUnlocked -and -not $preflightPassed){exit 2}
