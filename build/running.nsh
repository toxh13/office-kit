; running.nsh — 설치·제거 전에 Office Kit가 도는지 찾고 끝내는 매크로 (installer.nsh의 customCheckAppRunning이 읽는다)
; electron-builder 것(allowOnlyOneInstallerInstance.nsh)을 대신한다. 그대로 쓰면 프로세스가 딱 하나일 때를 놓친다:
; PowerShell 5.1은 CimInstance 하나에 .Count를 주지 않는다. AI 도구가 띄운 MCP 서버만 도는 경우가 여기에 해당하고,
; 그러면 Office Kit.exe만 옛 파일로 남은 채 설치가 "성공"한다.
; 폴더는 환경 변수로 넘긴다: 경로에 작은따옴표가 있어도 되고, 끝의 \로 이름이 비슷한 옆 폴더와 구분한다.
; $$는 NSIS에서 $ 한 글자다. $pid는 설치 프로그램 자신이라 뺀다.

!ifmacrodef FIND_PROCESS
  !macroundef FIND_PROCESS
!endif
!ifmacrodef KILL_PROCESS
  !macroundef KILL_PROCESS
!endif

!define /ifndef OK_RUNNING "@(Get-CimInstance -ClassName Win32_Process | ? {$$_.Path -and $$_.ProcessId -ne $pid -and $$_.Path.StartsWith($$env:OFFICEKIT_INSTDIR, 'OrdinalIgnoreCase')})"

!macro FIND_PROCESS _FILE _RETURN
  ${if} $IsPowerShellAvailable == 0
    System::Call 'kernel32::SetEnvironmentVariable(t "OFFICEKIT_INSTDIR", t "$INSTDIR\")'
    nsExec::Exec `"$PowerShellPath" -NoProfile -C "if (${OK_RUNNING}.Count -gt 0) { exit 0 } else { exit 1 }"`
  ${else}
    nsExec::Exec `"$CmdPath" /C tasklist /FI "USERNAME eq %USERNAME%" /FI "IMAGENAME eq ${_FILE}" /FO CSV /NH | "$SYSDIR\findstr.exe" /B /I /C:"\"${_FILE}\""`
  ${endIf}
  Pop ${_RETURN}
!macroend

!macro KILL_PROCESS _FILE _FORCE
  Push $0
  ${if} $IsPowerShellAvailable == 0
    System::Call 'kernel32::SetEnvironmentVariable(t "OFFICEKIT_INSTDIR", t "$INSTDIR\")'
    nsExec::Exec `"$PowerShellPath" -NoProfile -C "${OK_RUNNING} | % { Stop-Process -Id $$_.ProcessId -Force }"`
  ${else}
    StrCpy $0 ""
    ${if} ${_FORCE} == 1
      StrCpy $0 "/F"
    ${endIf}
    nsExec::Exec `"$CmdPath" /C taskkill $0 /IM "${_FILE}" /FI "PID ne $pid" /FI "USERNAME eq %USERNAME%"`
  ${endIf}
  Pop $0
  Pop $0
!macroend
