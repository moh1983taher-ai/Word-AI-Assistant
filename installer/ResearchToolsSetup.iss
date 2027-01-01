#define AppName "ResearchTools Setup"
#define AppVersion "1.4.0"
[Setup]
AppId={{6F31C2B4-8D31-4C81-97A9-4B9E7932C8C1}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=ResearchTools
DefaultDirName={localappdata}\ResearchTools\Setup
DisableDirPage=yes
DisableProgramGroupPage=yes
CreateAppDir=no
Uninstallable=no
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64
OutputDir=..\dist
OutputBaseFilename=ResearchTools-Setup
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
SetupLogging=yes
CloseApplications=no
UsePreviousAppDir=no
[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
[Files]
Source: "ResearchToolsReader.exe"; DestDir: "{tmp}"; Flags: dontcopy
Source: "Install-ResearchTools.ps1"; DestDir: "{tmp}"; Flags: dontcopy
Source: "ResearchTools-DuckAI-Provider.vbs"; DestDir: "{tmp}"; Flags: dontcopy
Source: "Word-AI-Assistant.xml"; DestDir: "{tmp}"; Flags: dontcopy
[Code]
procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
  PowerShellPath: String;
  Parameters: String;
  OutputLog: String;
begin
  if CurStep = ssPostInstall then
  begin
    ExtractTemporaryFile('ResearchToolsReader.exe');
    ExtractTemporaryFile('Install-ResearchTools.ps1');
    ExtractTemporaryFile('ResearchTools-DuckAI-Provider.vbs');
    ExtractTemporaryFile('Word-AI-Assistant.xml');
    PowerShellPath := ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe');
    OutputLog := ExpandConstant('{localappdata}\ResearchTools\Logs\ResearchTools-PowerShell.log');
    ForceDirectories(ExtractFileDir(OutputLog));
    Parameters := '-NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass' +
      ' -Command "& { & ''' + ExpandConstant('{tmp}\Install-ResearchTools.ps1') + '''' +
      ' -ProviderLauncherFile ''' + ExpandConstant('{tmp}\ResearchTools-DuckAI-Provider.vbs') + '''' +
      ' -ManifestFile ''' + ExpandConstant('{tmp}\Word-AI-Assistant.xml') + '''' +
      ' } *> ''' + OutputLog + '''; exit $LASTEXITCODE"';
    WizardForm.StatusLabel.Caption := 'Installing Word add-in, preserving DuckAI and installing the library reader...';
    WizardForm.Refresh;
    if not Exec(PowerShellPath, Parameters, '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    begin
      MsgBox('The ResearchTools configuration process could not be started.', mbError, MB_OK);
      RaiseException('ResearchTools configuration process failed to start.');
    end;
    if ResultCode <> 0 then
    begin
      MsgBox('Setup did not complete. Review the installation log at:' + #13#10 +
        OutputLog + #13#10 + 'Exit code: ' + IntToStr(ResultCode),
        mbError, MB_OK);
      RaiseException('ResearchTools setup failed with exit code ' + IntToStr(ResultCode) + '.');
    end;
  end;
end;
