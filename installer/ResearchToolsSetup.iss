#define AppName "ResearchTools Setup"
#define AppVersion "1.6.1"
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
Source: "Install-ResearchTools.ps1"; DestDir: "{tmp}"; Flags: dontcopy
Source: "ResearchTools-DuckAI-Provider.vbs"; DestDir: "{tmp}"; Flags: dontcopy
Source: "Word-AI-Assistant.xml"; DestDir: "{tmp}"; Flags: dontcopy
Source: "..\chatgpt-cloud-connector\extension\*"; DestDir: "{localappdata}\ResearchTools\ChatGPTConnector\extension"; Flags: ignoreversion overwritereadonly recursesubdirs createallsubdirs
[Code]
procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
  PowerShellPath: String;
  Parameters: String;
  OutputLog: String;
  ConnectorManifest: AnsiString;
begin
  if CurStep = ssPostInstall then
  begin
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
    WizardForm.StatusLabel.Caption := 'Installing Word add-in, preserving DuckAI...';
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
    if not LoadStringFromFile(ExpandConstant('{localappdata}\ResearchTools\ChatGPTConnector\extension\manifest.json'), ConnectorManifest) then
      RaiseException('Cannot read installed Chrome connector manifest.');
    if Pos('"version": "0.4.19"', ConnectorManifest) = 0 then
      RaiseException('Chrome connector update verification failed: expected 0.4.19.');
    MsgBox('Chrome connector 0.4.19 files updated at:' + #13#10 + ExpandConstant('{localappdata}\ResearchTools\ChatGPTConnector\extension') + #13#10 + 'Open chrome://extensions. Load unpacked from this folder once, or reload the existing extension from this folder. Refresh ChatGPT tabs.', mbInformation, MB_OK);
  end;
end;
