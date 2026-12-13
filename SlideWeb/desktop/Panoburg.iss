#define ClassId "{{BEE86CB0-672C-42C5-A45C-3F6CE58FD430}"
#define Cls "Software\Classes\CLSID\" + ClassId
#define Managed Cls + "\InprocServer32"
#define Prog "Software\Classes\Panoburg.PowerPoint"
#define Office "Software\Microsoft\Office\PowerPoint\Addins\Panoburg.PowerPoint"
#define Assembly "Panoburg, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
[Setup]
AppId={{99A62EA3-E913-41A9-A33C-EB3E707EBE00}
AppName=SlideWeb
AppVersion=1.1.0
VersionInfoVersion=1.1.0.0
AppPublisher=SlideWeb
DefaultDirName={localappdata}\Programs\SlideWeb
UsePreviousAppDir=yes
UsePreviousTasks=no
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
WizardStyle=modern
OutputBaseFilename=SlideWeb-Setup
Compression=lzma2
SolidCompression=yes
SetupLogging=yes
CloseApplications=no
RestartApplications=no
MinVersion=10.0
InfoBeforeFile=Before.txt
[Languages]
Name: "turkish"; MessagesFile: "compiler:Languages\Turkish.isl"
[Tasks]
Name: "closeppt"; Description: "PowerPoint'i zorla kapat (kaydedilmemiş değişiklikler kaybolur)"; GroupDescription: "PowerPoint açıksa"; Flags: unchecked dontinheritcheck
[Files]
Source: "PowerPointSession.ps1"; Flags: dontcopy
Source: "{#Stage}\Panoburg.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\*.pptx"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\*.xml"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\app.js"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\styles.css"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\index.html"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Stage}\certificate.ps1"; DestDir: "{app}"; Flags: ignoreversion; AfterInstall: PrepareCertificate
Source: "{#Stage}\assets\*"; DestDir: "{app}\assets"; Flags: ignoreversion recursesubdirs
[Registry]
Root: HKCU; Subkey: "{#Prog}"; ValueType: string; ValueData: "SlideWeb"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#Prog}\CLSID"; ValueType: string; ValueData: "{#ClassId}"
Root: HKCU; Subkey: "{#Cls}"; ValueType: string; ValueData: "Panoburg.Addin"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#Cls}\ProgID"; ValueType: string; ValueData: "Panoburg.PowerPoint"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueData: "mscoree.dll"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueName: "Class"; ValueData: "Panoburg.Addin"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueName: "Assembly"; ValueData: "{#Assembly}"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"
Root: HKCU; Subkey: "{#Managed}"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:DllUrl}"
Root: HKCU; Subkey: "{#Office}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "SlideWeb"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#Office}"; ValueType: string; ValueName: "Description"; ValueData: "360° fotoğraf, Google Maps, web ve HTML slaytları"
Root: HKCU; Subkey: "{#Office}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\WEF\Developer"; ValueType: string; ValueName: "8d6b780b-d648-460e-acc2-cdd0d3bb60fa"; ValueData: "{app}\manifest.xml"; Flags: uninsdeletevalue
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\WEF\Developer"; ValueType: string; ValueName: "a4f9d8c2-7e31-4b5a-9c12-8f6e5d4c3b2a"; ValueData: "{app}\legacy-manifest.xml"; Flags: createvalueifdoesntexist
[UninstallDelete]
Type: files; Name: "{app}\thumbprint.txt"
Type: files; Name: "{app}\setup-error.log"
[Code]
function DllUrl(Param: String): String;
begin
  { The .NET COM loader expects literal spaces in the file URI. }
  Result := ExpandConstant('file:///{app}\Panoburg.dll');
  StringChangeEx(Result, '\', '/', True);
end;

function IsPowerPointOpen(): Boolean;
begin
  Result := FindWindowByClassName('PPTFrameClass') <> 0;
end;

function PowerPointStatus(ForceClose: Boolean): Integer;
var
  Args: String;
  ExitCode: Integer;
begin
  Result := 20;
  if not FileExists(ExpandConstant('{tmp}\PowerPointSession.ps1')) then
    ExtractTemporaryFile('PowerPointSession.ps1');
  Args := ExpandConstant('-NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File "{tmp}\PowerPointSession.ps1"');
  if ForceClose then Args := Args + ' -ForceClose';
  if Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'),
          Args, '', SW_HIDE, ewWaitUntilTerminated, ExitCode) then
    Result := ExitCode;
  Log(Format('PowerPoint check: %d', [Result]));
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  OfficePlatform: String;
  Status: Integer;
begin
  Result := '';
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform', OfficePlatform) and
     (Lowercase(OfficePlatform) = 'x86') then
  begin
    Result := 'Bu sürüm 64 bit PowerPoint gerektirir. 32 bit Office algılandı.';
    Exit;
  end;
  Status := PowerPointStatus(False);
  if Status = 0 then Exit;
  if Status <> 10 then begin
    Result := 'PowerPoint durumu doğrulanamadı. Windows PowerShell erişimini kontrol edip yeniden deneyin.';
    Exit;
  end;
  Result := 'Sunumlarınızı kaydedip PowerPoint’i kapatın ve yeniden deneyin.';
  if WizardSilent or not WizardIsTaskSelected('closeppt') then Exit;
  if MsgBox('Bu Windows oturumundaki tüm PowerPoint pencereleri zorla kapatılacak.' + #13#10 +
            'Kaydedilmemiş değişiklikler kaybolacak. Devam edilsin mi?',
            mbConfirmation, MB_YESNO or MB_DEFBUTTON2) <> IDYES then Exit;
  if PowerPointStatus(True) = 0 then Result := ''
  else Result := 'PowerPoint tamamen kapatılamadı. Uygulamayı kapatıp yeniden deneyin.';
end;

function Certificate(Options: String): Boolean;
var
  ExitCode: Integer;
begin
  Result := Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'),
    ExpandConstant('-NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File "{app}\certificate.ps1" ') + Options,
    '', SW_HIDE, ewWaitUntilTerminated, ExitCode) and (ExitCode=0);
end;

procedure PrepareCertificate();
begin
  if not Certificate('') then
    RaiseException('SlideWeb yerel HTTPS sertifikası oluşturulamadı. Windows sertifika onayını ve kurum ilkelerini kontrol edin.');
end;

function InitializeUninstall(): Boolean;
begin
  Result := not IsPowerPointOpen();
  if not Result then MsgBox('Kaldırmadan önce PowerPoint pencerelerini kapatın.', mbError, MB_OK);
end;

procedure CurUninstallStepChanged(Step: TUninstallStep);
const
  DevKey = 'Software\Microsoft\Office\16.0\WEF\Developer';
  LegacyId = 'a4f9d8c2-7e31-4b5a-9c12-8f6e5d4c3b2a';
var
  LegacyPath: String;
begin
  if Step=usUninstall then begin
    if RegQueryStringValue(HKCU, DevKey, LegacyId, LegacyPath) and
       (LegacyPath = ExpandConstant('{app}\legacy-manifest.xml')) then
      RegDeleteValue(HKCU, DevKey, LegacyId);
    if not Certificate('-Uninstall') then
      MsgBox('SlideWeb sertifikası kaldırılamadı. Kullanıcı sertifikalarınızı kontrol edin.', mbError, MB_OK);
  end;
end;
[Messages]
FinishedLabel=SlideWeb kuruldu. PowerPoint’i açın ve SlideWeb sekmesinden bir içerik türü seçin. Eklenen slaytta bağlantıyı veya dosyayı seçtikten sonra sunumunuzu kaydedin.
