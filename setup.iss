#define MyAppName "Sistema para Clínicas Flow"
#define MyAppVersion "1.0.0"
#define MyPublisher "Flow"
#define MyExeName "Sistema Para Clinicas Flow.exe"

[Setup]
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyPublisher}
DefaultDirName={localappdata}\SistemaClinicaFlow
DefaultGroupName=Sistema Clinica Flow
OutputDir=output
OutputBaseFilename=Setup_Sistema_Clinica_Flow
Compression=lzma
SolidCompression=yes
DisableProgramGroupPage=yes
WizardStyle=modern
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
UninstallDisplayIcon={app}\flow.ico
SetupIconFile=installer_resources\flow.ico

[Tasks]
Name: "desktopicon"; Description: "Criar ícone na área de trabalho"; GroupDescription: "Atalhos:"
Name: "startup"; Description: "Iniciar com o Windows"; GroupDescription: "Inicialização:"; Flags: unchecked

[Files]
; App
Source: "dist\Sistema Para Clinicas Flow\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "installer_resources\flow.ico"; DestDir: "{app}"; Flags: ignoreversion

; MariaDB + scripts (embutidos no instalador e extraídos em {tmp})
Source: "installer_resources\mariadb.msi"; DestDir: "{tmp}"; Flags: deleteafterinstall
Source: "installer_resources\init_clinica.sql"; DestDir: "{tmp}"; Flags: deleteafterinstall
Source: "installer_resources\configure_mariadb.ps1"; DestDir: "{tmp}"; Flags: deleteafterinstall

[Icons]
Name: "{group}\Sistema Clinica Flow"; Filename: "{app}\{#MyExeName}"; IconFilename: "{app}\flow.ico"
Name: "{commondesktop}\Sistema Clinica Flow"; Filename: "{app}\{#MyExeName}"; Tasks: desktopicon; IconFilename: "{app}\flow.ico"

[Run]
; 1) Instala MariaDB silencioso (se o serviço ainda não existir)
Filename: "msiexec.exe"; \
  Parameters: "/i ""{tmp}\mariadb.msi"" SERVICENAME=MariaDB PORT=3306 PASSWORD=""{code:GetRootPass}"" UTF8=true /qn /norestart /l*v ""{tmp}\mariadb_install.log"""; \
  StatusMsg: "Instalando banco de dados (MariaDB)..."; \
  Flags: runhidden waituntilterminated; \
  Check: not DbServiceExists

; 2) Configura banco (cria DB/usuário), aplica SQL e cria .env
Filename: "powershell.exe"; \
  Parameters: "-ExecutionPolicy Bypass -NoProfile -File ""{tmp}\configure_mariadb.ps1"" -RootPass ""{code:GetRootPass}"" -AppDbPass ""{code:GetAppDbPass}"" -SqlFile ""{tmp}\init_clinica.sql"" -EnvOutPath ""{app}\.env"" -Port 3306 -ServiceName MariaDB"; \
  StatusMsg: "Configurando banco de dados..."; \
  Flags: runhidden waituntilterminated

; 3) Abre o sistema
Filename: "{app}\{#MyExeName}"; \
  Description: "Abrir o sistema agora"; \
  Flags: nowait postinstall skipifsilent

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; \
  ValueType: string; ValueName: "SistemaClinicaFlow"; \
  ValueData: """{app}\{#MyExeName}"""; Tasks: startup

[Code]

var
  RootPass: string;
  AppDbPass: string;

function RandomPassword(Len: Integer): string;
var
  i: Integer;
  Chars: string;
begin
  Chars := 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$';
  Result := '';
  for i := 1 to Len do
    Result := Result + Copy(Chars, Random(Length(Chars)) + 1, 1);
end;

procedure InitializeWizard();
begin
  RootPass := RandomPassword(24);
  AppDbPass := RandomPassword(24);
end;

function GetRootPass(Param: string): string;
begin
  Result := RootPass;
end;

function GetAppDbPass(Param: string): string;
begin
  Result := AppDbPass;
end;

function DbServiceExists(): Boolean;
var
  ResultCode: Integer;
begin
  Result := Exec('sc.exe', 'query "MariaDB"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
end;