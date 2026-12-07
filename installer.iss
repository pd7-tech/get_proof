; Instalador do Extrator de Comprovantes PDF (Inno Setup 6).
;
; Instala só para o usuário atual, em %LOCALAPPDATA%\Programs: não pede senha
; de administrador. Empacota a pasta gerada por build_windows.spec.
;
; Gerar:  iscc /DAppVersion=1.1.0 installer.iss
; (o CI passa a versão lida de extrator/config.py)

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

#define AppName "PD7Lab Extrator de Comprovantes"
#define AppExe "PD7Lab_ExtractorPDF.exe"
#define PastaBuild "dist\PD7Lab_ExtractorPDF"

[Setup]
; AppId identifica o programa entre versões: não altere, ou as atualizações
; serão instaladas como um programa diferente.
AppId={{9D0C350B-18C8-4E01-B7C0-96379967389E}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=PD7Lab
VersionInfoVersion={#AppVersion}
VersionInfoCompany=PD7Lab
VersionInfoDescription=Instalador do {#AppName}
; Instalação por usuário, sem administrador. Com PrivilegesRequired=lowest,
; {autopf} aponta para %LOCALAPPDATA%\Programs.
PrivilegesRequired=lowest
DefaultDirName={autopf}\PD7Lab Extrator
DisableProgramGroupPage=yes
DisableDirPage=auto
DisableWelcomePage=no
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=dist
OutputBaseFilename=PD7Lab_Extrator_Instalador_{#AppVersion}
SetupIconFile=pd7-escudo.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
; Fecha o programa, se estiver aberto, antes de atualizar.
CloseApplications=force
RestartApplications=no

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[InstallDelete]
; Ao atualizar, remove as bibliotecas da versão anterior para não misturar arquivos.
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "{#PastaBuild}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#StringChange(AppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

; O histórico, o cache e as preferências ficam em %APPDATA%\PD7Lab\ExtratorPDF
; e são mantidos ao desinstalar (uma reinstalação continua de onde parou).
