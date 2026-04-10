; ══════════════════════════════════════════════
;  PDF Toolkit - Script Inno Setup (Windows)
;  Crée un installeur .exe professionnel
; ══════════════════════════════════════════════
;
; Prérequis : Inno Setup 6+ (gratuit)
; https://jrsoftware.org/isdl.php

[Setup]
AppName=PDF Toolkit
AppVersion=1.0.0
AppPublisher=PDF Toolkit
DefaultDirName={autopf}\PDF Toolkit
DefaultGroupName=PDF Toolkit
UninstallDisplayIcon={app}\PDF Toolkit.exe
OutputDir=Output
OutputBaseFilename=PDF_Toolkit_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
SetupIconFile=icon.ico
ArchitecturesInstallIn64BitMode=x64compatible

[Files]
Source: "dist\PDF_Toolkit.exe"; DestDir: "{app}"; DestName: "PDF_Toolkit.exe"; Flags: ignoreversion

[Icons]
Name: "{group}\PDF Toolkit"; Filename: "{app}\PDF_Toolkit.exe"
Name: "{commondesktop}\PDF Toolkit"; Filename: "{app}\PDF_Toolkit.exe"
Name: "{group}\Désinstaller PDF Toolkit"; Filename: "{uninstallexe}"

[Run]
Filename: "{app}\PDF_Toolkit.exe"; Description: "Lancer PDF Toolkit"; Flags: nowait postinstall skipifsilent

[Registry]
; Association .pdf avec "Ouvrir avec PDF Toolkit" dans le menu contextuel
Root: HKCR; Subkey: "SystemFileAssociations\.pdf\shell\PDFToolkit"; ValueType: string; ValueName: ""; ValueData: "Ouvrir avec PDF Toolkit"; Flags: uninsdeletekey
Root: HKCR; Subkey: "SystemFileAssociations\.pdf\shell\PDFToolkit"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\PDF_Toolkit.exe"",0"
Root: HKCR; Subkey: "SystemFileAssociations\.pdf\shell\PDFToolkit\command"; ValueType: string; ValueName: ""; ValueData: """{app}\PDF_Toolkit.exe"" ""%1"""
