; מתקין לכל משתמש, בלי הרשאות מנהל. רושם COM add-in ל-Word (64 ביט) ב-HKCU.
#define AppName "Booklet Print for Word"
#define ClsId   "{{6E5B0C1A-4B7D-4C55-9D3A-2F0B6D8A1E47}"
#define ProgId  "BookletPrint.Connect"
#ifndef SourceDir
  #define SourceDir "..\dist\app"
#endif
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{B1D0C6E2-7A47-4E0B-9C57-5B1F2C8D3A90}
AppName={#AppName}
AppVersion={#AppVersion}
DefaultDirName={localappdata}\BookletPrint
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableProgramGroupPage=yes
DisableDirPage=yes
OutputDir=..\dist
OutputBaseFilename=BookletPrint-Setup
Compression=lzma2
SolidCompression=yes
CloseApplications=no

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Registry]
; ה-CLSID נרשם בשתי התצוגות: Word 32 ביט קורא את Wow6432Node, Word 64 ביט את התצוגה הרגילה
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}"; ValueType: string; ValueData: "{#ProgId}"; Flags: uninsdeletekey 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\ProgId"; ValueType: string; ValueData: "{#ProgId}"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\Implemented Categories\{{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"; ValueType: none; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueData: "mscoree.dll"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "BookletAddin.Connect"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "BookletAddin, Version={#AppVersion}.0, Culture=neutral, PublicKeyToken=null"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "Class"; ValueData: "BookletAddin.Connect"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "Assembly"; ValueData: "BookletAddin, Version={#AppVersion}.0, Culture=neutral, PublicKeyToken=null"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"; Flags: 64bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}"; ValueType: string; ValueData: "{#ProgId}"; Flags: uninsdeletekey 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\ProgId"; ValueType: string; ValueData: "{#ProgId}"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\Implemented Categories\{{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"; ValueType: none; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueData: "mscoree.dll"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "BookletAddin.Connect"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "BookletAddin, Version={#AppVersion}.0, Culture=neutral, PublicKeyToken=null"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "Class"; ValueData: "BookletAddin.Connect"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "Assembly"; ValueData: "BookletAddin, Version={#AppVersion}.0, Culture=neutral, PublicKeyToken=null"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"; Flags: 32bit
Root: HKCU; Subkey: "Software\Classes\CLSID\{#ClsId}\InprocServer32\{#AppVersion}.0"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"; Flags: 32bit
; ProgId ורישום התוסף ב-Word
Root: HKCU; Subkey: "Software\Classes\{#ProgId}"; ValueType: string; ValueData: "{#ProgId}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\{#ProgId}\CLSID"; ValueType: string; ValueData: "{#ClsId}"
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#ProgId}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Booklet Print"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#ProgId}"; ValueType: string; ValueName: "Description"; ValueData: "Print as a right-to-left booklet from the File menu"
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#ProgId}"; ValueType: dword;  ValueName: "LoadBehavior"; ValueData: "3"
Root: HKCU; Subkey: "Software\BookletPrint"; Flags: uninsdeletekey

[Code]
function CodeBase(Param: String): String;
begin
  Result := 'file:///' + ExpandConstant('{app}') + '\BookletAddin.dll';
  StringChangeEx(Result, '\', '/', True);
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if FindWindowByClassName('OpusApp') <> 0 then
    MsgBox('Word is open. Please close Word and run the setup again.', mbInformation, MB_OK);
  if FindWindowByClassName('OpusApp') <> 0 then Result := False;
end;
