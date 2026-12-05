; سكربت Inno Setup لإنشاء ملف تثبيت BatchPrinter_Setup.exe
; ضع هذا الملف بجانب مجلد dist (الناتج من build.bat)

[Setup]
SetupIconFile=app_icon.ico
UninstallDisplayIcon={app}\\BatchPrinter.exe
AppName=الطباعة الجماعية
AppVersion=1.0
DefaultDirName={autopf}\BatchPrinter
DefaultGroupName=الطباعة الجماعية
OutputDir=output
OutputBaseFilename=BatchPrinter_Setup
Compression=lzma
SolidCompression=yes
UninstallDisplayIcon={app}\BatchPrinter.exe
ArchitecturesInstallIn64BitMode=x64compatible

[Tasks]
Name: "desktopicon"; Description: "إنشاء اختصار على سطح المكتب"; Flags: unchecked

[Files]
Source: "dist\BatchPrinter.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\SumatraPDF.exe"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\الطباعة الجماعية"; Filename: "{app}\BatchPrinter.exe"
Name: "{autodesktop}\الطباعة الجماعية"; Filename: "{app}\BatchPrinter.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\BatchPrinter.exe"; Description: "تشغيل البرنامج الآن"; Flags: nowait postinstall skipifsilent
