; Instalator „Office by Paker” – NSIS 3, kodowanie UTF-8
Unicode true
ManifestDPIAware true
!define APPNAME "Office by Paker"
!define EXE "Office by Paker.exe"
!ifndef VERSION
  !define VERSION "0.1.0"
!endif
!ifndef SRCDIR
  !define SRCDIR "dist\win-unpacked"
!endif
!define UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\PakerOffice"

Name "${APPNAME}"
!ifdef LEGACY ; 32 bity, Windows 7 i nowsze
OutFile "Office-Windows7.exe"
InstallDir "$PROGRAMFILES32\Office by Paker"
!else
OutFile "Office-Setup-${VERSION}.exe"
InstallDir "$PROGRAMFILES64\Office by Paker"
!endif
InstallDirRegKey HKLM "${UNINSTKEY}" "InstallLocation"
RequestExecutionLevel admin
SetCompressor /SOLID lzma
SetCompressorDictSize 64
BrandingText "${APPNAME} ${VERSION}"
VIProductVersion "${VERSION}.0"
VIAddVersionKey "ProductName" "${APPNAME}"
VIAddVersionKey "FileDescription" "Instalator ${APPNAME}"
VIAddVersionKey "FileVersion" "${VERSION}"
VIAddVersionKey "ProductVersion" "${VERSION}"
VIAddVersionKey "LegalCopyright" "Copyright © 2026 PakerSoft (pakersoft.com) – licencja MIT"
VIAddVersionKey "CompanyName" "Paker"

!include "MUI2.nsh"
!include "x64.nsh"
!include "FileFunc.nsh"
!include "LogicLib.nsh"
!include "wznowienie.nsh"
!ifdef LEGACY
  !include "WinVer.nsh"
!endif
!include "nsDialogs.nsh"
!include "skroty.nsh"

!define MUI_ICON "icon.ico"
!define MUI_UNICON "icon.ico"
!define MUI_WELCOMEFINISHPAGE_BITMAP "welcome.bmp"
!define MUI_UNWELCOMEFINISHPAGE_BITMAP "welcome.bmp"
!define MUI_HEADERIMAGE
!define MUI_HEADERIMAGE_RIGHT
!define MUI_HEADERIMAGE_BITMAP "header.bmp"
!define MUI_ABORTWARNING
!define MUI_LANGDLL_REGISTRY_ROOT "HKLM"
!define MUI_LANGDLL_REGISTRY_KEY "Software\Paker\Office"
!define MUI_LANGDLL_REGISTRY_VALUENAME "InstallerLanguage"

!define MUI_WELCOMEPAGE_TITLE "$(T_WELCOME)"
!ifdef LEGACY
  !define MUI_WELCOMEPAGE_TEXT "$(T_WELCOME_TEXT)$\r$\n$\r$\n$(T_WIN7)"
!else
  !define MUI_WELCOMEPAGE_TEXT "$(T_WELCOME_TEXT)"
!endif

!define MUI_PAGE_CUSTOMFUNCTION_SHOW WelcomeAnimShow
!define MUI_PAGE_CUSTOMFUNCTION_LEAVE WelcomeAnimLeave
!insertmacro MUI_PAGE_WELCOME
Page custom LangPageShow LangPageLeave

; ───── animowany ekran powitalny (4 klatki, kolejność tam i z powrotem) ─────
Var AnimIdx
Var AnimImg
Function WelcomeAnimShow
  InitPluginsDir
  File "/oname=$PLUGINSDIR\wa1.bmp" "welcome-1.bmp"
  File "/oname=$PLUGINSDIR\wa2.bmp" "welcome-2.bmp"
  File "/oname=$PLUGINSDIR\wa3.bmp" "welcome-3.bmp"
  File "/oname=$PLUGINSDIR\wa4.bmp" "welcome-4.bmp"
  StrCpy $AnimIdx 0
  StrCpy $AnimImg ""
  ${NSD_CreateTimer} WelcomeAnimTick 200
FunctionEnd
Function WelcomeAnimTick
  Push $0
  IntOp $AnimIdx $AnimIdx + 1
  ${If} $AnimIdx >= 6
    StrCpy $AnimIdx 0
  ${EndIf}
  ${If} $AnimIdx > 3
    IntOp $0 7 - $AnimIdx
  ${Else}
    IntOp $0 $AnimIdx + 1
  ${EndIf}
  ${If} $AnimImg != ""
    ${NSD_FreeImage} $AnimImg
  ${EndIf}
  ${NSD_SetStretchedImage} $mui.WelcomePage.Image "$PLUGINSDIR\wa$0.bmp" $AnimImg
  Pop $0
FunctionEnd
Function WelcomeAnimLeave
  ${NSD_KillTimer} WelcomeAnimTick
FunctionEnd

!insertmacro MUI_PAGE_LICENSE "license.txt"
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES

!define MUI_FINISHPAGE_TITLE "$(T_FINISH)"
!define MUI_FINISHPAGE_TEXT "$(T_FINISH_TEXT)"
!define MUI_FINISHPAGE_RUN ""
!define MUI_FINISHPAGE_RUN_TEXT "$(T_RUN)"
!define MUI_FINISHPAGE_RUN_FUNCTION RunAsUser
!define MUI_PAGE_CUSTOMFUNCTION_SHOW FinishImgShow
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "English"
!insertmacro MUI_LANGUAGE "Polish"
!insertmacro MUI_LANGUAGE "German"
!insertmacro MUI_LANGUAGE "French"
!insertmacro MUI_LANGUAGE "Spanish"
!insertmacro MUI_LANGUAGE "Italian"
!insertmacro MUI_LANGUAGE "PortugueseBR"
!insertmacro MUI_LANGUAGE "Dutch"
!insertmacro MUI_LANGUAGE "Czech"
!insertmacro MUI_LANGUAGE "Slovak"
!insertmacro MUI_LANGUAGE "Ukrainian"
!insertmacro MUI_LANGUAGE "Russian"
!insertmacro MUI_LANGUAGE "Turkish"
!insertmacro MUI_LANGUAGE "SimpChinese"
!include "langpage.nsh"
!ifdef LEGACY
  !include "win7.nsh"
!endif
!insertmacro MUI_RESERVEFILE_LANGDLL

LangString T_WELCOME ${LANG_POLISH} "Office by Paker"
LangString T_WELCOME ${LANG_ENGLISH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_POLISH} "Darmowy pakiet biurowy z rodziny programów Paker – bez konta.$\r$\n$\r$\nDokumenty, Tabele i Prezentacje: otwiera i zapisuje DOCX, XLSX, PPTX oraz ODT, ODS, ODP.$\r$\n$\r$\nKliknij Dalej, aby kontynuować."
LangString T_WELCOME_TEXT ${LANG_ENGLISH} "A free office suite from the Paker family of programs – no account needed.$\r$\n$\r$\nDocuments, Spreadsheets and Presentations: opens and saves DOCX, XLSX, PPTX and ODT, ODS, ODP.$\r$\n$\r$\nClick Next to continue."
LangString T_FINISH ${LANG_POLISH} "Gotowe"
LangString T_FINISH ${LANG_ENGLISH} "Done"
LangString T_FINISH_TEXT ${LANG_POLISH} "Office by Paker jest zainstalowany.$\r$\n$\r$\nProgram niczego nie wysyła z Twojego komputera – pliki są przetwarzane lokalnie."
LangString T_FINISH_TEXT ${LANG_ENGLISH} "Office by Paker is installed.$\r$\n$\r$\nThe program sends nothing from your computer – files are processed locally."
LangString T_RUN ${LANG_POLISH} "Uruchom Office by Paker"
LangString T_RUN ${LANG_ENGLISH} "Run Office by Paker"
LangString M_X64 ${LANG_POLISH} "Ten program wymaga 64-bitowego Windows 10 lub 11."
LangString M_X64 ${LANG_ENGLISH} "This program requires 64-bit Windows 10 or 11."
LangString M_SHORTCUT ${LANG_POLISH} "Dokumenty, tabele i prezentacje"
LangString M_SHORTCUT ${LANG_ENGLISH} "Documents, spreadsheets and presentations"
LangString T_WELCOME ${LANG_GERMAN} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_GERMAN} "Office-Paket: Dokumente, Tabellen und Präsentationen. Öffnet und speichert DOCX, XLSX, PPTX sowie ODT, ODS, ODP – PDF-Export, passwortgeschützte Dateien, optionaler KI-Assistent mit eigenem Schlüssel – kostenlos, Dateien werden lokal verarbeitet.$\r$\n$\r$\nKlicken Sie auf Weiter."
LangString T_FINISH ${LANG_GERMAN} "Fertig"
LangString T_FINISH_TEXT ${LANG_GERMAN} "Office by Paker wurde installiert.$\r$\n$\r$\nDas Programm sendet nichts von Ihrem Computer. Dateien werden lokal verarbeitet."
LangString T_RUN ${LANG_GERMAN} "Office by Paker starten"
LangString M_X64 ${LANG_GERMAN} "Dieses Programm benötigt Windows 10 oder 11 (64 Bit)."
LangString M_SHORTCUT ${LANG_GERMAN} "Schreibt, rechnet und präsentiert"
LangString T_WELCOME ${LANG_FRENCH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_FRENCH} "Suite bureautique : Documents, Tableurs et Présentations. Ouvre et enregistre DOCX, XLSX, PPTX et ODT, ODS, ODP – export PDF, fichiers protégés par mot de passe, assistant IA facultatif avec votre propre clé – gratuit, fichiers traités localement.$\r$\n$\r$\nCliquez sur Suivant pour continuer."
LangString T_FINISH ${LANG_FRENCH} "Terminé"
LangString T_FINISH_TEXT ${LANG_FRENCH} "Office by Paker est installé.$\r$\n$\r$\nLe programme n’envoie rien depuis votre ordinateur. Les fichiers sont traités localement."
LangString T_RUN ${LANG_FRENCH} "Lancer Office by Paker"
LangString M_X64 ${LANG_FRENCH} "Ce programme nécessite Windows 10 ou 11 en 64 bits."
LangString M_SHORTCUT ${LANG_FRENCH} "Écrit, calcule et présente"
LangString T_WELCOME ${LANG_SPANISH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_SPANISH} "Suite ofimática: Documentos, Hojas de cálculo y Presentaciones. Abre y guarda DOCX, XLSX, PPTX y ODT, ODS, ODP; exporta a PDF, abre archivos con contraseña y tiene un asistente de IA opcional con tu propia clave. Gratis; los archivos se procesan en local.$\r$\n$\r$\nHaz clic en Siguiente para continuar."
LangString T_FINISH ${LANG_SPANISH} "Listo"
LangString T_FINISH_TEXT ${LANG_SPANISH} "Office by Paker está instalado.$\r$\n$\r$\nEl programa no envía nada desde tu equipo. Los archivos se procesan localmente."
LangString T_RUN ${LANG_SPANISH} "Ejecutar Office by Paker"
LangString M_X64 ${LANG_SPANISH} "Este programa requiere Windows 10 u 11 de 64 bits."
LangString M_SHORTCUT ${LANG_SPANISH} "Escribe, calcula y presenta"
LangString T_WELCOME ${LANG_ITALIAN} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_ITALIAN} "Suite per l’ufficio: Documenti, Fogli di calcolo e Presentazioni. Apre e salva DOCX, XLSX, PPTX e ODT, ODS, ODP – esportazione PDF, file protetti da password, assistente IA facoltativo con la tua chiave – gratis, i file sono elaborati in locale.$\r$\n$\r$\nFai clic su Avanti per continuare."
LangString T_FINISH ${LANG_ITALIAN} "Fine"
LangString T_FINISH_TEXT ${LANG_ITALIAN} "Office by Paker è installato.$\r$\n$\r$\nIl programma non invia nulla dal computer. I file vengono elaborati localmente."
LangString T_RUN ${LANG_ITALIAN} "Avvia Office by Paker"
LangString M_X64 ${LANG_ITALIAN} "Questo programma richiede Windows 10 o 11 a 64 bit."
LangString M_SHORTCUT ${LANG_ITALIAN} "Scrive, calcola e presenta"
LangString T_WELCOME ${LANG_PORTUGUESEBR} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_PORTUGUESEBR} "Pacote de escritório: Documentos, Planilhas e Apresentações. Abre e salva DOCX, XLSX, PPTX e ODT, ODS, ODP – exportação para PDF, arquivos com senha, assistente de IA opcional com a sua própria chave – grátis, os arquivos são processados localmente.$\r$\n$\r$\nClique em Avançar para continuar."
LangString T_FINISH ${LANG_PORTUGUESEBR} "Concluído"
LangString T_FINISH_TEXT ${LANG_PORTUGUESEBR} "Office by Paker foi instalado.$\r$\n$\r$\nO programa não envia nada do seu computador. Os arquivos são processados localmente."
LangString T_RUN ${LANG_PORTUGUESEBR} "Executar Office by Paker"
LangString M_X64 ${LANG_PORTUGUESEBR} "Este programa requer Windows 10 ou 11 de 64 bits."
LangString M_SHORTCUT ${LANG_PORTUGUESEBR} "Escreve, calcula e apresenta"
LangString T_WELCOME ${LANG_DUTCH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_DUTCH} "Kantoorpakket: Documenten, Spreadsheets en Presentaties. Opent en bewaart DOCX, XLSX, PPTX en ODT, ODS, ODP – pdf-export, met wachtwoord beveiligde bestanden, optionele AI-assistent met je eigen sleutel – gratis, bestanden worden lokaal verwerkt.$\r$\n$\r$\nKlik op Volgende om door te gaan."
LangString T_FINISH ${LANG_DUTCH} "Klaar"
LangString T_FINISH_TEXT ${LANG_DUTCH} "Office by Paker is geïnstalleerd.$\r$\n$\r$\nHet programma verzendt niets van uw computer. Bestanden worden lokaal verwerkt."
LangString T_RUN ${LANG_DUTCH} "Office by Paker starten"
LangString M_X64 ${LANG_DUTCH} "Dit programma vereist 64-bits Windows 10 of 11."
LangString M_SHORTCUT ${LANG_DUTCH} "Schrijft, rekent en presenteert"
LangString T_WELCOME ${LANG_CZECH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_CZECH} "Kancelářský balík: Dokumenty, Tabulky a Prezentace. Otevírá a ukládá DOCX, XLSX, PPTX i ODT, ODS, ODP – export do PDF, soubory s heslem, volitelný AI asistent s vlastním klíčem – zdarma, soubory se zpracovávají lokálně.$\r$\n$\r$\nPokračujte tlačítkem Další."
LangString T_FINISH ${LANG_CZECH} "Hotovo"
LangString T_FINISH_TEXT ${LANG_CZECH} "Office by Paker je nainstalován.$\r$\n$\r$\nProgram z vašeho počítače nic neodesílá. Soubory se zpracovávají lokálně."
LangString T_RUN ${LANG_CZECH} "Spustit Office by Paker"
LangString M_X64 ${LANG_CZECH} "Tento program vyžaduje 64bitový Windows 10 nebo 11."
LangString M_SHORTCUT ${LANG_CZECH} "Napíše, spočítá a odprezentuje"
LangString T_WELCOME ${LANG_SLOVAK} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_SLOVAK} "Kancelársky balík: Dokumenty, Tabuľky a Prezentácie. Otvára a ukladá DOCX, XLSX, PPTX aj ODT, ODS, ODP – export do PDF, súbory s heslom, voliteľný AI asistent s vlastným kľúčom – zadarmo, súbory sa spracúvajú lokálne.$\r$\n$\r$\nPokračujte tlačidlom Ďalej."
LangString T_FINISH ${LANG_SLOVAK} "Hotovo"
LangString T_FINISH_TEXT ${LANG_SLOVAK} "Office by Paker je nainštalovaný.$\r$\n$\r$\nProgram z vášho počítača nič neodosiela. Súbory sa spracúvajú lokálne."
LangString T_RUN ${LANG_SLOVAK} "Spustiť Office by Paker"
LangString M_X64 ${LANG_SLOVAK} "Tento program vyžaduje 64-bitový Windows 10 alebo 11."
LangString M_SHORTCUT ${LANG_SLOVAK} "Napíše, vypočíta a odprezentuje"
LangString T_WELCOME ${LANG_UKRAINIAN} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_UKRAINIAN} "Офісний пакет: Документи, Таблиці й Презентації. Відкриває та зберігає DOCX, XLSX, PPTX і ODT, ODS, ODP – експорт у PDF, файли з паролем, необов’язковий ШІ-помічник із власним ключем – безкоштовно, файли обробляються локально.$\r$\n$\r$\nНатисніть «Далі», щоб продовжити."
LangString T_FINISH ${LANG_UKRAINIAN} "Готово"
LangString T_FINISH_TEXT ${LANG_UKRAINIAN} "Office by Paker встановлено.$\r$\n$\r$\nПрограма нічого не надсилає з вашого комп’ютера. Файли обробляються локально."
LangString T_RUN ${LANG_UKRAINIAN} "Запустити Office by Paker"
LangString M_X64 ${LANG_UKRAINIAN} "Для програми потрібна 64-бітна Windows 10 або 11."
LangString M_SHORTCUT ${LANG_UKRAINIAN} "Напише, порахує й покаже"
LangString T_WELCOME ${LANG_RUSSIAN} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_RUSSIAN} "Офисный пакет: Документы, Таблицы и Презентации. Открывает и сохраняет DOCX, XLSX, PPTX и ODT, ODS, ODP – экспорт в PDF, файлы с паролем, необязательный ИИ-помощник с собственным ключом – бесплатно, файлы обрабатываются локально.$\r$\n$\r$\nНажмите «Далее», чтобы продолжить."
LangString T_FINISH ${LANG_RUSSIAN} "Готово"
LangString T_FINISH_TEXT ${LANG_RUSSIAN} "Office by Paker установлен.$\r$\n$\r$\nПрограмма ничего не отправляет с вашего компьютера. Файлы обрабатываются локально."
LangString T_RUN ${LANG_RUSSIAN} "Запустить Office by Paker"
LangString M_X64 ${LANG_RUSSIAN} "Для программы нужна 64-разрядная Windows 10 или 11."
LangString M_SHORTCUT ${LANG_RUSSIAN} "Напишет, посчитает и покажет"
LangString T_WELCOME ${LANG_TURKISH} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_TURKISH} "Ofis paketi: Belgeler, Tablolar ve Sunumlar. DOCX, XLSX, PPTX ile ODT, ODS, ODP açar ve kaydeder – PDF’e aktarma, parolalı dosyalar, kendi anahtarınızla isteğe bağlı yapay zekâ asistanı – ücretsiz, dosyalar cihazda işlenir.$\r$\n$\r$\nDevam etmek için İleri’ye tıklayın."
LangString T_FINISH ${LANG_TURKISH} "Bitti"
LangString T_FINISH_TEXT ${LANG_TURKISH} "Office by Paker kuruldu.$\r$\n$\r$\nProgram bilgisayarınızdan hiçbir şey göndermez. Dosyalar yerel olarak işlenir."
LangString T_RUN ${LANG_TURKISH} "Office by Paker uygulamasını çalıştır"
LangString M_X64 ${LANG_TURKISH} "Bu program 64 bit Windows 10 veya 11 gerektirir."
LangString M_SHORTCUT ${LANG_TURKISH} "Yazar, hesaplar ve sunar"
LangString T_WELCOME ${LANG_SIMPCHINESE} "Office by Paker"
LangString T_WELCOME_TEXT ${LANG_SIMPCHINESE} "办公套件:文档、表格和演示。打开并保存 DOCX、XLSX、PPTX 及 ODT、ODS、ODP——导出 PDF、支持加密文件、可选使用自有密钥的 AI 助手——免费,文件在本地处理。$\r$\n$\r$\n点击“下一步”继续。"
LangString T_FINISH ${LANG_SIMPCHINESE} "完成"
LangString T_FINISH_TEXT ${LANG_SIMPCHINESE} "Office by Paker 已安装。$\r$\n$\r$\n本程序不会从您的电脑发送任何内容。文件在本地处理。"
LangString T_RUN ${LANG_SIMPCHINESE} "运行 Office by Paker"
LangString M_X64 ${LANG_SIMPCHINESE} "本程序需要 64 位 Windows 10 或 11。"
LangString M_SHORTCUT ${LANG_SIMPCHINESE} "写作、计算、演示"

; Uruchomienie programu na koncie użytkownika (bez uprawnień administratora) – przez Eksploratora.
Function RunAsUser
  Exec '"$WINDIR\explorer.exe" "$INSTDIR\${EXE}"'
FunctionEnd

Var FinImg
Function FinishImgShow
  InitPluginsDir
  File "/oname=$PLUGINSDIR\fin.bmp" "welcome.bmp"
  ${NSD_SetStretchedImage} $mui.FinishPage.Image "$PLUGINSDIR\fin.bmp" $FinImg
FunctionEnd

Section "Program" SecMain
  SectionIn RO
  SetShellVarContext all
  ; zamknij działającą wersję (aktualizacja)
  !insertmacro PakerZapiszPrace "Office by Paker"
  nsExec::Exec 'taskkill /im "${EXE}" /f'
  Sleep 400
  ; folder instalacji zawsze kończy się na „Office by Paker” – odinstalowanie nie usunie cudzych plików
  ${GetFileName} "$INSTDIR" $0
  ${If} $0 != "Office by Paker"
    StrCpy $INSTDIR "$INSTDIR\Office by Paker"
  ${EndIf}
!ifdef LEGACY
  !insertmacro PakerInnaKopia "${UNINSTKEY}"
!endif
  SetOutPath "$INSTDIR"
  ; stary interfejs usuwany, by nie zostały nieużywane pliki po aktualizacji
  Delete "$INSTDIR\Uninstall Office by Paker.exe"
  Delete "$DESKTOP\Office by Paker.lnk"
  File /r /x "*.pdb" "${SRCDIR}\*.*"
  File "license.txt"
  WriteUninstaller "$INSTDIR\Odinstaluj.exe"

  WriteRegStr HKLM "Software\Microsoft\Windows\CurrentVersion\App Paths\${EXE}" "" "$INSTDIR\${EXE}"
  CreateShortCut "$SMPROGRAMS\Office by Paker.lnk" "$INSTDIR\${EXE}" "" "$INSTDIR\${EXE}" 0 SW_SHOWNORMAL "" "$(M_SHORTCUT)"

  ; „Otwórz za pomocą” dla formatów pakietu (nie przejmujemy domyślnych skojarzeń)
  WriteRegStr HKLM "Software\Classes\PakerOffice.Document" "" "Dokument Office by Paker"
  WriteRegStr HKLM "Software\Classes\PakerOffice.Document\DefaultIcon" "" "$INSTDIR\${EXE},0"
  WriteRegStr HKLM "Software\Classes\PakerOffice.Document\shell\open\command" "" '"$INSTDIR\${EXE}" "%1"'
  WriteRegStr HKLM "Software\Classes\PakerOffice.Document\ShellEx\{e357fccd-a995-4576-b01f-234630154e96}" "" "{00000000-0000-0000-0000-000000000000}"
  ; ikony typów plików (bez podglądu zawartości dokumentu)
  SetOutPath "$INSTDIR\icons"
  File "icons\file_docx.ico"
  File "icons\file_odt.ico"
  File "icons\file_xlsx.ico"
  File "icons\file_ods.ico"
  File "icons\file_pptx.ico"
  File "icons\file_odp.ico"
  SetOutPath "$INSTDIR"
  !macro OpenWith EXT ICON
    WriteRegStr HKLM "Software\Classes\PakerOffice.${EXT}" "" "Dokument Office by Paker (.${EXT})"
    WriteRegStr HKLM "Software\Classes\PakerOffice.${EXT}\DefaultIcon" "" "$INSTDIR\icons\file_${ICON}.ico"
    WriteRegStr HKLM "Software\Classes\PakerOffice.${EXT}\shell\open\command" "" '"$INSTDIR\${EXE}" "%1"'
    ; pusty dostawca miniatur: Eksplorator pokazuje naszą ikonę zamiast podglądu dokumentu
    WriteRegStr HKLM "Software\Classes\PakerOffice.${EXT}\ShellEx\{e357fccd-a995-4576-b01f-234630154e96}" "" "{00000000-0000-0000-0000-000000000000}"
    WriteRegStr HKLM "Software\Classes\.${EXT}\OpenWithProgids" "PakerOffice.${EXT}" ""
  !macroend
  !insertmacro OpenWith docx docx
  !insertmacro OpenWith docm docx
  !insertmacro OpenWith dotx docx
  !insertmacro OpenWith dotm docx
  !insertmacro OpenWith odt odt
  !insertmacro OpenWith xlsx xlsx
  !insertmacro OpenWith xlsm xlsx
  !insertmacro OpenWith xltx xlsx
  !insertmacro OpenWith xltm xlsx
  !insertmacro OpenWith ods ods
  !insertmacro OpenWith pptx pptx
  !insertmacro OpenWith pptm pptx
  !insertmacro OpenWith potx pptx
  !insertmacro OpenWith ppsx pptx
  !insertmacro OpenWith ppsm pptx
  !insertmacro OpenWith odp odp
  WriteRegStr HKLM "Software\Classes\Applications\${EXE}\shell\open\command" "" '"$INSTDIR\${EXE}" "%1"'

  WriteRegStr HKLM "${UNINSTKEY}" "DisplayName" "${APPNAME}"
  WriteRegStr HKLM "${UNINSTKEY}" "DisplayIcon" "$INSTDIR\${EXE},0"
  WriteRegStr HKLM "${UNINSTKEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr HKLM "${UNINSTKEY}" "Publisher" "pakersoft.com"
  WriteRegStr HKLM "${UNINSTKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKLM "${UNINSTKEY}" "UninstallString" '"$INSTDIR\Odinstaluj.exe"'
  WriteRegStr HKLM "${UNINSTKEY}" "QuietUninstallString" '"$INSTDIR\Odinstaluj.exe" /S'
  WriteRegDWORD HKLM "${UNINSTKEY}" "NoModify" 1
  WriteRegDWORD HKLM "${UNINSTKEY}" "NoRepair" 1
  ${GetSize} "$INSTDIR" "/S=0K" $0 $1 $2
  WriteRegDWORD HKLM "${UNINSTKEY}" "EstimatedSize" "$0"

  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd

; po cichej aktualizacji z programu (/S /RUN) – uruchom nową wersję na koncie użytkownika
Function .onInstSuccess
  ${GetParameters} $R0
  ClearErrors
  ${GetOptions} $R0 "/RUN" $R1
  ${IfNot} ${Errors}
    Exec '"$WINDIR\explorer.exe" "$INSTDIR\${EXE}"'
  ${EndIf}
FunctionEnd

Function .onInit
  Call LangParse
!ifdef LEGACY
  ${IfNot} ${AtLeastWin7}
    MessageBox MB_ICONSTOP "$(M_WIN7)"
    Abort
  ${EndIf}
  ${If} ${RunningX64} ; ten sam wpis co wydanie 64-bitowe, żeby widział go Menedżer
    SetRegView 64
  ${EndIf}
!else
  ${IfNot} ${RunningX64}
    MessageBox MB_ICONSTOP "$(M_X64)"
    Abort
  ${EndIf}
  SetRegView 64
!endif
FunctionEnd

Function un.onInit
  !insertmacro MUI_UNGETLANGUAGE
  ${If} ${RunningX64}
    SetRegView 64
  ${EndIf}
FunctionEnd

Section "Uninstall"
  SetShellVarContext all
  nsExec::Exec 'taskkill /im "${EXE}" /f'
  Sleep 300
  DeleteRegKey HKLM "Software\Microsoft\Windows\CurrentVersion\App Paths\${EXE}"
  DeleteRegKey HKLM "Software\Classes\PakerOffice.Document"
  DeleteRegKey HKLM "Software\Classes\Applications\${EXE}"
  !macro OpenWithDel EXT
    DeleteRegValue HKLM "Software\Classes\.${EXT}\OpenWithProgids" "PakerOffice.Document"
    DeleteRegValue HKLM "Software\Classes\.${EXT}\OpenWithProgids" "PakerOffice.${EXT}"
    DeleteRegKey HKLM "Software\Classes\PakerOffice.${EXT}"
  !macroend
  !insertmacro OpenWithDel docx
  !insertmacro OpenWithDel docm
  !insertmacro OpenWithDel dotx
  !insertmacro OpenWithDel dotm
  !insertmacro OpenWithDel odt
  !insertmacro OpenWithDel xlsx
  !insertmacro OpenWithDel xlsm
  !insertmacro OpenWithDel xltx
  !insertmacro OpenWithDel xltm
  !insertmacro OpenWithDel ods
  !insertmacro OpenWithDel pptx
  !insertmacro OpenWithDel pptm
  !insertmacro OpenWithDel potx
  !insertmacro OpenWithDel ppsx
  !insertmacro OpenWithDel ppsm
  !insertmacro OpenWithDel odp
  DeleteRegKey HKLM "Software\Paker\Office"
  !insertmacro PakerUsunSkroty "$INSTDIR\${EXE}" all
  Delete "$SMPROGRAMS\Office by Paker.lnk"
  ${un.GetFileName} "$INSTDIR" $0
  ${If} $0 == "Office by Paker"
    RMDir /r "$INSTDIR"
  ${Else}
    Delete "$INSTDIR\${EXE}"
    Delete "$INSTDIR\Odinstaluj.exe"
    RMDir "$INSTDIR"
  ${EndIf}
  DeleteRegKey HKLM "${UNINSTKEY}"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd
