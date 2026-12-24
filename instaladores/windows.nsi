Unicode true
RequestExecutionLevel user
SetCompressor /SOLID lzma
SetCompressorDictSize 16
!include "MUI2.nsh"
!include "x64.nsh"

!ifdef JAVA
  !define ID "Java"
  !define NOME "ApropriaHH Java"
  !define APP "ApropriaHH.exe"
  !define ARG "--classico"
  !define ATALHO "ApropriaHH Java - Swing"
!else ifdef PYTHON
  !define ID "Python"
  !define NOME "ApropriaHH Python"
  !define APP "pythonw.exe"
  Var Comando
  !define ARG "$Comando"
  !define ATALHO "ApropriaHH Python"
!else
  !define ID "CSharp"
  !define NOME "ApropriaHH C#"
  !define APP "relatorio_cs.exe"
  !define ARG ""
  !define ATALHO "ApropriaHH C#"
!endif
!define CHAVE "Software\Microsoft\Windows\CurrentVersion\Uninstall\ApropriaHH-${ID}"
Name "${NOME}"
OutFile "${SAIDA}"
InstallDir "$LOCALAPPDATA\Programs\ApropriaHH\${ID}"
BrandingText "ApropriaHH  |  Windows x64"
ShowInstDetails nevershow

!define MUI_WELCOMEPAGE_TITLE "Instalar ${NOME}"
!define MUI_WELCOMEPAGE_TEXT "O aplicativo será instalado apenas para o seu usuário. O instalador inclui os componentes necessários para executar esta versão.$\r$\n$\r$\nOs atalhos ficarão na área de trabalho e no menu Iniciar. Os exemplos fictícios ficarão em Documentos\ApropriaHH\exemplos."
!define MUI_WELCOMEPAGE_BUTTON "Instalar"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_FUNCTION Abrir
!define MUI_FINISHPAGE_RUN_TEXT "Abrir ${ATALHO}"
!define MUI_FINISHPAGE_TITLE "Instalação concluída"
!define MUI_FINISHPAGE_TEXT "Use Escolher pasta para localizar as planilhas e Salvar como para definir o destino do relatório."
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "PortugueseBR"

Function .onInit
  !ifdef PYTHON
    StrCpy $Comando '-E -s -B -X utf8 "$INSTDIR\app\relatorio_gui.py" --instalado'
  !endif
  ${IfNot} ${RunningX64}
    MessageBox MB_OK "Esta versão requer Windows de 64 bits."
    Abort
  ${EndIf}
FunctionEnd

Function Abrir
  SetOutPath "$DOCUMENTS\ApropriaHH"
  Exec '"$INSTDIR\${APP}" ${ARG}'
FunctionEnd

Section
  SetShellVarContext current
  SetOutPath "$INSTDIR"
  File /r /x exemplos "${FONTE}\*"
  WriteUninstaller "$INSTDIR\Desinstalar.exe"
  WriteRegStr HKCU "${CHAVE}" "DisplayName" "${NOME}"
  WriteRegStr HKCU "${CHAVE}" "DisplayIcon" "$INSTDIR\${APP}"
  WriteRegStr HKCU "${CHAVE}" "DisplayVersion" "1.0.2"
  WriteRegStr HKCU "${CHAVE}" "UninstallString" '"$INSTDIR\Desinstalar.exe"'
  WriteRegDWORD HKCU "${CHAVE}" "NoModify" 1
  WriteRegDWORD HKCU "${CHAVE}" "NoRepair" 1

  ; O diretório de trabalho aponta para Documentos. Não sobrescreva planilhas existentes.
  SetOutPath "$DOCUMENTS\ApropriaHH"
  SetOverwrite off
  File /r "${FONTE}\exemplos"
  SetOverwrite on
  CreateDirectory "$SMPROGRAMS\ApropriaHH"
  CreateShortCut "$DESKTOP\${ATALHO}.lnk" "$INSTDIR\${APP}" "${ARG}"
  CreateShortCut "$SMPROGRAMS\ApropriaHH\${ATALHO}.lnk" "$INSTDIR\${APP}" "${ARG}"
  !ifdef JAVA
    CreateShortCut "$DESKTOP\ApropriaHH JavaFX.lnk" "$INSTDIR\${APP}"
    CreateShortCut "$SMPROGRAMS\ApropriaHH\ApropriaHH JavaFX.lnk" "$INSTDIR\${APP}"
    CreateShortCut "$SMPROGRAMS\ApropriaHH\ApropriaHH JavaFX clássico.lnk" "$INSTDIR\${APP}" "--fx-classico"
    CreateShortCut "$SMPROGRAMS\ApropriaHH\ApropriaHH Swing moderno.lnk" "$INSTDIR\${APP}" "--swing"
  !endif
SectionEnd

Section "Uninstall"
  SetShellVarContext current
  Delete "$DESKTOP\${ATALHO}.lnk"
  Delete "$SMPROGRAMS\ApropriaHH\${ATALHO}.lnk"
  !ifdef JAVA
    Delete "$DESKTOP\ApropriaHH JavaFX.lnk"
    Delete "$SMPROGRAMS\ApropriaHH\ApropriaHH JavaFX.lnk"
    Delete "$SMPROGRAMS\ApropriaHH\ApropriaHH JavaFX clássico.lnk"
    Delete "$SMPROGRAMS\ApropriaHH\ApropriaHH Swing moderno.lnk"
  !endif
  RMDir "$SMPROGRAMS\ApropriaHH"
  ; Remova somente os arquivos do aplicativo listados durante a compilação.
  !include "${MANIFESTO}"
  Delete "$INSTDIR\Desinstalar.exe"
  RMDir "$INSTDIR"
  DeleteRegKey HKCU "${CHAVE}"
SectionEnd
