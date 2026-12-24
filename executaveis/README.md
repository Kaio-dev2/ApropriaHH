# Instalar o ApropriaHH

## Antes de instalar no Windows

1. **Confira o computador.** Em **Configurações → Sistema → Sobre**, procure **Tipo de sistema**. Estes instaladores são para Windows de 64 bits com processador x64. Cada versão já traz seu ambiente de execução. Para gerar o relatório, você não precisa instalar o Excel.
2. **Confira as permissões.** Em computador corporativo, confirme com o TI se o aplicativo é permitido. Você precisa conseguir ler a pasta das planilhas e gravar na pasta de destino. Para o primeiro teste, use apenas os exemplos fictícios.
3. **Escolha uma interface.** As três versões fazem a consolidação. Basta instalar uma delas. Se quiser comparar as interfaces, os programas podem coexistir.

> [!IMPORTANT]
> **Se o Windows impedir a abertura, pare aqui.** Os instaladores ainda não têm assinatura digital. O [Controle Inteligente de Aplicativos da Microsoft](https://support.microsoft.com/pt-br/windows/security/threat-malware-protection/smart-app-control-frequently-asked-questions) pode bloquear um aplicativo sem reputação suficiente e sem assinatura confiável. Uma política da empresa também pode restringir a execução. Mantenha as proteções ativas. Anote a mensagem exata, o nome do arquivo e se o aviso apareceu no instalador ou no atalho. Em máquina gerenciada, encaminhe esses dados ao TI.

| Versão | Interface | Ambiente incluído |
|---|---|---|
| Java | Swing e JavaFX com atalhos separados | Java 21 e JavaFX |
| C# | Windows Forms | .NET 8 Desktop |
| Python | Tkinter | Python 3.13, Tcl/Tk, OpenPyXL e XlsxWriter |

### Instalação e primeiro relatório

1. Baixe o arquivo da versão escolhida na seção abaixo. Se a execução for permitida, abra o instalador, clique em **Instalar** e mantenha a opção de abrir o aplicativo ao concluir. Depois, use o atalho na área de trabalho ou no menu **Iniciar → ApropriaHH**.
2. Clique em **Escolher pasta** e selecione `Documentos\ApropriaHH\exemplos`. Informe o mês `2026-06` e deixe o cliente em branco.
3. Em **Salvar como**, escolha uma pasta fora de `exemplos`. Clique em **Gerar relatório** e confira **24 lançamentos, 164 horas e as abas das OTs 110, 220 e 330**.

Para remover uma versão, use **Configurações → Aplicativos**. Os relatórios em Documentos ficam preservados.

## Downloads para Windows x64

[![Baixar Java para Windows x64](../docs/baixar-Java.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-Java-Windows-x64.exe) [![Baixar C# para Windows x64](../docs/baixar-CSharp.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-CSharp-Windows-x64.exe) [![Baixar Python para Windows x64](../docs/baixar-Python.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-Python-Windows-x64.exe)

[Notas da versão 1.0.2 e somas SHA-256](https://github.com/Kaio-dev2/ApropriaHH/releases/tag/v1.0.2) · [Testes e limitações](../docs/publicacao.md)

### Pacote ZIP original

[Baixar o pacote completo em ZIP](ApropriaHH-Windows-x64.zip?raw=true). Extraia a pasta inteira antes de usar os atalhos. Somente o ZIP exige configurar as dependências externas de C# e Python indicadas abaixo.

| Atalho | Interface | Requisitos do ZIP |
|---|---|---|
| 01 e 02 | Swing clássico e moderno | Java incluído |
| 03 e 04 | JavaFX moderno e clássico | Java incluído |
| 05 | C# com Windows Forms | .NET Desktop Runtime 8 x64 instalado |
| 06 | Python com Tkinter | Python 3.10 ou posterior, Tkinter, OpenPyXL e XlsxWriter |

O arquivo `SHA256SUMS` serve apenas para conferir o ZIP.
