# Gerar os instaladores para Windows x64

Os dois instaladores usam NSIS 3 com Modern UI 2 e Python 3.10 ou posterior. O script gera uma lista de arquivos para que a desinstalação remova apenas o programa escolhido. Os atalhos usam a pasta Documentos do usuário como local de trabalho, dentro de ApropriaHH.

## Preparação

Use pastas de compilação novas. Execute os comandos no PowerShell, na raiz do repositório. Instale o JDK 21, Maven e o SDK .NET 8 na máquina de compilação e deixe o comando `makensis` acessível no PATH.

### Java

O JAR inclui o JavaFX e as bibliotecas do relatório. Copie só o JAR final para a pasta de entrada do jpackage.

```powershell
mvn -f java/pom.xml clean package
New-Item -ItemType Directory -Path build/jar
Copy-Item java/target/apropria-hh-1.0.0.jar build/jar/apropria-hh.jar
jpackage --type app-image --name ApropriaHH --input build/jar --main-jar apropria-hh.jar --main-class br.apropriahh.Gui --dest build/java
Copy-Item exemplos build/java/ApropriaHH/exemplos -Recurse
python instaladores/empacotar.py Java build/java/ApropriaHH dist
```

A versão 1.0.1 reutiliza o inicializador e o ambiente Java 21.0.11 da distribuição original com o JAR revisado. Uma nova compilação com jpackage pode gerar arquivos diferentes dependendo do JDK.

### C# com Windows Forms

O perfil de distribuição inclui o .NET Desktop e abre a janela sem console.

```powershell
dotnet publish csharp/relatorio_cs.csproj -c Release -r win-x64 --self-contained true -p:OutputType=WinExe -o build/csharp
Copy-Item exemplos build/csharp/exemplos -Recurse
python instaladores/empacotar.py CSharp build/csharp dist
```

## Conferência

Antes de distribuir, confira os arquivos de licença e revise o conteúdo das pastas. O empacotador inclui os arquivos da origem. Use somente as quatro planilhas de demonstração na pasta exemplos.

Em uma máquina Windows de teste, instale cada versão, abra os atalhos, gere junho de 2026 e confira as 164 horas. Desinstale uma versão e verifique se a outra e os relatórios em Documentos permanecem disponíveis.
