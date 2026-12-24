# Gerar os instaladores para Windows x64

Os três instaladores usam NSIS 3 com Modern UI 2 e Python 3.10 ou posterior. O script gera uma lista de arquivos para que a desinstalação remova apenas o programa escolhido. Os atalhos usam a pasta Documentos do usuário como local de trabalho, dentro de ApropriaHH.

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

### Python com Tkinter

Use a distribuição [CPython 3.13.18 para Windows x64](https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.13.18%2B20261215-x86_64-pc-windows-msvc-install_only.tar.gz) do python-build-standalone. Salve o arquivo como `python.tgz` na pasta de compilação `build`. Confira a soma antes de extrair.

```powershell
if ((Get-FileHash build/python.tgz -Algorithm SHA256).Hash -ne "92289fa6f7d1a60d0f2d16518af4e18061a6a2f9408876ff8b74a7c7e87c212b") { throw "Verifique a origem do arquivo" }
New-Item -ItemType Directory -Path build/python/app -Force
tar -xzf build/python.tgz --strip-components=1 --exclude="*.pdb" --exclude="python/Lib/test" --exclude="python/Lib/site-packages/pip*" --exclude="*/__pycache__" -C build/python
python -m pip install --no-compile --only-binary=:all: --target build/python/Lib/site-packages openpyxl==3.1.5 XlsxWriter==3.3.7 et_xmlfile==2.0.0
Copy-Item python/*.py build/python/app
Copy-Item exemplos build/python/exemplos -Recurse
python instaladores/empacotar.py Python build/python dist
```

O atalho passa `--instalado` para que a interface use a pasta de trabalho em Documentos. O processo que monta o relatório usa o Python incluído no pacote.

## Conferência

Antes de distribuir, confira os arquivos de licença e revise o conteúdo das pastas. O empacotador inclui os arquivos da origem. Use somente as quatro planilhas de demonstração na pasta exemplos.

Em uma máquina Windows de teste, instale cada versão, abra os atalhos, gere junho de 2026 e confira as 164 horas. Desinstale uma versão e verifique se as demais e os relatórios em Documentos permanecem disponíveis.
