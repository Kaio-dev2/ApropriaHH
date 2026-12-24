# ApropriaHH

O ApropriaHH reúne planilhas diárias de horas em um único relatório Excel. Você escolhe a pasta e o período, confere quais arquivos entraram na conta e pode abrir o detalhe de cada ordem de trabalho (OT) com um clique.

[Preparar o computador e instalar](#antes-de-instalar-no-windows) · [Como usar](#como-usar-com-suas-planilhas) · [Relatório de exemplo](docs/ApropriaHH-demonstracao.xlsx?raw=true) · [Formato de entrada](#formato-de-entrada) · [Executar pelo código](#executar-pelo-código)

![Relatório de junho com as horas por OT, dia, serviço, situação e setor](docs/dashboard.png)

*Demonstração com dados fictícios. Das 164 horas lançadas, 116 foram apropriadas, 32 ficaram pendentes e 16 correspondem a ausências. As 4 horas extras já entram no total.*

## Por que criei o ApropriaHH

Eu trabalhava com Excel 2013 e recebia planilhas de apropriação em pastas diferentes. Naquele ambiente, eu não tinha acesso ao Power Query, não podia instalar complementos e uma mudança de licença dependia de aprovação.

A parte mais delicada era decidir o que somar. Uma mesma pessoa podia trabalhar em duas OTs no mesmo dia. Já quando chegava uma revisão da planilha, somar as duas versões duplicava as horas da equipe.

## Como usar com suas planilhas

Você pode manter as planilhas na pasta local onde já trabalha. Cada arquivo precisa seguir o [formato de entrada](#formato-de-entrada) e trazer a data no nome. A pasta pode conter vários meses e subpastas por setor, semana ou cliente.

```text
C:\Apropriacoes\
├── Aurora\
│   ├── Aurora 08-06-2026.xlsx
│   └── Aurora 09-06-2026.xlsx
└── Horizonte\
    ├── Horizonte 08-06-2026.xlsx
    └── Horizonte 09-06-2026.xlsx
```

1. Abra a interface de sua preferência. Clique em **Escolher pasta** e selecione a pasta principal, neste exemplo `C:\Apropriacoes`. O programa também percorre as subpastas.
2. Escolha **Mês** e informe `2026-06` para ler junho inteiro. Para um intervalo, use **De** e **Até** no formato `DD-MM-AAAA`. O primeiro e o último dia entram na seleção. Se a tela mostrar os três campos juntos, deixe em branco os que não for usar.
3. Deixe **Cliente** em branco para incluir todos os setores ou informe o nome que deseja filtrar.
4. Clique em **Salvar como** para escolher a pasta de destino e o nome do relatório, por exemplo `C:\Relatorios\Junho.xlsx`. Prefira um destino separado das entradas.
5. Clique em **Gerar relatório**. Confira a aba **Arquivos** para saber quais planilhas entraram na consolidação e consulte **Resumo Diário** para ver as horas em ordem de data.

**A data no nome do arquivo define o período.** O ApropriaHH mantém as planilhas originais onde estão. Para conferir apenas 8 de junho no exemplo acima, preencha **De** e **Até** com `08-06-2026`. O resultado inclui os dois arquivos daquele dia, com 12 lançamentos e 81 horas. Ao receber novas planilhas, salve-as na pasta e gere o relatório novamente.

## Onde entra a tabela dinâmica?

Uma tabela dinâmica funciona muito bem para responder “quantas horas foram lançadas por OT?” quando os dados já estão reunidos. O trabalho que eu queria automatizar começava antes dessa pergunta.

| Etapa | Com uma tabela dinâmica sobre uma única aba | Com o ApropriaHH |
|---|---|---|
| Reunir os dias | Preparar e atualizar a base de origem. | Percorrer as subpastas e selecionar os arquivos pela data no nome. |
| Conferir revisões | Verificar quais arquivos foram incorporados à base. | Escolher a revisão mais recente por setor e dia e listar as descartadas na aba Arquivos. |
| Classificar as horas | Preparar a coluna de situação para agrupar os lançamentos. | Aplicar as regras de CDO e descrição em todas as planilhas lidas. |
| Explorar os resultados | Arrastar os campos para alternar a visão da análise. | Gerar os resumos, cinco gráficos e uma aba por OT, com links a partir do resumo. |

Você também pode criar uma tabela dinâmica usando a tabela **tblDados**, na aba **Dados Brutos**. Para descobrir quais serviços concentram pendências, por exemplo, use CDO nas linhas, Total HH nos valores e filtre Status por “Não apropriada”.

## Experimente com os dados fictícios

1. Abra o ApropriaHH pelo atalho que preferir.
2. Em **Escolher pasta**, selecione `Documentos\ApropriaHH\exemplos`. Informe o mês `2026-06` e deixe o cliente em branco.
3. Em **Salvar como**, escolha um destino fora da pasta de entrada. Clique em **Gerar relatório**.
4. Confira os quatro arquivos na aba **Arquivos**. Em **Resumo por OT**, clique em `110` para ver os serviços que compõem as 55,50 horas dessa ordem.

![Janela Swing clássica com os seletores da pasta de entrada e do arquivo de saída](docs/swing.png)

### Como conferir a soma

Filtre a matrícula `A001` em 08/06/2026 na aba **Dados Brutos**. A pessoa lançou 3,25 h na OT 110 e 5,25 h na OT 330. As duas linhas formam uma jornada de 8,50 h. Remover uma delas por matrícula apagaria parte do trabalho.

| Data | Lançamentos | Horas normais | Extras | Total |
|---|---:|---:|---:|---:|
| 08/06/2026 | 12 | 80 | 1 | 81 |
| 09/06/2026 | 12 | 80 | 3 | 83 |
| **Total** | **24** | **160** | **4** | **164** |

Cada OT distinta ganha uma aba. Se a mesma ordem aparecer em vários arquivos, os lançamentos ficam juntos. O resumo preserva o código original mesmo quando o Excel exige encurtar o nome da aba. Para incluir novos arquivos, gere o relatório novamente.

### Outras formas de executar

Se preferir usar os atalhos numerados, consulte o [pacote ZIP com as seis interfaces](executaveis/). Ele inclui o inicializador Python. [Veja a tela Swing moderna](docs/swing-moderno.png).

O gerador lê os arquivos XLSX diretamente, sem abrir o Excel. A [nota de distribuição](docs/publicacao.md) detalha os testes realizados e a validação pendente no Windows.

## Formato de entrada

O nome deve conter uma data, como em [Aurora 08-06-2026.xlsx](exemplos/Aurora/Aurora%2008-06-2026.xlsx). O leitor também reconhece pontos como separadores e anos com dois dígitos. Abra a aba **Dados**. A célula **G1** informa a data para conferência e **G2** contém o setor ou cliente. Se G2 estiver vazia, o programa usa o rótulo extraído do nome do arquivo.

![Exemplo de entrada com a data e o setor acima dos títulos e seis lançamentos fictícios](docs/entrada.png)

Os cabeçalhos ficam na **linha 3**. O leitor usa a posição das colunas de A a G e começa na **linha 4**. Cada linha representa um lançamento.

| Coluna | Cabeçalho | Exemplo | Uso |
|:---:|---|---|---|
| A | Funcionário | Pessoa A01 | Identifica o lançamento. O leitor ignora nomes vazios ou iguais a zero. |
| B | Matrícula | A001 | Identificador da pessoa. Salve como texto para preservar zeros iniciais. |
| C | OT | 110 | Ordem de trabalho que recebe as horas. |
| D | CDO | 10-1 | Código de serviço usado na classificação. |
| E | Descrição | Preparação | Detalhe do serviço ou motivo da ausência. |
| F | HH Normal | 3,25 | Horas decimais. Neste exemplo, 3 horas e 15 minutos. |
| G | HH Extras | 0,50 | Horas extras em formato decimal. |

### Regras que afetam a conferência

- **Período.** Vale a data do nome. Divergências em G1 podem aparecer na aba Arquivos. Se houver fórmulas na entrada, recalcule e salve antes da leitura.
- **Revisões.** Para o mesmo setor e dia, prevalece o arquivo com modificação mais recente. Se os arquivos representarem turnos complementares, consolide-os antes ou adapte a chave. Uma matrícula pode ter vários lançamentos.
- **Status.** Um CDO com hífen recebe prioridade e conta como Apropriada. Nos demais casos, o leitor procura INSS, FERIA ou FALTA no código e na descrição, sem diferenciar acentos ou maiúsculas. Se encontrar, marca Ausência. O restante recebe Não apropriada.
- **Limites.** A busca por trecho também encontra FERIA em FERIADO. Um hífen isolado satisfaz a regra atual. Valores de hora inválidos podem virar zero. Revise essas regras antes de adaptar o programa a outro processo.

## O que o programa gera

| Saída | Como conferir |
|---|---|
| Dashboard | Indicadores e cinco gráficos sobre horas por OT, dia, serviço, situação e cliente. |
| Resumo por OT, Resumo Diário, Resumo por CDO e Resumo por Cliente | Compare os agrupamentos com o total de horas. |
| Dados Brutos | Cliente, Data, Arquivo, Funcionário, Matrícula, OT, CDO, Descrição, HH Normal, HH Extras, Total HH e Status. |
| Arquivos | Origem das linhas, divergências, erros de leitura e revisões ignoradas. |
| Uma aba por OT | Serviços, horas normais, extras e participação de cada CDO. O cabeçalho separa horas apropriadas, pendentes e ausências. |
| Pasta com sufixo `_PowerBI` | Lançamentos e calendário em CSV, medidas DAX, tema e instruções de importação. |

## Executar pelo código

Escolha uma das três implementações. Execute os comandos na raiz do repositório, pelo PowerShell. Em cada linguagem, a janela e o terminal usam o mesmo gerador.

### Python com Tkinter

Use Python 3.10 ou posterior com Tkinter. Os comandos abaixo criam um ambiente local, instalam as dependências, geram a demonstração e abrem a janela.

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r python/requirements.txt
.venv\Scripts\python.exe python/gerar_relatorio.py --raiz exemplos --mes 2026-06 --sem-cache --saida demo-python.xlsx
.venv\Scripts\python.exe python/relatorio_gui.py
```

### Java com Swing e JavaFX

Use JDK 21 e Maven. O projeto inclui as dependências do JavaFX para Windows e usa Apache POI para criar o relatório.

```powershell
mvn -f java/pom.xml clean package
java -jar java/target/apropria-hh-1.0.0.jar --classico
```

| Argumento | Tela |
|---|---|
| `--classico` | Swing clássico |
| `--swing` | Swing moderno |
| `--fx-classico` | JavaFX clássico |
| Sem argumentos | JavaFX moderno |

### C# com Windows Forms

Use o SDK .NET 8 no Windows. A versão C# utiliza ClosedXML e Open XML SDK.

```powershell
dotnet publish csharp/relatorio_cs.csproj -c Release -r win-x64 --self-contained false -o dist/csharp
.\dist\csharp\relatorio_cs.exe
```

Para gerar relatórios pelo terminal, passe `--raiz exemplos --mes 2026-06 --sem-cache --saida demo.xlsx` ao JAR ou ao executável C#. Para selecionar um intervalo, substitua o mês por `--de 08-06-2026 --ate 09-06-2026`. Com `--cliente Aurora`, o exemplo deve produzir 82 horas. Escolha nomes de saída diferentes para comparar as versões.

## Testes e privacidade

Com o ambiente Python criado, execute `.venv\Scripts\python.exe -m unittest discover -s tests`. Os testes cobrem datas, classificação, múltiplas OTs por pessoa e a geração do relatório com os exemplos.

Os arquivos de Aurora e Horizonte foram criados do zero. Mantenha dados reais, relatórios, caches, logs e exportações fora do repositório. O cache pode guardar cópias dos lançamentos. Use `--sem-cache` para desativá-lo naquela execução.

## Desenvolvimento e próximos passos

Desenvolvi a ideia inicial em VBA para resolver uma dificuldade que eu encontrava no dia a dia. Como a consolidação em VBA estava lenta, quis entender como melhorar o tempo de processamento. Com a ajuda da inteligência artificial, desenvolvi a versão em Python e depois levei a mesma solução para Java e, em seguida, para C#.

Meu objetivo foi estudar e melhorar o desempenho nas três linguagens. Explorei a leitura direta dos arquivos XLSX, o processamento de várias planilhas em paralelo e o uso de cache para evitar reler arquivos sem alterações. Em Java, também experimentei Swing e JavaFX com o mesmo gerador de relatórios.

Eu defini as regras de consolidação e usei a IA para gerar e revisar o código. Para facilitar o estudo das três implementações, documentei [o caminho de um lançamento até o relatório](docs/arquitetura.md).

A próxima etapa é [comparar as apropriações com uma base de horas de referência](docs/comparacao-de-horas.md). Hoje, “Pendentes” representa horas que já foram lançadas e ainda aguardam classificação. Para medir horas faltantes ou excedentes, será necessário conhecer a jornada de referência.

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

[![Baixar Java para Windows x64](docs/baixar-Java.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-Java-Windows-x64.exe) [![Baixar C# para Windows x64](docs/baixar-CSharp.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-CSharp-Windows-x64.exe) [![Baixar Python para Windows x64](docs/baixar-Python.svg)](https://github.com/Kaio-dev2/ApropriaHH/releases/download/v1.0.2/ApropriaHH-Python-Windows-x64.exe)

[Notas da versão 1.0.2 e somas SHA-256](https://github.com/Kaio-dev2/ApropriaHH/releases/tag/v1.0.2) · [Testes e limitações](docs/publicacao.md)

[Requisitos do pacote ZIP original](executaveis/)
