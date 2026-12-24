# Do arquivo ao relatório

Siga o lançamento de 3,25 horas da matrícula A001 no dia 8. O leitor encontra o arquivo pela data, identifica o setor Aurora em G2 e lê a linha 4. O código 10-1 contém um hífen, então o classificador devolve “Apropriada”. A linha seguinte pertence à mesma pessoa e a outra OT. As duas linhas precisam chegar ao relatório.

| Responsabilidade | Python | C# | Java |
|---|---|---|---|
| Receber período e pasta | relatorio_gui.py | JanelaPrincipal.cs | Gui.java e as quatro telas |
| Interpretar o XLSX | leitor_excel.py | LeitorExcel.cs | LeitorExcel.java |
| Aplicar as regras de status | classificador.py | Classificador.cs | Classificador.java |
| Comparar revisões, agrupar e gerar o Excel | gerar_relatorio.py | Program.cs e Charts.cs | Relatorio.java |
| Exportar o modelo para Power BI | exportador_powerbi.py | ExportadorPowerBI.cs | ExportadorPowerBI.java |

## Onde começar a ler

1. Abra [Classificador.java](../java/src/main/java/br/apropriahh/Classificador.java). Preveja o resultado de um CDO vazio com descrição “Férias”. Teste depois o mesmo texto com CDO 10-1.
2. Em [LeitorExcel.java](../java/src/main/java/br/apropriahh/LeitorExcel.java), siga `lerXml`. Um XLSX é um pacote ZIP. O leitor localiza o XML da aba Dados pelos relacionamentos e interpreta os valores salvos. A referência da célula mantém a coluna certa quando D está vazia.
3. Em [Relatorio.java](../java/src/main/java/br/apropriahh/Relatorio.java), procure `vistos`. A chave é setor e data. Depois dessa seleção, o programa agrupa as linhas por OT, dia, CDO e cliente. As mesmas linhas alimentam cada resumo. Somar os totais dos quatro resumos contaria as horas quatro vezes.
4. Compare [GuiClassico.java](../java/src/main/java/br/apropriahh/GuiClassico.java) com [GuiFx.java](../java/src/main/java/br/apropriahh/GuiFx.java). Procure a chamada a `Relatorio.main`. Cada interface monta argumentos e acompanha o processamento em segundo plano.
5. No Power BI, importe os dois arquivos CSV usando ponto e vírgula e localidade Português (Brasil). Defina as colunas Data como datas e relacione uma linha do calendário a muitos lançamentos. Matrícula, OT e CDO são identificadores.

## Exercício

Em uma cópia fora do repositório, troque o CDO vazio da Pessoa A04 em 08/06 por 80-1. Gere novamente sem cache. As horas apropriadas devem subir de 116 para 124. O total deve continuar em 164. Se o total mudar, investigue a leitura ou a seleção de arquivos antes de mexer no gráfico.
