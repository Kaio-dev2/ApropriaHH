# Distribuição e validação

## Instaladores Windows x64

A [versão 1.0.2](https://github.com/Kaio-dev2/ApropriaHH/releases/tag/v1.0.2) tem instaladores independentes para Java, C# e Python. Os arquivos Java e C# são os mesmos da versão 1.0.1. Os programas ficam na pasta local de aplicativos do usuário. Os dados de demonstração são copiados para `Documentos\ApropriaHH\exemplos`. Os atalhos usam `Documentos\ApropriaHH` como pasta de trabalho. A desinstalação preserva essa pasta.

## Pacote ZIP original

O [pacote para Windows x64](../executaveis/ApropriaHH-Windows-x64.zip?raw=true) reúne os quatro atalhos Java, a aplicação C# e o inicializador Python. O arquivo [SHA256SUMS](../executaveis/SHA256SUMS) contém a soma de verificação do ZIP. No PowerShell, use `Get-FileHash .\ApropriaHH-Windows-x64.zip -Algorithm SHA256` e compare o resultado.

Para uma nova distribuição, gere os binários a partir dos fontes e use uma pasta limpa. Confira o conteúdo do ZIP, as imagens e os metadados antes do envio. Os quatro arquivos em exemplos e o relatório de demonstração são fictícios. Não substitua esses arquivos por planilhas reais, pois o Git acompanha alterações em arquivos já versionados.

O cache Python fica na pasta de entrada. Java e C# guardam o cache no perfil do usuário. A interface Python também pode criar um log em Documentos/ApropriaHH quando instalada ou ao lado dos scripts na execução pelo código. Use `--raiz exemplos --limpar-cache` para limpar o cache correspondente na implementação escolhida.

## O que foi verificado

O cenário de junho foi processado pelo Python e pelo JAR Java. O processamento C# foi exercitado no Linux com uma compilação de teste .NET 10 sem a janela WinForms. O pacote Windows foi compilado para .NET 8 x64. Os testes verificaram os registros, os totais, as abas, os gráficos e referências selecionadas de fórmulas. As quatro telas Java e a interface Python foram abertas no Linux. O LibreOffice exibiu os três relatórios de demonstração. Um cenário adicional com cinco arquivos gerou sete abas distintas de OT, incluindo códigos longos e nomes que coincidem após a remoção de caracteres inválidos. Os instaladores foram compilados no Linux e seus arquivos internos foram conferidos. Ainda falta testar a instalação, a abertura pelos atalhos e a desinstalação em um Windows x64, assim como a visualização no Excel 2013 e no Power BI Desktop.
