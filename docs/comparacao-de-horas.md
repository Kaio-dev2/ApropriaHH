# Comparação com a base de horas da empresa

Esta etapa está planejada. O painel atual mede apenas as horas presentes nas apropriações. Para saber se alguém deixou de lançar horas ou ultrapassou a jornada, será necessário ler uma segunda fonte.

## O que comparar

A proposta é comparar primeiro por matrícula e data. Se a base distribuir a jornada por setor, incluir o setor na chave. Somar as OTs de cada pessoa antes de cruzar as bases evita repetir a jornada inteira para cada ordem.

| Situação | Horas de referência | Apropriadas | Saldo |
|---|---:|---:|---:|
| Faltam horas para apropriar | 8,00 | 6,50 | 1,50 |
| Conferida | 8,00 | 8,00 | 0,00 |
| Acima da referência | 8,00 | 9,00 | −1,00 |
| Sem referência | Não informadas | 5,00 | A conferir |

Os valores acima são fictícios. O saldo proposto é a referência aplicável menos as horas apropriadas. Uma pessoa com 1,50 h faltantes e outra com 1 h excedente devem continuar visíveis separadamente.

## Duas conferências diferentes

- **Cobertura dos lançamentos.** Compare as horas esperadas com as registradas para detectar dias ou pessoas ausentes no arquivo de apropriação.
- **Classificação.** Dentro das horas registradas, separe apropriadas, pendentes e ausências. Para uma jornada de 8 h com 6 h apropriadas e 2 h pendentes, todas as horas foram lançadas e ainda restam 2 h para classificar.

## Antes de implementar

Confirmar se a base contém jornada planejada ou horas efetivamente trabalhadas, como identifica as matrículas, a unidade das horas e como trata ausências, horas extras autorizadas e tolerâncias de arredondamento. Conferir se uma ausência já foi descontada da referência para evitar desconto duplo. Preservar registros sem correspondência em ambas as fontes.

A proposta é mostrar no painel os totais de referência, apropriação, falta e excesso. Uma aba de conferência deve permitir filtrar por período, setor, matrícula e situação e identificar a origem de cada divergência. Para adaptar o leitor, basta uma amostra fictícia que preserve os cabeçalhos e os tipos da base.
