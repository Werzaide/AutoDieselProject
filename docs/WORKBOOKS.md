# Formato dos ficheiros Excel

O diretório definido em `AUTODIESEL_BASE_DIR` contém:

- `Transactions.xls` (convertido para `Transactions.xlsx`) ou o XLSX já disponível.
- `Registo Diários/Registo de Gasoleo Diario/GASOLEO {ano}/{mês} -Gasoleo {nome do mês} {ano}/1 -Gasoleo {ano}.xlsx`.
- `Registo Diários/Registo de AdBlue Diario/Adblue {ano}/{mês} registo de AdBlue {nome do mês} {ano}.xlsx`.

O número do mês não tem zero inicial. Os nomes dos meses são portugueses.

## Origem

A folha ativa deve ter um cabeçalho `Article` e as seguintes colunas fixas (numeração Excel):

| Coluna | Campo |
| --- | --- |
| B | Data e hora |
| L | Quantidade |
| W | Veículo |
| X | Quilometragem |

O processamento reconhece os valores de artigo `Diesel` e `AdBlue` e utiliza os primeiros oito caracteres do veículo.

## Destinos

Gasóleo: data em B4, registos a partir da linha 7; AdBlue: data em B2, registos a partir da linha 5. As colunas A, D, E e F recebem os campos de data, matrícula, quilometragem e quantidade. O gasóleo também utiliza G e H para detalhes. As linhas 30–35 e 59–64 são reservadas. A aplicação utiliza as folhas ativas; os modelos devem existir previamente.

Não alteres o formato dos modelos sem rever o código. Valida sempre com ficheiros fictícios antes de escrever nos registos de produção.
