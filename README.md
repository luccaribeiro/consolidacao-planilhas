# Consolidação de planilhas: várias filiais, um relatório confiável

**Problema:** todo mês cada filial manda a sua planilha de vendas, cada uma num formato: colunas com nomes diferentes, datas em três padrões, valores ora em número, ora em texto ("R$ 1.234,56"). Alguém passa horas copiando e colando, e ninguém sabe se o total final está certo.

**Solução:** uma automação que lê a pasta inteira, reconhece cada layout, padroniza datas, valores e textos, remove duplicados com uma regra clara e gera uma única planilha Excel. O que não pôde ser aproveitado não some: vai para uma aba própria, com arquivo, linha e motivo.

**Resultado:** na demonstração, 18 arquivos em 4 layouts diferentes (1.610 linhas) são consolidados em cerca de 1 segundo. Cada linha lida termina em exatamente um lugar: válida, duplicada ou com problema. Se as contas não fecharem, o programa para com erro em vez de entregar um total errado.

![Demonstração: 18 planilhas em formatos diferentes viram um único Excel](docs/demo.gif)

[Ver o vídeo completo](docs/demo.mp4).

A rede de lojas, as filiais e todos os dados são fictícios.

## O que a planilha mostra

`output/consolidado.xlsx`, com cabeçalho congelado, filtro em todas as abas, datas em dd/mm/aaaa e valores em R$:

| Aba | Conteúdo |
|---|---|
| **Resumo** | Pedidos e faturamento por filial e por mês, com total geral |
| **Consolidado** | Todas as vendas válidas, já padronizadas, com o arquivo e a linha de origem |
| **Problemas** | Cada linha descartada: arquivo, linha, coluna, valor original e motivo (data inválida, valor não numérico, campo obrigatório vazio, duplicado) |
| **Arquivos** | Cada arquivo lido, com status e linhas lidas, válidas, duplicadas e com problema |

| Resumo | Problemas |
|---|---|
| ![Aba Resumo](docs/resumo.png) | ![Aba Problemas](docs/problemas.png) |

Imagens montadas com os dados reais da demo, para facilitar a leitura.

## Por que é confiável

- **Nada é descartado em silêncio.** Linhas com erro, duplicados e arquivos ilegíveis aparecem na aba Problemas.
- **As contas fecham.** Em cada arquivo e no total: linhas lidas = válidas + duplicadas + com problema. Se não fechar, o programa falha com uma mensagem clara.
- **Duplicado tem regra explícita:** número do pedido + filial. Duas vendas iguais com pedidos diferentes são mantidas; o pedido 1050 da filial Centro e o 1050 da filial Norte também. Fica a primeira ocorrência, e a cópia removida aponta para onde está a original. Se a cópia tiver valores diferentes da original, o motivo pede conferência.
- **Um arquivo ruim não derruba os outros.** Arquivo corrompido, sem cabeçalho ou sem coluna obrigatória é registrado na aba Arquivos, e o resto é processado normalmente.
- **Os arquivos de entrada nunca são alterados**, e rodar duas vezes gera o mesmo resultado.
- **Log** de cada execução em `logs/consolidador.log`, com resumo no terminal.

## O que ele entende

- **Cabeçalho em qualquer lugar** das 20 primeiras linhas, mesmo com título ou linhas em branco acima.
- **Nomes de coluna diferentes:** "Nº Pedido", "Cod Venda" e "Num Pedido" viram `pedido`. A comparação ignora maiúsculas, acentos e espaços. O mapa fica em [`colunas.toml`](colunas.toml) e pode ser editado sem mexer no código.
- **Datas:** dd/mm/aaaa, dd/mm/aa, aaaa-mm-dd, aaaammdd (texto ou número, como `20261005`) e data nativa do Excel (inclusive a que chega como número de série). Qualquer outro número vai para a aba Problemas como data inválida.
- **Valores:** `R$ 1.234,56`, `1234,56`, `1234.56`, `1,234.56` e número.
- **Textos:** espaços sobrando e maiúsculas/minúsculas ("  ANA SOUZA " vira "Ana Souza"). Caracteres de controle, que o formato .xlsx não aceita, são removidos. Texto que começa com `=` é gravado como texto, nunca como fórmula.
- **Arquivos:** `.xlsx` e `.csv` com `;`, `,` ou tabulação, em UTF-8 ou Windows-1252 (padrão do Excel em português). Do `.xlsx` só a primeira aba é lida; outras abas com dados são registradas na aba Problemas e no log, sem entrar nas contas.
- **Filial:** vem da coluna da planilha ou, se ela não existir, do nome do arquivo (`centro_2026-10.xlsx` vira "Centro").

Colunas obrigatórias: pedido, data e valor. Opcionais: filial, produto, quantidade e vendedor. Linhas totalmente em branco são ignoradas e não contam como lidas.

## Como rodar

Requer Python 3.11+.

```bash
python -m venv .venv
.venv\Scripts\activate          # Linux/Mac: source .venv/bin/activate
pip install -r requirements.txt

python -m consolidador --demo
```

O modo `--demo` gera em `entrada_demo/` as planilhas de 6 filiais × 3 meses, em 4 layouts (título acima do cabeçalho, tudo em texto, CSV com `;`, datas misturadas), com duplicados, datas inválidas, valores em texto, campos vazios e um arquivo sem a coluna de valor. Depois consolida tudo em `output/consolidado.xlsx`. Os dados são gerados com semente fixa, então o resultado é sempre o mesmo.

Com as planilhas de verdade:

```bash
python -m consolidador --entrada "C:\Vendas\Novembro" --saida "C:\Vendas\consolidado_novembro.xlsx"
```

## Adaptando para um cliente real

1. Rodar uma vez com as planilhas do cliente e olhar a aba **Arquivos**: um layout não reconhecido aparece como "Cabeçalho não encontrado" ou "Sem coluna obrigatória".
2. Acrescentar os nomes de coluna dele em `colunas.toml`.
3. Se o negócio tiver outra regra (outra chave de duplicado, valor negativo permitido para devoluções, outras colunas), o ajuste fica concentrado em `consolidador/consolidation.py`.

```
consolidador/
  reader.py         lê .xlsx/.csv, encontra o cabeçalho e mapeia as colunas
  consolidation.py  converte e valida, remove duplicados, confere as contas e monta as abas
  writer.py         gera o Excel formatado
  demo_data.py      gera as planilhas fictícias do modo --demo
  __main__.py       linha de comando, log e resumo
colunas.toml        mapa de nomes de coluna
tests/              testes das conversões, do mapeamento, dos duplicados e das contas (pytest)
```

Testes: `pip install -r requirements-dev.txt` e `pytest`.
