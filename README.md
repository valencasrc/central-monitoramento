# Central de Monitoramento

[**Abrir a Central**](https://valencasrc.github.io/central-monitoramento/) · [**Testar os informes de 04/12**](https://valencasrc.github.io/central-monitoramento/informes-rpa/?exemplo=1) · [**Baixar a planilha de exemplo**](https://valencasrc.github.io/central-monitoramento/exemplos/planilha-geral.xlsx)

A Central transforma registros de coleta urbana em painéis, mapas e relatórios diários. A supervisão pode cruzar viagens com ordens de serviço (O.S.), revisar as ocorrências e gerar um informe para cada Região Político-Administrativa (RPA).

A demonstração abre sem login. As equipes, as vias e os registros são fictícios.

[![Em 04/12/2026, 13 ocorrências da amostra geram 7 linhas e 6 arquivos Excel. A RPA 5 tem duas linhas.](docs/informes.svg)](https://valencasrc.github.io/central-monitoramento/informes-rpa/?exemplo=1)

## Experimente a rotina de supervisão

1. Abra [o exemplo de 4 de dezembro](https://valencasrc.github.io/central-monitoramento/informes-rpa/?exemplo=1). O sistema já seleciona a data e carrega a planilha.
2. Localize a **RPA 5**. Na O.S. **90023**, os itens 1 e 2 têm a mesma ocorrência e entram juntos em uma linha. O item 4 tem outro motivo e fica em uma linha própria.
3. Confira os campos de execução e observações. Se quiser testar a edição, ajuste uma linha antes de exportar.
4. Clique em **Baixar as 6 RPAs em ZIP**. Cada arquivo mantém a altura das linhas de dados em **32,25 pontos**. O texto completo fica na célula mesmo quando uma observação longa ultrapassa a área visível.

As alterações da revisão ficam na aba aberta. Baixe o resultado antes de atualizar a página ou trocar a planilha.

## Os sete módulos

| Módulo | O que dá para conferir na amostra |
| --- | --- |
| [Operação](https://valencasrc.github.io/central-monitoramento/operacao/) | 126 viagens, 504 itens previstos, 287.743 kg e os indicadores de uso do PLUG |
| [Supervisão](https://valencasrc.github.io/central-monitoramento/dashboard/) | Filtros por responsável, veículo, turno, rota e região, além dos rankings e das respostas às paradas fora de rota |
| [Mapa operacional](https://valencasrc.github.io/central-monitoramento/mapa-operacional/) | 14 vias com coordenadas ilustrativas e marcadores por tipo de ocorrência |
| [Relatório diário](https://valencasrc.github.io/central-monitoramento/relatorio/) | Resumo do dia em Word, com 6 ordens e 24 itens previstos em 04/12 |
| [Informes por RPA](https://valencasrc.github.io/central-monitoramento/informes-rpa/) | Agrupamento dos itens, revisão de pendências e exportação por região ou em lote |
| [Performance dos monitores](https://valencasrc.github.io/central-monitoramento/ranking-monitores/) | 63 avaliações, médias e evolução da pontuação de três monitores |
| [Premiação](https://valencasrc.github.io/central-monitoramento/premiacao-residuos/) | Simulação para seis integrantes da equipe operacional e uma supervisão, com fórmulas no Excel |

Nos painéis, no mapa e na premiação, selecione **Dezembro** e clique em **Carregar seleção**. No relatório diário, escolha **Usar exemplo**. No ranking, escolha **Carregar exemplo**.

## Como os dados viram indicadores

A [planilha de demonstração](exemplos/planilha-geral.xlsx) cobre 21 dias. A aba `PESO_DIARIO` reúne as viagens e os pesos. A aba `REVISÃO_VIAGENS` registra os itens e as ocorrências. O relatório também lê `PARA_DESVIO`, e o ranking usa a aba mensal `Dezembro`.

- **Consolidação.** Ao combinar arquivos, o [motor de dados](shared/data-engine.js) identifica viagens por data e ticket. Sem ticket válido, usa data, O.S., placa e horário de descarga. Na revisão, prevalece o grupo do último arquivo para a mesma data, O.S. e placa. A consolidação preserva repetições dentro de um mesmo arquivo.
- **Itens previstos.** Desvios, apoios e paradas fora de rota ficam no histórico de ocorrências. Ao excluí-los da contagem de itens, os 546 registros de revisão da amostra correspondem a 504 itens previstos.
- **Uso do PLUG.** A taxa é `SIM / (SIM + NÃO)`. O painel mostra os registros sem resposta separadamente.
- **Informes.** O [agrupamento](informes-rpa/engine.js) usa a sequência completa de itens para separar ordens. Depois considera região, fiscal, motivo e observação. Casos ambíguos ficam para conferência antes do download.

## Execução local

O projeto usa HTML, CSS e JavaScript sem etapa de compilação. Com Python 3 instalado, execute os comandos abaixo e abra [localhost na porta 8080](http://127.0.0.1:8080/).

```sh
git clone https://github.com/valencasrc/central-monitoramento.git
cd central-monitoramento
python -m http.server 8080 --bind 127.0.0.1
```

Para rodar os [testes](tests/) com Node.js 24 ou superior, execute `npm test`. A suíte usa o executor nativo do Node.js e dispensa instalação de pacotes.

## Arquitetura e publicação

- Os painéis usam SheetJS, Chart.js e ExcelJS. O mapa usa Leaflet e OpenStreetMap. O relatório monta o arquivo DOCX com JSZip. Esses módulos carregam bibliotecas externas e precisam de conexão.
- O [leitor de informes](informes-rpa/reader.js) abre o XLSX em blocos com as APIs do navegador. O [exportador](informes-rpa/excel.js) gera XML e empacota os arquivos diretamente na aba.
- O GitHub Pages publica a raiz da branch `main`. Os caminhos relativos permitem abrir os módulos no subdiretório `/central-monitoramento/`.

**Privacidade.** Use a amostra ou arquivos sem dados pessoais. A Central processa o Excel no navegador. O mapa já conhece os 14 pontos de demonstração. Para outras vias, a busca opcional envia os nomes das ruas ao Nominatim após confirmação e guarda os resultados no navegador. Todas as configurações versionadas são públicas.

---

Projeto de [Lucas Valença](https://github.com/valencasrc).
