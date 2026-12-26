# Case Novo Ambiente: tabela de preço de fornecedor (PDF) para planilha

Protótipo do case prático da vaga de Analista de IA e Automação de Processos. Lê o PDF de exemplo (tabela nº 27 da Oficina Modelo Móveis, documento fictício enviado pela Novo Ambiente) e gera uma planilha com produto, variação e preço.

## Como funciona
1. **Texto nativo** (pdfplumber + regex) nas páginas de tabela regular. Sem IA. Resolve as páginas 2 e 3.
2. **Páginas em cartão ou escaneadas** (páginas 4 e 5): leitura por modelo de visão, em JSON com esquema fixo (`extracao_visao.json`).
3. **Regras do documento**: a caixa "Correções desta edição" vale sobre o valor impresso; promoção com data vira duas linhas com vigência.
4. **Validação determinística**: ordem das grades, erro de dígito (fator 10 entre vizinhos), formato de preço, item sem preço.
5. **Fila de revisão humana**: só as exceções, com valor lido, motivo e sugestão. Nada vai a um sistema sem aprovação.

## Resultado no PDF de exemplo
105 linhas: 96 OK, 1 REVISAR (JAT-02 Grade 2, R$ 1.389,00; sugestão 13.890,00), 1 CORRIGIDO (CAM-01 couro, 7.940,00), 2 promoção (ALE-65), 1 sai de linha (QUA-45 Travertino), 2 sob consulta, 2 indisponível. 4 itens vão à fila de revisão humana.

## Limites, ditos com clareza
- A leitura das páginas 4 e 5 (visão) foi feita por um modelo com o PDF aberto e gravada em `extracao_visao.json`. A chamada automática por API com esquema fixo é o próximo passo e não está neste protótipo.
- A validação por vizinhos não detecta erro na primeira ou na última coluna de uma linha. A comparação com a tabela anterior cobre isso e está no plano.
- Não há gabarito conferido à mão nem medição de acerto ainda; o plano coloca isso na semana 1.

## Rodar
```
pip install pdfplumber openpyxl
python3 extrair_precos.py tabela.pdf saida.xlsx
```
`tabela.pdf` é o PDF recebido no case (não incluído aqui). `extracao_visao.json` precisa estar na mesma pasta do script.

## Arquivos
- `extrair_precos.py`: o protótipo.
- `extracao_visao.json`: leitura das páginas 4 e 5 e as regras do documento.
- `precos_oficina_modelo_tabela27.xlsx`: planilha gerada (abas Preços, Fila de revisão humana e Regras do documento).
- `Apresentacao_Case_NovoAmbiente_ArthurCandido.pdf`: discovery, desenho da solução, produção com qualidade, estimativa de ganho e resultado.
