# fgts-check

Automação em Python que lê planilhas Excel de controle de **FGTS**, consolida os lançamentos numa base única e aponta **pagamentos em duplicidade**, mostrando o funcionário, a competência (mês) e quantas vezes a falha ocorreu.

## Funcionalidades

- **Leitura automática** de todos os arquivos Excel da pasta `entrada/` (todas as abas, todos os blocos de funcionários).
- **Inserção só do que é novo:** se a planilha não mudou desde a última execução, ela é ignorada; se mudou, entram apenas os lançamentos novos e saem os que foram apagados ou corrigidos na origem. Rodar o script várias vezes não duplica a base.
- **Detecção de duplicidade:** mesmo funcionário + mesma competência lançado mais de uma vez, seja na mesma aba, em abas de anos diferentes ou em arquivos diferentes.
- **Localização exata** de cada lançamento repetido (aba e linha da planilha original).
- **Alertas** para competências fora do ano da aba (ex.: `dez/25` na aba `FGTS 2026`) e para linhas com competência inválida.
- **Relatório em Excel** formatado, com as linhas duplicadas destacadas em vermelho.

## Layout de planilha suportado

Uma aba por ano (ex.: `FGTS 2025`, `FGTS 2026`) e um bloco por funcionário. O cabeçalho pode se repetir a cada bloco:

| FUNCIONÁRIO | ADMISSÃO | FGTS | VALOR DEVIDO | DATA DE RECOLHIMENTO |
|---|---|---|---|---|
| Ana Paula Ferreira | 01/03/2019 | jan/26 | R$ 179,43 | 07/02/2026 |
| Ana Paula Ferreira | | fev/26 | R$ 179,43 | 07/03/2026 |
| Ana Paula Ferreira | | mar/26 | | |

- A coluna **FGTS** é a competência. São aceitos `jan/26`, `01/2026`, `202601`, datas do Excel etc.
- Meses sem valor e sem data de recolhimento são ignorados, porque ainda não houve lançamento.
- Também funcionam planilhas "planas" (um cabeçalho só) e cabeçalhos com outros nomes, como *Colaborador*, *Competência*, *Mês/Ano* ou *Valor Recolhido*. Colunas de **CPF** e **Matrícula** são usadas automaticamente quando existem.

## Instalação

Requer **Python 3.10+**. No Windows, instale pelo [python.org](https://www.python.org/downloads/) marcando **"Add python.exe to PATH"**. Esse instalador já inclui o que a janela precisa (tkinter) e faz os arquivos `.py`/`.pyw` abrirem com duplo clique.

```bash
git clone https://github.com/gabbrielnagano/fgts-check.git
cd fgts-check
pip install -r requirements.txt
```

## Como usar

### Pela janela (recomendado)

1. Coloque as planilhas de FGTS na pasta `entrada/`.
2. Dê dois cliques em **`Verificar FGTS.pyw`**.
3. Clique em **Verificar duplicidades**. O resultado aparece na janela, com o resumo em destaque.
4. Clique em **Abrir relatório** para ver o `base_fgts.xlsx` completo.

Pela janela também dá para escolher outra pasta de entrada (**Alterar…**) e abrir a pasta atual (**Abrir pasta**).

### Pelo terminal

```bash
python fgts_automacao.py
```

> Feche o `base_fgts.xlsx` no Excel antes de rodar novamente. Com o arquivo aberto, o Windows não deixa salvar.

### Se o Windows bloquear a abertura

O Windows marca arquivos baixados da internet (ZIP do GitHub, anexo de e-mail etc.) e pode bloquear a abertura deles. Para evitar:

- **Baixe com `git clone`** (como em [Instalação](#instalação)). Arquivos clonados não recebem essa marca.
- **Ou desbloqueie o ZIP antes de extrair:** clique com o botão direito no `.zip` → **Propriedades** → marque **Desbloquear** → **OK**. Depois extraia normalmente.
- **Se aparecer "O Windows protegeu o computador":** clique em **Mais informações** → **Executar assim mesmo**.
- **Se a mensagem disser "bloqueado pelo administrador":** é uma política da empresa. Peça liberação à TI ou rode pelo terminal (`python fgts_automacao.py`).

### Pastas e arquivos personalizados

```bash
python fgts_automacao.py --entrada "C:/RH/FGTS/entrada" --base "C:/RH/FGTS/base_fgts.xlsx"
```

## Relatório gerado (`base_fgts.xlsx`)

| Aba | Conteúdo |
|---|---|
| **Base** | Todos os lançamentos consolidados, com as duplicidades destacadas em vermelho |
| **Duplicidades** | Funcionário, competência, nº de lançamentos, nº de falhas (lançamentos a mais), valor total, valor pago a mais, datas de recolhimento e onde cada lançamento está (aba / linha) |
| **Resumo por Funcionário** | Total de falhas, meses afetados e valor pago a mais por funcionário |
| **Arquivos Processados** | Histórico de importações: data, lançamentos lidos, novos inseridos e removidos/alterados |

Exemplo de saída (na janela ou no terminal):

```
- controle_fgts_exemplo.xlsx: 30 lançamento(s) lidos, 30 novo(s) inserido(s)
    [atenção] aba 'FGTS 2026': 1 lançamento(s) com competência de outro ano

DUPLICIDADES: 2 falha(s) em 2 competência(s) de 2 funcionário(s)

                 Nome Competência  Qtd. Lançamentos  Qtd. Falhas (lançamentos a mais)          Onde está (aba / linha)
BEATRIZ ALMEIDA COSTA     12/2025                 2                                 1 FGTS 2025 / L28, FGTS 2026 / L45
 CARLOS EDUARDO RAMOS     01/2026                 2                                 1 FGTS 2026 / L17, FGTS 2026 / L29
```

## Testando com dados de exemplo

A pasta `exemplos/` traz uma planilha **fictícia** com duas duplicidades propositais e o relatório que ela gera:

```bash
python exemplos/gerar_planilha_exemplo.py        # recria exemplos/controle_fgts_exemplo.xlsx
cp exemplos/controle_fgts_exemplo.xlsx entrada/   # no Windows: copy exemplos\controle_fgts_exemplo.xlsx entrada\
python fgts_automacao.py
```

## Configuração

No início de `fgts_automacao.py`:

| Parâmetro | Função |
|---|---|
| `CRITERIO_LANCAMENTO` | `"valor_ou_data"` (padrão): a linha conta como lançamento se tiver valor **ou** data de recolhimento. `"data"`: só conta se tiver data de recolhimento (pagamento efetivado). |
| `SINONIMOS` | Nomes de cabeçalho reconhecidos para cada campo. Se a sua planilha usar outro nome de coluna, acrescente-o na lista correspondente. |
| `PASTA_ENTRADA_PADRAO` / `ARQUIVO_BASE_PADRAO` | Pasta de entrada e arquivo de saída padrão. |

## Regras de duplicidade

- O funcionário é identificado por **CPF**, se houver; senão, pela **matrícula**; senão, pelo **nome** (sem diferenciar maiúsculas, acentos e espaços extras).
- **Falhas** = lançamentos a mais na mesma competência (2 lançamentos = 1 falha).
- **Valor pago a mais** = soma dos lançamentos menos o de menor valor (considerado o pagamento correto).

## Limitações

- Quando a identificação é feita pelo nome, grafias diferentes da mesma pessoa (ex.: "José Miguel" e "Jose Miguel S. Neto") são tratadas como funcionários distintos.
- A sincronização é feita pelo **nome do arquivo**. Duas cópias do mesmo controle com nomes diferentes na pasta `entrada/` geram duplicidades falsas.

## Privacidade

O `.gitignore` impede o envio de qualquer planilha da pasta `entrada/` e do `base_fgts.xlsx`, porque eles contêm dados pessoais de funcionários (LGPD). Somente os arquivos fictícios de `exemplos/` são versionados.

## Estrutura

```
fgts-check/
├── fgts_automacao.py            # script principal (lógica e linha de comando)
├── Verificar FGTS.pyw           # janela para rodar com duplo clique
├── requirements.txt
├── entrada/                     # coloque aqui as planilhas (ignoradas pelo git)
└── exemplos/
    ├── gerar_planilha_exemplo.py
    ├── controle_fgts_exemplo.xlsx
    └── resultado_exemplo.xlsx
```
