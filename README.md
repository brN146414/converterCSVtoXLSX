# csv-para-xlsx

Converte um extrato CSV do Nubank (colunas `date`, `title`, `amount`) para
uma planilha `.xlsx` já formatada para cálculos, separando os gastos por
pessoa automaticamente.

## O que ele faz

- Separa **Data**, **Título** e **Valor** em colunas próprias, com o valor
  já em formato numérico (dá pra somar, filtrar, fazer gráfico direto).
- Classifica cada compra numa pessoa (dono da fatura, ou outra pessoa),
  usando regras automáticas (`config.py`) e/ou tags manuais `[nome]` no
  título da compra.
- Identifica e cancela automaticamente pares de **estorno + compra
  original**, e remove **pagamentos recebidos** da soma.
- Gera um resumo com o total de cada pessoa, mais uma aba separada por
  pessoa e uma aba "Excluídos" mostrando o que foi removido e por quê.

## Instalação

Requer Python 3.9+. No terminal (pode ser o terminal integrado do VS Code):

```bash
pip install git+https://github.com/SEU_USUARIO/csv-para-xlsx.git
```

Depois disso, o comando `csv-para-xlsx` fica disponível em qualquer pasta.

Se preferir clonar o repositório em vez de instalar direto do GitHub:

```bash
git clone https://github.com/SEU_USUARIO/csv-para-xlsx.git
cd csv-para-xlsx
pip install -e .
```

## Uso

```bash
csv-para-xlsx fatura.csv
```

Isso gera `fatura.xlsx` na mesma pasta. Para escolher o nome de saída:

```bash
csv-para-xlsx fatura.csv fatura_separada.xlsx
```

Para sobrescrever quem é o dono padrão só nessa execução:

```bash
csv-para-xlsx fatura.csv --dono bruno
```

## Configurando seus nomes (config.py)

Na primeira vez que rodar numa pasta, o programa cria um `config.py` de
exemplo ali mesmo. Edite-o com um editor de texto qualquer (não precisa de
Excel):

```python
DONO_PADRAO = "bruno"

REGRAS = {
    "netflix": "flavio",
    "spotify": "flavio",
    "disney": "flavio",
}
```

- `DONO_PADRAO`: quem recebe as compras que não batem em nenhuma regra e
  não têm tag manual.
- `REGRAS`: palavra-chave (em minúsculas) → pessoa. Qualquer título que
  contenha essa palavra cai automaticamente nessa pessoa.

Para casos avulsos, sem padrão fixo, marque a compra direto no app do
banco com uma tag entre colchetes no título:

```
Salão de Beleza [lethicia]
```

A tag manual sempre tem prioridade sobre as regras do `config.py`.

> O `config.py` é pessoal (tem nomes e hábitos de consumo de cada
> família) — o `.gitignore` deste projeto já o exclui do controle de
> versão, então cada pessoa mantém o seu localmente, sem subir pro
> GitHub.
