"""
Conversor de extrato CSV (Nubank) para XLSX, com separação automática de
gastos por pessoa (por tag manual OU por regra automática) e conciliação
automática de estornos.

Este script é genérico: não tem nenhum nome de pessoa fixo no código
principal. Cada usuário configura os próprios nomes em um arquivo
"config.py" separado (texto puro, sem Excel/CSV envolvido) — então dá
pra usar o mesmo script (ex: clonado de um repositório git) com
famílias/nomes diferentes, editando só o config.py.

DUAS formas de uma compra ser atribuída a uma pessoa que não é o dono:

  1) Regra automática (recomendado para gastos fixos/recorrentes, tipo
     assinaturas): edite o arquivo "config.py" (fica na mesma pasta do
     script) e preencha o dicionário REGRAS. Exemplo:

         DONO_PADRAO = "bruno"
         REGRAS = {
             "netflix": "flavio",
             "spotify": "flavio",
             "disney": "flavio",
         }

     Qualquer título do extrato que CONTENHA essa palavra (não diferencia
     maiúsculas/minúsculas) já cai automaticamente na pessoa indicada.

  2) Tag manual [nome] no título (para casos avulsos, sem padrão fixo):

         Panificadora Morais [flavio]
         Salão de Beleza [lethicia]

     A tag manual tem prioridade sobre a regra automática, caso as duas
     bater ao mesmo tempo. Qualquer nome dentro dos colchetes é aceito —
     não precisa estar cadastrado em lugar nenhum.

  A lista de pessoas (para as colunas de totais e as abas por pessoa) é
  detectada automaticamente: é a união de todos os nomes do REGRAS do
  config.py com todos os nomes usados em tags [nome] dentro do CSV.

  Compras sem regra e sem tag caem automaticamente no "dono" da fatura
  (DONO_PADRAO no config.py, ou --dono na linha de comando).

O programa:
    - Lê o CSV (colunas: date, title, amount).
    - Classifica cada linha em uma pessoa via config.py e/ou tag [nome].
    - Identifica linhas de "Estorno" e procura a compra original de valor
      oposto (mesmo valor, sinal contrário) para CANCELAR os dois — nem a
      compra nem o estorno entram na soma final.
    - Identifica linhas de "Pagamento recebido" (pagamento da fatura) e as
      remove da soma, pois não são gastos.
    - Gera uma aba "Extrato" com o que sobrou + coluna "Pessoa" + um
      resumo no topo (colunas G, H, I...) com o total de cada pessoa.
    - Gera uma aba extra para cada pessoa, só com as linhas dela e o
      subtotal.
    - Gera uma aba "Excluídos" listando tudo que foi removido e o motivo,
      para você conferir que nada foi cancelado errado.

Uso:
    python csv_para_xlsx.py entrada.csv [saida.xlsx] [--dono NOME]

    --dono NOME   Sobrescreve o DONO_PADRAO do config.py só nessa execução.

Exemplos:
    python csv_para_xlsx.py fatura.csv
    python csv_para_xlsx.py fatura.csv fatura_separada.xlsx --dono bruno

Na primeira vez que rodar, se "config.py" não existir na mesma pasta do
script, ele é criado automaticamente com um modelo comentado para você
preencher com seus próprios nomes e palavras-chave.
"""

import argparse
import csv
import importlib.util
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

PADRAO_TAG = re.compile(r"\[\s*([^\[\]]+?)\s*\]")

NOME_ARQUIVO_CONFIG = "config.py"

CONFIG_EXEMPLO = '''"""
Configuracao pessoal do conversor de fatura.
Edite este arquivo direto com um editor de texto (Bloco de Notas, VS Code,
nano, etc.) - nao precisa abrir Excel nem CSV para nada.
"""

# Nome de quem e o dono padrao da fatura: quem recebe as compras que nao
# tem regra nem tag [nome]. Pode ser sobrescrito na hora de rodar o
# script com --dono NOME.
DONO_PADRAO = "eu"

# Regras automaticas de classificacao: palavra-chave (em minusculas) ->
# nome da pessoa. Qualquer titulo de compra que CONTENHA essa palavra e
# atribuido automaticamente a essa pessoa, sem precisar de tag manual.
#
# Exemplo (apague os # e troque pelos seus proprios nomes):
# REGRAS = {
#     "netflix": "maria",
#     "spotify": "joao",
#     "disney": "joao",
# }
REGRAS = {
}
'''


def carregar_config(caminho_config: Path):
    """Importa config.py como modulo Python. Cria um modelo se nao
    existir ainda. Devolve (dono_padrao, lista_de_regras)."""
    if not caminho_config.exists():
        caminho_config.write_text(CONFIG_EXEMPLO, encoding="utf-8")
        print(f'Arquivo "{caminho_config.name}" nao existia - criei um modelo em: {caminho_config}')
        print("Edite esse arquivo (DONO_PADRAO e REGRAS) antes de usar as regras automaticas.")

    spec = importlib.util.spec_from_file_location("config_usuario", caminho_config)
    config = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(config)

    dono_padrao = str(getattr(config, "DONO_PADRAO", "eu")).strip().lower() or "eu"
    regras_dict = getattr(config, "REGRAS", {}) or {}
    regras = [
        (str(palavra).strip().lower(), str(pessoa).strip().lower())
        for palavra, pessoa in regras_dict.items()
        if str(palavra).strip() and str(pessoa).strip()
    ]
    return dono_padrao, regras


def classificar_por_regra(titulo: str, regras: list):
    """Procura a primeira palavra-chave de regras.csv contida no titulo.
    Devolve o nome da pessoa, ou None se nenhuma regra bater."""
    titulo_lower = titulo.lower()
    for palavra, pessoa in regras:
        if palavra in titulo_lower:
            return pessoa
    return None


def parse_valor_brl(valor_str: str) -> float:
    limpo = valor_str.strip()
    negativo = limpo.startswith("-")
    limpo = limpo.lstrip("-").strip()
    limpo = limpo.replace(".", "").replace(",", ".")
    numero = float(limpo)
    return -numero if negativo else numero


def parse_data(data_str: str):
    data_str = data_str.strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(data_str, fmt).date()
        except ValueError:
            continue
    return data_str


def extrair_pessoa_e_titulo(titulo_original: str, regras: list, pessoa_padrao: str):
    """Procura uma tag [nome] no titulo (tem prioridade, qualquer nome e
    aceito). Se nao achar, tenta bater com alguma palavra-chave de
    regras.csv. Se nada bater, usa a pessoa padrao (dono da fatura).
    Devolve (pessoa, titulo_sem_tag)."""
    match = PADRAO_TAG.search(titulo_original)
    if match:
        nome = match.group(1).strip().lower()
        titulo_limpo = PADRAO_TAG.sub("", titulo_original).strip()
        titulo_limpo = re.sub(r"\s{2,}", " ", titulo_limpo)
        return nome, titulo_limpo

    titulo_limpo = titulo_original.strip()
    pessoa_por_regra = classificar_por_regra(titulo_limpo, regras)
    if pessoa_por_regra:
        return pessoa_por_regra, titulo_limpo

    return pessoa_padrao, titulo_limpo


def estilo_cabecalho(cel):
    cel.font = Font(name="Arial", bold=True, color="FFFFFF")
    cel.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    cel.alignment = Alignment(horizontal="center")


def eh_pagamento_recebido(titulo: str) -> bool:
    return "pagamento recebido" in titulo.lower()


def eh_estorno(titulo: str) -> bool:
    return "estorno" in titulo.lower()


def conciliar_estornos_e_pagamentos(registros):
    """Recebe lista de dicts {data, titulo, valor, pessoa}.
    Devolve (mantidos, excluidos), onde excluidos e lista de (registro, motivo)."""
    usados = set()
    excluidos = []

    for i, r in enumerate(registros):
        if eh_pagamento_recebido(r["titulo"]):
            usados.add(i)
            excluidos.append((r, "Pagamento recebido (nao e gasto)"))

    for i, r in enumerate(registros):
        if i in usados or not eh_estorno(r["titulo"]):
            continue
        valor_estorno = r["valor"]
        candidatos = []
        for j, r2 in enumerate(registros):
            if j == i or j in usados:
                continue
            if abs(r2["valor"] + valor_estorno) < 0.005:
                try:
                    distancia_dias = abs((r2["data"] - r["data"]).days)
                except TypeError:
                    distancia_dias = 9999
                candidatos.append((distancia_dias, j))
        if candidatos:
            candidatos.sort(key=lambda x: x[0])
            j = candidatos[0][1]
            usados.add(i)
            usados.add(j)
            excluidos.append((r, f'Estorno conciliado com "{registros[j]["titulo"]}"'))
            excluidos.append((registros[j], f'Compra estornada (conciliada com "{r["titulo"]}")'))
        else:
            print(
                f'Aviso: estorno "{r["titulo"]}" ({valor_estorno:.2f}) nao encontrou '
                f'compra correspondente para cancelar - foi mantido na planilha.'
            )

    mantidos = [r for i, r in enumerate(registros) if i not in usados]
    return mantidos, excluidos


def nome_aba_valido(nome: str) -> str:
    """Remove caracteres invalidos para nome de aba do Excel e limita a 31 chars."""
    limpo = re.sub(r'[\[\]:\\/?*]', "", nome)
    return limpo[:31] if limpo else "Sem nome"


def converter(caminho_csv: str, caminho_xlsx: str, dono_cli: str = None) -> None:
    # Usa a pasta atual de onde o comando foi rodado (não a pasta do
    # pacote instalado), assim o config.py fica junto dos seus CSVs.
    caminho_config = Path.cwd() / NOME_ARQUIVO_CONFIG
    dono_padrao_config, regras = carregar_config(caminho_config)
    pessoa_padrao = (dono_cli or dono_padrao_config).strip().lower() or "eu"

    with open(caminho_csv, newline="", encoding="utf-8") as f:
        leitor = csv.DictReader(f)
        registros_brutos = []
        for linha in leitor:
            data = parse_data(linha["date"])
            pessoa, titulo = extrair_pessoa_e_titulo(linha["title"].strip(), regras, pessoa_padrao)
            valor = parse_valor_brl(linha["amount"])
            registros_brutos.append({"data": data, "titulo": titulo, "valor": valor, "pessoa": pessoa})

    mantidos, excluidos = conciliar_estornos_e_pagamentos(registros_brutos)
    registros = [(r["data"], r["titulo"], r["valor"], r["pessoa"]) for r in mantidos]

    outras_pessoas = sorted({p for _, _, _, p in registros if p != pessoa_padrao})
    todas_pessoas = [pessoa_padrao] + outras_pessoas

    wb = Workbook()

    ws = wb.active
    ws.title = "Extrato"
    cabecalho = ["Data", "Titulo", "Valor", "Pessoa"]
    for col, txt in enumerate(cabecalho, start=1):
        estilo_cabecalho(ws.cell(row=1, column=col, value=txt))

    fonte = Font(name="Arial")
    linha_atual = 2
    for data, titulo, valor, pessoa in registros:
        c1 = ws.cell(row=linha_atual, column=1, value=data)
        c1.number_format = "DD/MM/YYYY"
        c1.font = fonte

        c2 = ws.cell(row=linha_atual, column=2, value=titulo)
        c2.font = fonte

        c3 = ws.cell(row=linha_atual, column=3, value=valor)
        c3.number_format = '#,##0.00;[RED]-#,##0.00'
        c3.font = fonte

        c4 = ws.cell(row=linha_atual, column=4, value=pessoa.capitalize())
        c4.font = fonte

        linha_atual += 1

    ultima_linha_dados = linha_atual - 1

    coluna_inicial_resumo = 7  # G
    for i, pessoa in enumerate(todas_pessoas):
        col = coluna_inicial_resumo + i
        c_nome = ws.cell(row=1, column=col, value=pessoa.capitalize())
        estilo_cabecalho(c_nome)

        formula = f'=SUMIF(D:D,"{pessoa.capitalize()}",C:C)'
        c_total = ws.cell(row=2, column=col, value=formula)
        c_total.number_format = '#,##0.00;[RED]-#,##0.00'
        c_total.font = Font(name="Arial", bold=True)
        c_total.alignment = Alignment(horizontal="center")

        ws.column_dimensions[get_column_letter(col)].width = 12

    col_geral = coluna_inicial_resumo + len(todas_pessoas)
    c_nome_geral = ws.cell(row=1, column=col_geral, value="Geral")
    estilo_cabecalho(c_nome_geral)
    c_total_geral = ws.cell(row=2, column=col_geral, value=f"=SUM(C2:C{ultima_linha_dados})")
    c_total_geral.number_format = '#,##0.00;[RED]-#,##0.00'
    c_total_geral.font = Font(name="Arial", bold=True)
    c_total_geral.alignment = Alignment(horizontal="center")
    ws.column_dimensions[get_column_letter(col_geral)].width = 12

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 12
    ws.freeze_panes = "A2"

    nomes_de_aba_usados = set()
    for pessoa in todas_pessoas:
        titulo_aba = nome_aba_valido(pessoa.capitalize())
        base = titulo_aba
        sufixo = 2
        while titulo_aba in nomes_de_aba_usados:
            titulo_aba = f"{base[:28]}_{sufixo}"
            sufixo += 1
        nomes_de_aba_usados.add(titulo_aba)

        aba = wb.create_sheet(title=titulo_aba)
        for col, txt in enumerate(["Data", "Titulo", "Valor"], start=1):
            estilo_cabecalho(aba.cell(row=1, column=col, value=txt))

        linha_p = 2
        for data, titulo, valor, p in registros:
            if p != pessoa:
                continue
            c1 = aba.cell(row=linha_p, column=1, value=data)
            c1.number_format = "DD/MM/YYYY"
            c1.font = fonte
            c2 = aba.cell(row=linha_p, column=2, value=titulo)
            c2.font = fonte
            c3 = aba.cell(row=linha_p, column=3, value=valor)
            c3.number_format = '#,##0.00;[RED]-#,##0.00'
            c3.font = fonte
            linha_p += 1

        ultima_p = linha_p - 1
        if ultima_p >= 2:
            aba.cell(row=linha_p + 1, column=2, value="Total").font = Font(name="Arial", bold=True)
            c_tot = aba.cell(row=linha_p + 1, column=3, value=f"=SUM(C2:C{ultima_p})")
            c_tot.number_format = '#,##0.00;[RED]-#,##0.00'
            c_tot.font = Font(name="Arial", bold=True)

        aba.column_dimensions["A"].width = 14
        aba.column_dimensions["B"].width = 40
        aba.column_dimensions["C"].width = 14
        aba.freeze_panes = "A2"

    aba_exc = wb.create_sheet(title="Excluidos")
    for col, txt in enumerate(["Data", "Titulo", "Valor", "Motivo"], start=1):
        estilo_cabecalho(aba_exc.cell(row=1, column=col, value=txt))

    linha_e = 2
    for r, motivo in excluidos:
        c1 = aba_exc.cell(row=linha_e, column=1, value=r["data"])
        c1.number_format = "DD/MM/YYYY"
        c1.font = fonte
        aba_exc.cell(row=linha_e, column=2, value=r["titulo"]).font = fonte
        c3 = aba_exc.cell(row=linha_e, column=3, value=r["valor"])
        c3.number_format = '#,##0.00;[RED]-#,##0.00'
        c3.font = fonte
        aba_exc.cell(row=linha_e, column=4, value=motivo).font = fonte
        linha_e += 1

    if not excluidos:
        aba_exc.cell(row=2, column=1, value="Nenhum estorno ou pagamento encontrado.").font = fonte

    aba_exc.column_dimensions["A"].width = 14
    aba_exc.column_dimensions["B"].width = 40
    aba_exc.column_dimensions["C"].width = 14
    aba_exc.column_dimensions["D"].width = 50
    aba_exc.freeze_panes = "A2"

    wb.save(caminho_xlsx)


def main():
    parser = argparse.ArgumentParser(
        description="Converte extrato CSV (Nubank) para XLSX, separando gastos por pessoa."
    )
    parser.add_argument("entrada", help="Caminho do CSV de entrada")
    parser.add_argument(
        "saida", nargs="?", default=None,
        help="Caminho do XLSX de saida (padrao: mesmo nome do CSV, com extensao .xlsx)"
    )
    parser.add_argument(
        "--dono", "-d", default=None,
        help='Sobrescreve o DONO_PADRAO definido em config.py, só para esta execução'
    )
    args = parser.parse_args()

    saida = args.saida or str(Path(args.entrada).with_suffix(".xlsx"))
    converter(args.entrada, saida, dono_cli=args.dono)
    print(f"Arquivo gerado: {saida}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python csv_para_xlsx.py entrada.csv [saida.xlsx] [--dono NOME]")
        sys.exit(1)
    main()
