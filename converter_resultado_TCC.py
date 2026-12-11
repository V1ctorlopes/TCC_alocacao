"""Converte a saída do InterpretadorZ3.py em uma planilha de IDs.

Arquivos esperados NA MESMA PASTA:
    TCCRestricoesZ3.idp  -- structure: Pessoa, Trabalho, apresenta, orienta,
                           avaliadorHabilitado e horarioDisponivel
    Texto colado.txt    -- saída contendo Model 1, avalia, salaDoTrabalho,
                           horarioDoTrabalho

Instale no Windows: python -m pip install openpyxl
Execute:            python converter_resultado_TCC.py
"""

from collections import Counter, defaultdict
from pathlib import Path
import argparse
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

PASTA = Path(__file__).resolve().parent


def bloco(texto, simbolo):
    padrao = rf"(?m)^\s*{re.escape(simbolo)}\s*:=\s*\{{([^{{}}]*)\}}\s*\."
    encontrado = re.search(padrao, texto)
    if not encontrado:
        raise ValueError(f"Bloco '{simbolo} := {{...}}.' não encontrado.")
    return encontrado.group(1)


def ids(texto, letra):
    return set(re.findall(rf"\b{re.escape(letra)}\d+\b", texto))


def pares_pessoa_trabalho(texto):
    return re.findall(r"\(\s*(P\d+)\s*,\s*(T\d+)\s*\)", texto)


def mapa_setas(texto, origem, destino):
    pares = re.findall(
        rf"\b({re.escape(origem)}\d+)\s*->\s*({re.escape(destino)}\d+)\b",
        texto,
    )
    resultado = {}
    for chave, valor in pares:
        if chave in resultado and resultado[chave] != valor:
            raise ValueError(f"{chave} possui duas associações: {resultado[chave]} e {valor}.")
        resultado[chave] = valor
    return resultado

def agrupar_por_trabalho(pares):
    agrupamento = defaultdict(set)
    for pessoa, trabalho in pares:
        agrupamento[trabalho].add(pessoa)
    return {t: sorted(pessoas, key=lambda p: int(p[1:]))
            for t, pessoas in agrupamento.items()}

def lista_ordenada(conjunto):
    return sorted(conjunto, key=lambda item: int(item[1:]))

def ler_e_conferir(arquivo_idp, arquivo_resultado):
    idp = arquivo_idp.read_text(encoding="utf-8-sig")
    modelo = arquivo_resultado.read_text(encoding="utf-8-sig")

    pessoas = ids(bloco(idp, "Pessoa"), "P")
    trabalhos = ids(bloco(idp, "Trabalho"), "T")
    salas_validas = ids(bloco(idp, "Sala"), "S")
    horarios_validos = ids(bloco(idp, "Horario"), "H")
    dias_validos = ids(bloco(idp, "Dia"), "D")
    habilitados = ids(bloco(idp, "avaliadorHabilitado"), "P")

    apresentadores = agrupar_por_trabalho(
        pares_pessoa_trabalho(bloco(idp, "apresenta")))
    orientadores = agrupar_por_trabalho(
        pares_pessoa_trabalho(bloco(idp, "orienta")))
    avaliadores = agrupar_por_trabalho(
        pares_pessoa_trabalho(bloco(modelo, "avalia")))
    salas = mapa_setas(bloco(modelo, "salaDoTrabalho"), "T", "S")
    horarios = mapa_setas(bloco(modelo, "horarioDoTrabalho"), "T", "H")
    dias_por_horario = mapa_setas(bloco(idp, "horarioDisponivel"), "H", "D")

    # Verifica que todos os IDs usados pertencem à estrutura fornecida.
    for nome, registros in (("apresenta", apresentadores),
                             ("orienta", orientadores),
                             ("avalia", avaliadores)):
        desconhecidos = set(registros) - trabalhos
        if desconhecidos:
            raise ValueError(f"{nome}: trabalhos fora da estrutura: {lista_ordenada(desconhecidos)}")
        for trabalho, participantes in registros.items():
            externos = set(participantes) - pessoas
            if externos:
                raise ValueError(f"{nome}: {trabalho} utiliza pessoas não cadastradas: {lista_ordenada(externos)}")
    if set(salas) != trabalhos or set(horarios) != trabalhos or set(avaliadores) != trabalhos:
        raise ValueError(
            "Resultado e estrutura incompatíveis: não coincidem os IDs de trabalhos "
            "em salaDoTrabalho, horarioDoTrabalho e avalia."
        )
    nao_habilitados = {p for grupo in avaliadores.values() for p in grupo} - habilitados
    if nao_habilitados:
        raise ValueError(
            "Avaliadores não habilitados nesta estrutura: "
            + ", ".join(lista_ordenada(nao_habilitados))
        )
    if set(dias_por_horario) != horarios_validos:
        raise ValueError("horarioDisponivel não cobre todos os horários da estrutura.")

    cabecalho = [
        "Trabalho", "Aluno/Apresentador", "Orientador 1", "Orientador 2",
        "Avaliador 1", "Avaliador 2", "Sala", "Horario", "Dia"
    ]
    linhas = []
    for trabalho in lista_ordenada(trabalhos):
        autores = apresentadores.get(trabalho, [])
        ori = orientadores.get(trabalho, [])
        avs = avaliadores.get(trabalho, [])
        if len(autores) != 1 or len(avs) != 2 or len(ori) > 2:
            raise ValueError(
                f"{trabalho}: apresentadores={len(autores)}, "
                f"orientadores={len(ori)}, avaliadores={len(avs)}. "
                "Esperado: 1 apresentador, até 2 orientadores e 2 avaliadores."
            )
        sala = salas[trabalho]
        horario = horarios[trabalho]
        dia = dias_por_horario.get(horario)
        if sala not in salas_validas or horario not in horarios_validos or dia not in dias_validos:
            raise ValueError(f"{trabalho}: sala, horário ou dia fora do cadastro.")
        linhas.append([
            trabalho, autores[0], ori[0] if ori else None,
            ori[1] if len(ori) > 1 else None,
            avs[0], avs[1], sala, horario, dia
        ])

    if any(qtd > 1 for qtd in Counter((linha[6], linha[7]) for linha in linhas).values()):
        raise ValueError("Há mais de um trabalho na mesma sala e horário.")
    return cabecalho, linhas


def salvar_excel(cabecalho, linhas, arquivo_saida):
    livro = Workbook()
    aba = livro.active
    aba.title = "Alocacao_IDs"
    aba.append(cabecalho)
    for linha in linhas:
        aba.append(linha)

    for celula in aba[1]:
        celula.fill = PatternFill("solid", fgColor="17324D")
        celula.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        celula.alignment = Alignment(horizontal="center", vertical="center")
    aba.row_dimensions[1].height = 29
    for coluna, largura in {
        "A": 14, "B": 23, "C": 19, "D": 19,
        "E": 19, "F": 19, "G": 12, "H": 12, "I": 12,
    }.items():
        aba.column_dimensions[coluna].width = largura
    aba.freeze_panes = "A2"
    tabela = Table(displayName="TabelaAlocacaoTCC", ref=f"A1:I{len(linhas)+1}")
    tabela.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True,
        showFirstColumn=False, showLastColumn=False, showColumnStripes=False,
    )
    aba.add_table(tabela)
    livro.save(arquivo_saida)


def main():
    parser = argparse.ArgumentParser(description="Converte o resultado do IDP-Z3 para Excel usando apenas IDs.")
    parser.add_argument("--idp", type=Path, default=PASTA / "TCCRestricoesZ3.idp")
    parser.add_argument("--resultado", type=Path, default=PASTA / "Texto colado.txt")
    parser.add_argument("--saida", type=Path, default=PASTA / "Alocacao_TCCRestricoesZ3_IDs.xlsx")
    args = parser.parse_args()

    for entrada in (args.idp, args.resultado):
        if not entrada.is_file():
            parser.error(f"Arquivo não encontrado: {entrada}. Coloque-o ao lado deste script.")

    cabecalho, linhas = ler_e_conferir(args.idp, args.resultado)
    salvar_excel(cabecalho, linhas, args.saida)
    print(f"Planilha gerada: {args.saida}")
    print(f"Trabalhos: {len(linhas)} | Avaliações: {len(linhas)*2}")
    print(f"Trabalhos sem orientador: {sum(linha[2] is None for linha in linhas)}")
    print("Todos os avaliadores e trabalhos correspondem aos IDs da estrutura.")


if __name__ == "__main__":
    main()
