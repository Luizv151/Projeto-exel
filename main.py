from openpyxl import Workbook, load_workbook
from datetime import datetime

arquivo = load_workbook("alunos.xlsx")
aprovados = Workbook()
reprovados = Workbook()
planilha = arquivo['Alunos']
planilha_reprovados = reprovados.active
planilha_aprovados = aprovados.active
planilha.title = "Alunos"

planilha_aprovados.append(["Nome", "Curso", "Idade", "Nota Final"])
planilha_reprovados.append(["Nome", "Curso", "Idade", "Nota Final"])

def organizador():
    for linha in planilha.iter_rows(min_row=2, max_row=31, min_col=1, max_col=4, values_only=True):
        coluna_A = linha[0]
        coluna_B = linha[1]
        coluna_C = linha[2]
        coluna_D = linha[3]

        if coluna_D is None:
            continue

        if coluna_D >= 7.0:
            planilha_aprovados.append([coluna_A, coluna_B, coluna_C, coluna_D])
        else:
            planilha_reprovados.append([coluna_A, coluna_B, coluna_C, coluna_D])


def listar_alunos():
    for linha in planilha.iter_rows(min_row=2, max_row=31, min_col=1, max_col=4, values_only=True):
        coluna_A = linha[0]
        coluna_B = linha[1]
        coluna_C = linha[2]
        coluna_D = linha[3]
        
        if coluna_D is None:
            continue
        
        status = "Aprovado" if coluna_D >= 7.0 else "Reprovado"
        print(f"Nome | {coluna_A}, Curso | {coluna_B}, Idade | {coluna_C}, Nota final | {coluna_D} | {status}")

def media():
    notas = []
    for linha in planilha.iter_rows(min_row=2, max_row=31, min_col=1, max_col=4, values_only=True):
        coluna_D = linha[3]
        if coluna_D is not None:
            notas.append(coluna_D)
    if notas:
        media_resultado = sum(notas) / len(notas)
        print(f"\nMédia da turma: {media_resultado:.2f}")
    else:
        print("Nenhuma nota encontrada")


def maior_nota():
    maior = None
    nome_maior = None
    for linha in planilha.iter_rows(min_row=2, max_row=31, min_col=1, max_col=4, values_only=True):
        coluna_A = linha[0]
        coluna_D = linha[3]
        if coluna_D is not None and (maior is None or coluna_D > maior):
            maior = coluna_D
            nome_maior = coluna_A
    if nome_maior:
        print(f"\nAluno com maior nota: {nome_maior} ({maior})")
    else:
        print("Nenhum aluno encontrado")
    





organizador()

while True:
    try:
        opções = input("\nOque deseja fazer?\n1. Listar alunos\n2. Nota média da turma\n3. Nome do aluno com a maior nota\n4. Sair\nDigite uma opção: ")
    
        match int(opções):
            case 1:
                listar_alunos()
            case 2:
                media()
            case 3:
                maior_nota()
            case 4:
                print("Encerrando programa...")
                break
            case _:
                print("Opção inválida! Digite apenas números de 1 a 4")

    except ValueError:
        print("Opção inválida! Digite apenas números de 1 a 4")






arquivo.save("alunos.xlsx")
aprovados.save("aprovados.xlsx")
reprovados.save("reprovados.xlsx")
