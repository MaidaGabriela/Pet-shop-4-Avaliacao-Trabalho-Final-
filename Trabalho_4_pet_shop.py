import os
import importlib
from datetime import datetime

try:
    openpyxl = importlib.import_module("openpyxl")
    Workbook = openpyxl.Workbook
    load_workbook = openpyxl.load_workbook
except ImportError:
    Workbook = None
    load_workbook = None

pets = []
produtos = []
servicos = []
agendamentos = []

ARQUIVO = "dados_petshop.xlsx"
FORMATO = "%d/%m/%Y %H:%M"

ABAS = [
    ("Pets", pets, ["id", "nome", "especie", "tutor", "nota"]),
    ("Produtos", produtos, ["id", "nome", "preco", "quantidade"]),
    ("Servicos", servicos, ["id", "nome", "preco"]),
    ("Agendamentos", agendamentos, ["id", "pet", "servico", "funcionario", "data", "hora_inicio", "hora_fim"]),
]


def limpar_tela():
    os.system("cls" if os.name == "nt" else "clear")


def pausar():
    input("\nPressione ENTER para continuar...")


def proximo_id(lista):
    maior = 0
    for item in lista:
        if item["id"] > maior:
            maior = item["id"]
    return maior + 1


def salvar_dados():
    if Workbook is None:
        print("Salvamento indisponível: instale a dependência openpyxl.")
        return

    planilha = Workbook()
    planilha.remove(planilha.active)

    for nome_aba, lista, colunas in ABAS:
        aba = planilha.create_sheet(nome_aba)
        aba.append(colunas)
        for item in lista:
            aba.append([item[c] for c in colunas])

    try:
        planilha.save(ARQUIVO)
    except PermissionError:
        print("Feche o arquivo Excel para o programa conseguir salvar.")


def carregar_dados():
    if load_workbook is None:
        print("Carregamento indisponível: instale a dependência openpyxl.")
        return

    if not os.path.exists(ARQUIVO):
        return

    try:
        planilha = load_workbook(ARQUIVO)

        for nome_aba, lista, colunas in ABAS:
            lista.clear()
            if nome_aba not in planilha.sheetnames:
                continue
            for linha in planilha[nome_aba].iter_rows(min_row=2, values_only=True):
                if linha[0] is None:
                    continue
                item = {}
                for i, c in enumerate(colunas):
                    item[c] = linha[i] if linha[i] is not None else ""
                item["id"] = int(linha[0])
                lista.append(item)
    except Exception:
        print("Não foi possível carregar os dados salvos.")
        pausar()
        return

    print("Dados carregados!")
    pausar()


def escolher(lista, rotulo):
    try:
        codigo = int(input(f"ID do {rotulo}: "))
    except ValueError:
        print("Valor inválido. Tente novamente.")
        return None

    for item in lista:
        if item["id"] == codigo:
            return item
    print(f"{rotulo.capitalize()} não encontrado.")
    return None


def cadastrar_pet():
    nome = input("Nome do pet: ")
    especie = input("Espécie: ")
    tutor = input("Nome do tutor: ")

    pet = {
        "id": proximo_id(pets),
        "nome": nome,
        "especie": especie,
        "tutor": tutor,
        "nota": ""
    }

    pets.append(pet)
    print("Pet cadastrado!")


def listar_pets():
    if len(pets) == 0:
        print("Nenhum pet cadastrado.")
    else:
        for pet in pets:
            print(f"{pet['id']} - {pet['nome']} ({pet['especie']}) - tutor: {pet['tutor']}")


def procurar_pet():
    nome = input("Nome do pet: ")

    for pet in pets:
        if pet["nome"].lower() == nome.lower():
            print(f"{pet['id']} - {pet['nome']} ({pet['especie']}) - tutor: {pet['tutor']}")
            return

    print("Pet não encontrado.")


def editar_pet():
    listar_pets()
    pet = escolher(pets, "pet")

    if pet != None:
        novo_nome = input("Novo nome: ")
        nova_especie = input("Nova espécie: ")
        novo_tutor = input("Novo tutor: ")

        if novo_nome != "":
            pet["nome"] = novo_nome
        if nova_especie != "":
            pet["especie"] = nova_especie
        if novo_tutor != "":
            pet["tutor"] = novo_tutor

        print("Pet atualizado!")


def apagar_pet():
    listar_pets()
    pet = escolher(pets, "pet")

    if pet != None:
        pets.remove(pet)
        print("Pet apagado.")


def cadastrar_produto():
    nome = input("Nome do produto: ")
    preco = float(input("Preço: "))
    quantidade = int(input("Quantidade: "))

    produto = {
        "id": proximo_id(produtos),
        "nome": nome,
        "preco": preco,
        "quantidade": quantidade
    }

    produtos.append(produto)
    print("Produto cadastrado!")


def listar_produtos():
    if len(produtos) == 0:
        print("Nenhum produto cadastrado.")
    else:
        for produto in produtos:
            print(f"{produto['id']} - {produto['nome']} | R$ {produto['preco']:.2f} | estoque: {produto['quantidade']}")


def editar_produto():
    listar_produtos()
    produto = escolher(produtos, "produto")

    if produto != None:
        novo_nome = input("Novo nome: ")
        novo_preco = input("Novo preço: ")
        nova_quantidade = input("Nova quantidade: ")

        if novo_nome != "":
            produto["nome"] = novo_nome
        if novo_preco != "":
            produto["preco"] = float(novo_preco)
        if nova_quantidade != "":
            produto["quantidade"] = int(nova_quantidade)

        print("Produto atualizado!")


def apagar_produto():
    listar_produtos()
    produto = escolher(produtos, "produto")

    if produto != None:
        produtos.remove(produto)
        print("Produto apagado.")


def cadastrar_servico():
    nome = input("Nome do serviço: ")
    preco = float(input("Preço: "))

    servico = {
        "id": proximo_id(servicos),
        "nome": nome,
        "preco": preco
    }

    servicos.append(servico)
    print("Serviço cadastrado!")


def listar_servicos():
    if len(servicos) == 0:
        print("Nenhum serviço cadastrado.")
    else:
        for servico in servicos:
            print(f"{servico['id']} - {servico['nome']} | R$ {servico['preco']:.2f}")


def editar_servico():
    listar_servicos()
    servico = escolher(servicos, "serviço")

    if servico != None:
        novo_nome = input("Novo nome: ")
        novo_preco = input("Novo preço: ")

        if novo_nome != "":
            servico["nome"] = novo_nome
        if novo_preco != "":
            servico["preco"] = float(novo_preco)

        print("Serviço atualizado!")


def apagar_servico():
    listar_servicos()
    servico = escolher(servicos, "serviço")

    if servico != None:
        servicos.remove(servico)
        print("Serviço apagado.")


def anotar_nota():
    listar_pets()
    pet = escolher(pets, "pet")

    if pet != None:
        pet["nota"] = input("Digite a observação: ")
        print("Observação salva!")


def ver_nota():
    listar_pets()
    pet = escolher(pets, "pet")

    if pet != None:
        print(f"Nota de {pet['nome']}: {pet['nota']}")


def horario_livre(funcionario, data, hora_inicio, hora_fim, ignorar_id=None):
    try:
        novo_inicio = datetime.strptime(data + " " + hora_inicio, FORMATO)
        novo_fim = datetime.strptime(data + " " + hora_fim, FORMATO)
    except ValueError:
        print("Data ou hora inválida.")
        return False

    if novo_fim <= novo_inicio:
        print("A hora de fim deve ser depois da hora de início.")
        return False

    for marcado in agendamentos:
        if marcado["funcionario"] != funcionario or marcado["id"] == ignorar_id:
            continue

        inicio_marcado = datetime.strptime(marcado["data"] + " " + marcado["hora_inicio"], FORMATO)
        fim_marcado = datetime.strptime(marcado["data"] + " " + marcado["hora_fim"], FORMATO)

        if novo_inicio < fim_marcado and novo_fim > inicio_marcado:
            print("Sinto muito, mas esse horário já está ocupado para esse funcionário.")
            return False

    return True


def agendar():
    listar_pets()
    pet_escolhido = escolher(pets, "pet")

    if pet_escolhido == None:
        return

    servico = input("Serviço: ")
    funcionario = input("Funcionário: ")
    data = input("Data (dd/mm/aaaa): ")
    hora_inicio = input("Hora de início (HH:MM): ")
    hora_fim = input("Hora de fim (HH:MM): ")

    if horario_livre(funcionario, data, hora_inicio, hora_fim) == False:
        return

    agendamento = {
        "id": proximo_id(agendamentos),
        "pet": pet_escolhido["nome"],
        "servico": servico,
        "funcionario": funcionario,
        "data": data,
        "hora_inicio": hora_inicio,
        "hora_fim": hora_fim
    }

    agendamentos.append(agendamento)
    print("Agendamento feito!")


def listar_agendamentos():
    if len(agendamentos) == 0:
        print("Nenhum agendamento cadastrado.")
    else:
        for marcado in agendamentos:
            print(f"ID {marcado['id']} | {marcado['data']} | {marcado['hora_inicio']} às {marcado['hora_fim']}")
            print(f"{marcado['pet']} - {marcado['servico']} com {marcado['funcionario']}")
            print("--------------------------")


def editar_agendamento():
    listar_agendamentos()
    marcado = escolher(agendamentos, "agendamento")

    if marcado != None:
        data = input("Nova data (dd/mm/aaaa): ")
        hora_inicio = input("Nova hora de início (HH:MM): ")
        hora_fim = input("Nova hora de fim (HH:MM): ")

        if horario_livre(marcado["funcionario"], data, hora_inicio, hora_fim, marcado["id"]) == False:
            return

        marcado["data"] = data
        marcado["hora_inicio"] = hora_inicio
        marcado["hora_fim"] = hora_fim
        print("Agendamento atualizado!")


def cancelar_agendamento():
    listar_agendamentos()
    marcado = escolher(agendamentos, "agendamento")

    if marcado != None:
        agendamentos.remove(marcado)
        print("Agendamento cancelado.")


def menu_pets():
    while True:
        limpar_tela()
        print("---- PETS ----")
        print("1 - Cadastrar pet")
        print("2 - Listar pets")
        print("3 - Procurar pet")
        print("4 - Editar pet")
        print("5 - Apagar pet")
        print("6 - Anotar observação")
        print("7 - Ver observação")
        print("0 - Voltar")

        opcao = input("Escolha: ")

        if opcao == "0":
            break

        limpar_tela()

        try:
            if opcao == "1":
                cadastrar_pet()
            elif opcao == "2":
                listar_pets()
            elif opcao == "3":
                procurar_pet()
            elif opcao == "4":
                editar_pet()
            elif opcao == "5":
                apagar_pet()
            elif opcao == "6":
                anotar_nota()
            elif opcao == "7":
                ver_nota()
            else:
                print("Opção inválida.")
        except ValueError:
            print("Valor inválido. Tente novamente.")

        salvar_dados()
        pausar()


def menu_produtos():
    while True:
        limpar_tela()
        print("---- PRODUTOS ----")
        print("1 - Cadastrar produto")
        print("2 - Listar produtos")
        print("3 - Editar produto")
        print("4 - Apagar produto")
        print("0 - Voltar")

        opcao = input("Escolha: ")

        if opcao == "0":
            break

        limpar_tela()

        try:
            if opcao == "1":
                cadastrar_produto()
            elif opcao == "2":
                listar_produtos()
            elif opcao == "3":
                editar_produto()
            elif opcao == "4":
                apagar_produto()
            else:
                print("Opção inválida.")
        except ValueError:
            print("Valor inválido. Tente novamente.")

        salvar_dados()
        pausar()


def menu_servicos():
    while True:
        limpar_tela()
        print("---- SERVIÇOS ----")
        print("1 - Cadastrar serviço")
        print("2 - Listar serviços")
        print("3 - Editar serviço")
        print("4 - Apagar serviço")
        print("0 - Voltar")

        opcao = input("Escolha: ")

        if opcao == "0":
            break

        limpar_tela()

        try:
            if opcao == "1":
                cadastrar_servico()
            elif opcao == "2":
                listar_servicos()
            elif opcao == "3":
                editar_servico()
            elif opcao == "4":
                apagar_servico()
            else:
                print("Opção inválida.")
        except ValueError:
            print("Valor inválido. Tente novamente.")

        salvar_dados()
        pausar()


def menu_agendamentos():
    while True:
        limpar_tela()
        print("---- AGENDAMENTOS ----")
        print("1 - Agendar serviço")
        print("2 - Listar agendamentos")
        print("3 - Editar agendamento")
        print("4 - Cancelar agendamento")
        print("0 - Voltar")

        opcao = input("Escolha: ")

        if opcao == "0":
            break

        limpar_tela()

        try:
            if opcao == "1":
                agendar()
            elif opcao == "2":
                listar_agendamentos()
            elif opcao == "3":
                editar_agendamento()
            elif opcao == "4":
                cancelar_agendamento()
            else:
                print("Opção inválida.")
        except ValueError:
            print("Valor inválido. Tente novamente.")

        salvar_dados()
        pausar()


carregar_dados()

while True:
    limpar_tela()
    print("---- PET SHOP ----")
    print("1 - Pets")
    print("2 - Produtos")
    print("3 - Serviços")
    print("4 - Agendamentos")
    print("0 - Sair")

    opcao = input("Escolha: ")

    if opcao == "1":
        menu_pets()
    elif opcao == "2":
        menu_produtos()
    elif opcao == "3":
        menu_servicos()
    elif opcao == "4":
        menu_agendamentos()
    elif opcao == "0":
        salvar_dados()
        print("Saindo...")
        break
    else:
        print("Opção inválida.")
        pausar()