import openpyxl
import random
from datetime import datetime, timedelta

arquivo = "dados_origem.xlsx"

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Dados"

# Cabeçalhos
ws.append([
    "ID",
    "Produto",
    "Quantidade",
    "Setor",
    "Responsável",
    "Data",
    "Status"
])

produtos = [
    "Notebook",
    "Monitor",
    "Teclado",
    "Mouse",
    "Impressora",
    "Scanner",
    "Celular",
    "Headset"
]

setores = [
    "Logística",
    "Estoque",
    "Financeiro",
    "TI",
    "Administrativo"
]

responsaveis = [
    "Carlos",
    "Marcos",
    "Juliana",
    "Fernanda",
    "Rafael",
    "Lucas"
]

status = [
    "Concluído",
    "Pendente",
    "Em análise"
]

# Criar 50 registros aleatórios
for i in range(1, 51):

    produto = random.choice(produtos)
    quantidade = random.randint(1, 100)
    setor = random.choice(setores)
    responsavel = random.choice(responsaveis)

    data = datetime.now() - timedelta(
        days=random.randint(0, 30)
    )

    situacao = random.choice(status)

    ws.append([
        i,
        produto,
        quantidade,
        setor,
        responsavel,
        data,
        situacao
    ])

wb.save(arquivo)

print("Arquivo de origem criado com sucesso!")
print("50 registros foram gerados.")