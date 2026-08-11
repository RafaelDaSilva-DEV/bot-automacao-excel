import openpyxl
import time
import os
from datetime import datetime


ARQUIVO_ORIGEM = "dados_origem.xlsx"
ARQUIVO_DESTINO = "dados_destino.xlsx"

INTERVALO = 10


def horario():
    return datetime.now().strftime("%H:%M:%S")


def mensagem(texto):
    print(f"[{horario()}] [BOT] {texto}")


print("=" * 70)
print("                 BOT DE AUTOMACAO EXCEL")
print("=" * 70)
print()


# ============================================================
# VERIFICAR ARQUIVO DE ORIGEM
# ============================================================

if not os.path.exists(ARQUIVO_ORIGEM):

    mensagem("ERRO: dados_origem.xlsx não encontrado.")
    mensagem("Coloque o arquivo na mesma pasta do bot.")

    input("\nPressione ENTER para sair...")
    exit()


mensagem("Arquivo de origem encontrado.")


# ============================================================
# CRIAR ARQUIVO DE DESTINO
# ============================================================

if not os.path.exists(ARQUIVO_DESTINO):

    mensagem("Arquivo de destino não encontrado.")
    mensagem("Criando dados_destino.xlsx...")

    wb_destino = openpyxl.Workbook()

    ws_destino = wb_destino.active
    ws_destino.title = "Dados"

    ws_destino.append([
        "ID",
        "Produto",
        "Quantidade",
        "Setor",
        "Responsável",
        "Data",
        "Status"
    ])

    wb_destino.save(ARQUIVO_DESTINO)

    mensagem("Arquivo de destino criado.")

else:

    mensagem("Arquivo de destino encontrado.")


print()
print("-" * 70)

mensagem("Sistema de monitoramento iniciado.")
mensagem(f"Verificação a cada {INTERVALO} segundos.")

print("-" * 70)
print()


# ============================================================
# LOOP PRINCIPAL
# ============================================================

try:

    while True:

        mensagem("Verificando novos registros...")

        # ----------------------------------------------------
        # ABRIR ORIGEM
        # ----------------------------------------------------

        wb_origem = openpyxl.load_workbook(
            ARQUIVO_ORIGEM,
            data_only=True
        )

        ws_origem = wb_origem["Dados"]


        # ----------------------------------------------------
        # ABRIR DESTINO
        # ----------------------------------------------------

        wb_destino = openpyxl.load_workbook(
            ARQUIVO_DESTINO
        )

        ws_destino = wb_destino["Dados"]


        # ----------------------------------------------------
        # PEGAR TODOS OS IDS JÁ EXISTENTES NO DESTINO
        # ----------------------------------------------------

        ids_destino = set()

        for linha in range(2, ws_destino.max_row + 1):

            id_existente = ws_destino.cell(
                linha,
                1
            ).value

            if id_existente is not None:

                ids_destino.add(
                    str(id_existente).strip()
                )


        mensagem(
            f"IDs já registrados no destino: "
            f"{len(ids_destino)}"
        )


        # ----------------------------------------------------
        # PROCURAR NOVOS REGISTROS
        # ----------------------------------------------------

        novos_registros = 0


        for linha in range(
            2,
            ws_origem.max_row + 1
        ):

            id_registro = ws_origem.cell(
                linha,
                1
            ).value


            # Ignorar linhas sem ID

            if id_registro is None:
                continue


            id_registro = str(
                id_registro
            ).strip()


            # ------------------------------------------------
            # VERIFICAR SE O ID JÁ EXISTE
            # ------------------------------------------------

            if id_registro in ids_destino:

                continue


            # ------------------------------------------------
            # NOVO REGISTRO ENCONTRADO
            # ------------------------------------------------

            novos_registros += 1


            produto = ws_origem.cell(
                linha,
                2
            ).value

            quantidade = ws_origem.cell(
                linha,
                3
            ).value

            setor = ws_origem.cell(
                linha,
                4
            ).value

            responsavel = ws_origem.cell(
                linha,
                5
            ).value

            data = ws_origem.cell(
                linha,
                6
            ).value

            status = ws_origem.cell(
                linha,
                7
            ).value


            print()
            print("=" * 70)

            mensagem(
                f"NOVO REGISTRO ENCONTRADO!"
            )

            print()

            print(f"      ID:           {id_registro}")
            print(f"      Produto:      {produto}")
            print(f"      Quantidade:    {quantidade}")
            print(f"      Setor:        {setor}")
            print(f"      Responsável:  {responsavel}")
            print(f"      Status:       {status}")

            print()


            # ------------------------------------------------
            # COPIAR PARA O DESTINO
            # ------------------------------------------------

            mensagem(
                "Copiando registro para o Excel destino..."
            )

            ws_destino.append([
                id_registro,
                produto,
                quantidade,
                setor,
                responsavel,
                data,
                status
            ])


            # ------------------------------------------------
            # SALVAR
            # ------------------------------------------------

            wb_destino.save(
                ARQUIVO_DESTINO
            )


            # Adicionar ID à memória
            # para não processar novamente

            ids_destino.add(
                id_registro
            )


            mensagem(
                f"Registro {id_registro} "
                "salvo com sucesso!"
            )

            print("=" * 70)
            print()


            time.sleep(1)


        # ----------------------------------------------------
        # RESULTADO DA VERIFICAÇÃO
        # ----------------------------------------------------

        if novos_registros == 0:

            mensagem(
                "Nenhum registro novo encontrado."
            )

        else:

            mensagem(
                f"{novos_registros} novo(s) "
                "registro(s) processado(s)."
            )


        print()

        mensagem(
            f"Aguardando {INTERVALO} segundos..."
        )

        print()

        time.sleep(INTERVALO)


# ============================================================
# CTRL + C
# ============================================================

except KeyboardInterrupt:

    print()
    print("=" * 70)

    mensagem(
        "Automação encerrada pelo usuário."
    )

    print("=" * 70)