import os
import time
import logging
from datetime import datetime

import pandas as pd
import win32com.client


# ============================================================
# CONFIGURAÇÕES
# ============================================================

NOME_PLANILHA = "estorno_remessa.xlsx"
NOME_RESULTADO = "estorno_remessa_RESULTADOS.xlsx"

COLUNA_DOCUMENTO = "Doc. Entrega"
COLUNA_STATUS = "Status"

TEMPO_ESPERA_CONTROLE = 15
INTERVALO_SAP = 0.30
TENTATIVAS_CONEXAO = 3

# ============================================================
# LOG
# ============================================================

logging.basicConfig(
    filename="automacao_estorno_remessa.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

# ============================================================
# NORMALIZA VALORES DO EXCEL
# ============================================================

def normalizar_valor(valor):

    if pd.isna(valor):
        return ""

    valor = str(valor).strip()

    # Evita documentos - Nº Remessa
    if valor.endswith(".0"):
        valor = valor[:-2]

    return valor

# ============================================================
# CONEXÃO COM SAP GUI
# ============================================================

def conectar_sap():

    ultimo_erro = None

    for tentativa in range(1, TENTATIVAS_CONEXAO + 1):

        try:

            logging.info(
                f"Tentativa {tentativa} de conexão com SAP GUI."
            )

            sap_gui = win32com.client.GetObject("SAPGUI")
            application = sap_gui.GetScriptingEngine

            if application.Children.Count == 0:
                raise Exception("Nenhuma conexão SAP encontrada.")

            connection = application.Children(0)

            if connection.Children.Count == 0:
                raise Exception("Nenhuma sessão SAP encontrada.")

            session = connection.Children(0)

            logging.info("Conexão com SAP realizada com sucesso.")

            return session

        except Exception as erro:

            ultimo_erro = erro

            logging.warning(
                f"Falha na conexão SAP: {erro}"
            )

            time.sleep(1)

    raise Exception(
        f"Não foi possível conectar ao SAP GUI: {ultimo_erro}"
    )

# ============================================================
# OBTÉM STATUS BAR DO SAP
# ============================================================

def obter_status_sap(session):

    try:

        status = session.findById(
            "wnd[0]/sbar"
        )

        return status.Text.strip()

    except Exception:

        return ""

# ============================================================
# AGUARDA CONTROLE SAP
# ============================================================

def aguardar_controle(
    session,
    controle_id,
    timeout=TEMPO_ESPERA_CONTROLE
):

    inicio = time.time()

    while time.time() - inicio < timeout:

        try:

            controle = session.findById(controle_id)

            if controle:
                return controle

        except Exception:
            pass

        time.sleep(0.20)

    raise TimeoutError(
        f"Controle SAP não encontrado após {timeout}s:\n"
        f"{controle_id}"
    )

# ============================================================
# VERIFICA SE UM CONTROLE EXISTE
# ============================================================

def controle_existe(session, controle_id):

    try:

        session.findById(controle_id)
        return True

    except Exception:

        return False

# ============================================================
# PRESSIONA BOTÃO SE EXISTIR
# ============================================================

def pressionar_se_existir(session, controle_id):

    try:

        controle = session.findById(controle_id)
        controle.press()

        time.sleep(INTERVALO_SAP)

        return True

    except Exception:

        return False

# ============================================================
# TRATAMENTO DE POP-UPS
# ============================================================

def tratar_popup(session, max_popups=5):

    quantidade = 0

    for _ in range(max_popups):

        try:

            popup = session.findById("wnd[1]")

        except Exception:

            break

        try:

            titulo = popup.Text

        except Exception:

            titulo = ""

        logging.info(
            f"Popup SAP detectado: {titulo}"
        )

        # ----------------------------------------------------
        # OPÇÃO 1
        # ----------------------------------------------------

        if pressionar_se_existir(
            session,
            "wnd[1]/usr/btnSPOP-OPTION1"
        ):

            quantidade += 1
            time.sleep(0.5)
            continue

        # ----------------------------------------------------
        # VAROPTION1
        # ----------------------------------------------------

        if pressionar_se_existir(
            session,
            "wnd[1]/usr/btnSPOP-VAROPTION1"
        ):

            quantidade += 1
            time.sleep(0.5)
            continue

        # ----------------------------------------------------
        # BUTTON_1
        # ----------------------------------------------------

        if pressionar_se_existir(
            session,
            "wnd[1]/usr/btnBUTTON_1"
        ):

            quantidade += 1
            time.sleep(0.5)
            continue

        # ----------------------------------------------------
        # BOTÃO OK DA TOOLBAR
        # ----------------------------------------------------

        if pressionar_se_existir(
            session,
            "wnd[1]/tbar[0]/btn[0]"
        ):

            quantidade += 1
            time.sleep(0.5)
            continue

        # ----------------------------------------------------
        # FECHAR POP-UP
        # ----------------------------------------------------

        if pressionar_se_existir(
            session,
            "wnd[1]/tbar[0]/btn[12]"
        ):

            quantidade += 1
            time.sleep(0.5)
            continue

        break

    return quantidade

# ============================================================
# ACESSAR TRANSAÇÃO
# ============================================================

def acessar_transacao(session, transacao):

    logging.info(
        f"Acessando transação {transacao}"
    )

    session.findById(
        "wnd[0]/tbar[0]/okcd"
    ).text = f"/n{transacao}"

    session.findById(
        "wnd[0]"
    ).sendVKey(0)

    time.sleep(1)

    tratar_popup(session)

# ============================================================
# EXECUTA VL09
# ============================================================

def executar_vl09(session, documento):

    logging.info(
        f"Iniciando VL09 para remessa {documento}"
    )

    acessar_transacao(session, "vl09")

    # --------------------------------------------------------
    # CAMPO DA REMESSA
    # --------------------------------------------------------

    campo_documento = aguardar_controle(
        session,
        "wnd[0]/usr/ctxtI_VBELN-LOW"
    )

    campo_documento.text = documento

    try:
        campo_documento.setFocus()
        campo_documento.caretPosition = len(documento)
    except Exception:
        pass

    # --------------------------------------------------------
    # EXECUTAR
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/tbar[1]/btn[8]"
    ).press()

    time.sleep(1)

    tratar_popup(session)

    # --------------------------------------------------------
    # GRID
    # --------------------------------------------------------

    grid = aguardar_controle(
        session,
        "wnd[0]/usr/cntlGRID1/shellcont/shell"
    )

    # Seleciona primeira linha
    grid.currentCellColumn = ""
    grid.selectedRows = "0"

    time.sleep(0.5)

    # --------------------------------------------------------
    # BOTÃO DE ESTORNO
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/tbar[1]/btn[5]"
    ).press()

    time.sleep(1)

    # --------------------------------------------------------
    # CONFIRMAÇÕES
    # --------------------------------------------------------

    tratar_popup(session, max_popups=5)

    time.sleep(1)

    status = obter_status_sap(session)

    logging.info(
        f"VL09 finalizado para {documento}. "
        f"Status SAP: {status}"
    )

    return status

# ============================================================
# EXECUTA VL02N
# ============================================================

def executar_vl02n(session, documento):

    logging.info(
        f"Iniciando VL02N para remessa {documento}"
    )

    acessar_transacao(session, "vl02n")

    # --------------------------------------------------------
    # CAMPO DOCUMENTO
    # --------------------------------------------------------

    campo_documento = aguardar_controle(
        session,
        "wnd[0]/usr/ctxtLIKP-VBELN"
    )

    campo_documento.text = documento

    try:
        campo_documento.setFocus()
        campo_documento.caretPosition = len(documento)
    except Exception:
        pass

    # --------------------------------------------------------
    # ABRIR REMESSA
    # --------------------------------------------------------

    session.findById(
        "wnd[0]"
    ).sendVKey(0)

    time.sleep(1)

    tratar_popup(session)

    # --------------------------------------------------------
    # BOTÃO DE ESTORNO / CANCELAMENTO
    # --------------------------------------------------------

    botao_estorno = aguardar_controle(
        session,
        "wnd[0]/tbar[1]/btn[14]"
    )

    botao_estorno.press()

    time.sleep(1)

    # --------------------------------------------------------
    # CONFIRMAÇÃO
    # --------------------------------------------------------

    tratar_popup(session, max_popups=5)

    time.sleep(1)

    status = obter_status_sap(session)

    logging.info(
        f"VL02N finalizado para {documento}. "
        f"Status SAP: {status}"
    )

    return status

# ============================================================
# PROCESSA UMA REMESSA
# ============================================================

def processar_remessa(session, documento):

    logging.info(
        "=" * 70
    )

    logging.info(
        f"PROCESSANDO REMESSA: {documento}"
    )

    # ========================================================
    # ETAPA 1 - VL09
    # ========================================================

    status_vl09 = executar_vl09(
        session,
        documento
    )

    time.sleep(1)

    # ========================================================
    # ETAPA 2 - VL02N
    # ========================================================

    status_vl02n = executar_vl02n(
        session,
        documento
    )

    # ========================================================
    # RESULTADO
    # ========================================================

    status_final = (
        f"OK | VL09: {status_vl09} | "
        f"VL02N: {status_vl02n}"
    )

    logging.info(
        f"REMESSA {documento} CONCLUÍDA"
    )

    logging.info(
        f"Resultado: {status_final}"
    )

    return status_final

# ============================================================
# MAIN
# ============================================================

def main():

    print("=" * 70)
    print("AUTOMAÇÃO - ESTORNO DE REMESSA")
    print("=" * 70)

    caminho_planilha = os.path.join(
        os.getcwd(),
        NOME_PLANILHA
    )

    caminho_resultado = os.path.join(
        os.getcwd(),
        NOME_RESULTADO
    )

    # ========================================================
    # LOCALIZA EXCEL
    # ========================================================

    if not os.path.exists(caminho_planilha):

        print(
            f"\n❌ Arquivo não encontrado:"
            f"\n{caminho_planilha}"
        )

        return

    # ========================================================
    # LEITURA DO EXCEL
    # ========================================================

    try:

        df = pd.read_excel(
            caminho_planilha,
            dtype=str
        )

        df.columns = [
            str(col).strip()
            for col in df.columns
        ]

    except Exception as erro:

        print(
            f"\n❌ Erro ao abrir Excel: {erro}"
        )

        return

    # ========================================================
    # VALIDA COLUNAS
    # ========================================================

    if COLUNA_DOCUMENTO not in df.columns:

        print(
            f"\n❌ Coluna '{COLUNA_DOCUMENTO}' "
            f"não encontrada."
        )

        print(
            "\nColunas encontradas:"
        )

        for coluna in df.columns:
            print(f" - {coluna}")

        return

    # ========================================================
    # CRIA COLUNA STATUS
    # ========================================================

    if COLUNA_STATUS not in df.columns:

        df[COLUNA_STATUS] = ""

    # ========================================================
    # CONEXÃO SAP
    # ========================================================

    print(
        "\n🔌 Conectando ao SAP GUI..."
    )

    try:

        session = conectar_sap()

    except Exception as erro:

        print(
            f"\n❌ Erro de conexão SAP:"
            f"\n{erro}"
        )

        return

    print(
        "✅ SAP conectado."
    )

    print(
        "\n⚠️ O tamanho atual da janela SAP "
        "será preservado."
    )

    # ========================================================
    # LOOP DAS REMESSAS
    # ========================================================

    total = len(df)

    print(
        f"\n📋 Total de linhas: {total}"
    )

    for indice in range(total):

        linha_excel = indice + 2

        documento = normalizar_valor(
            df.at[indice, COLUNA_DOCUMENTO]
        )

        # ----------------------------------------------------
        # IGNORA LINHA VAZIA
        # ----------------------------------------------------

        if not documento:

            df.at[indice, COLUNA_STATUS] = (
                "IGNORADO - Documento vazio"
            )

            print(
                f"\n⚠️ Linha {linha_excel}: "
                f"documento vazio."
            )

            continue

        # ----------------------------------------------------
        # EVITA PROCESSAR NOVAMENTE
        # ----------------------------------------------------

        status_anterior = normalizar_valor(
            df.at[indice, COLUNA_STATUS]
        )

        if status_anterior.startswith("OK"):

            print(
                f"\n⏭️ {documento} já processado."
            )

            continue

        # ----------------------------------------------------
        # PROCESSAMENTO
        # ----------------------------------------------------

        print("\n" + "-" * 70)

        print(
            f"📦 [{indice + 1}/{total}] "
            f"Remessa: {documento}"
        )

        print(
            "➡️ Executando VL09..."
        )

        try:

            resultado = processar_remessa(
                session,
                documento
            )

            df.at[indice, COLUNA_STATUS] = resultado

            print(
                f"✅ {documento} concluído."
            )

            print(
                f"   {resultado}"
            )

        except Exception as erro:

            mensagem_erro = (
                f"ERRO - {str(erro)}"
            )

            df.at[indice, COLUNA_STATUS] = (
                mensagem_erro
            )

            logging.exception(
                f"Erro processando remessa "
                f"{documento}"
            )

            print(
                f"\n❌ ERRO NA REMESSA {documento}"
            )

            print(
                f"   {erro}"
            )

        # ----------------------------------------------------
        # SALVA APÓS CADA REMESSA
        # ----------------------------------------------------

        try:

            df.to_excel(
                caminho_resultado,
                index=False
            )

            print(
                "💾 Status salvo no Excel."
            )

        except Exception as erro:

            print(
                f"⚠️ Não foi possível salvar "
                f"o Excel: {erro}"
            )

        time.sleep(0.5)

    # ========================================================
    # FINAL
    # ========================================================

    print("\n" + "=" * 70)
    print("✅ PROCESSAMENTO FINALIZADO")
    print("=" * 70)

    print(
        f"\n📄 Resultado:"
        f"\n{caminho_resultado}"
    )

    logging.info(
        "Processamento completo finalizado."
    )

# ============================================================
# EXECUÇÃO
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print(
            "\n\n⚠️ Processo interrompido pelo usuário."
        )

        logging.warning(
            "Processo interrompido pelo usuário."
        )

    except Exception as erro:

        print(
            f"\n\n❌ ERRO FATAL:"
            f"\n{erro}"
        )

        logging.exception(
            "Erro fatal na automação."
        )

    finally:

        print(
            "\nPrograma encerrado."
        )