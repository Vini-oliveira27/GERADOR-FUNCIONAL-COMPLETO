"""
Gerador de ATPV e Protocolos — um único programa.
Baixa ATPVs no e-CRV, gera Word e imprime (protocolos + PDFs).
"""

from __future__ import annotations

import copy
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
from datetime import date, datetime
from tkinter import filedialog, messagebox, ttk

import pandas as pd
import undetected_chromedriver as uc
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import load_workbook
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

if getattr(sys, "frozen", False):
    PASTA_SCRIPT = os.path.dirname(sys.executable)
else:
    PASTA_SCRIPT = os.path.dirname(os.path.abspath(__file__))
PASTA_PDFS = os.path.join(PASTA_SCRIPT, "PDFs_ORGANIZADOS")
PLANILHA_PADRAO = os.path.join(PASTA_SCRIPT, "planilha_veiculos.xlsx")
MODELO_PROTOCOLO = os.path.join(PASTA_SCRIPT, "PROTOCOLO.docx")
PDF_TO_PRINTER = os.path.join(PASTA_SCRIPT, "tools", "PDFtoPrinter.exe")

COMITENTES_PROTOCOLO = {
    "allianz": "ALLIANZ",
    "bradesco": "BRADESCO",
    "daycoval": "DAYCOVAL",
    "pan": "PAN",
}
VERDE_HEX = ("00B050", "92D050", "C6EFCE")
EXTENSOES_PLANILHA = {".xlsx", ".xlsm", ".xls", ".csv"}
IMPRESSORAS_VIRTUAIS = (
    "microsoft print to pdf",
    "fax",
    "onenote",
    "xps",
    "anydesk",
    "bullzip",
    "acrobat",
)

COR_FUNDO = "#F3F5F7"
COR_PAINEL = "#FFFFFF"
COR_TEXTO = "#1F2A33"
COR_SUAVE = "#5B6B76"
COR_VERDE = "#0F6B4C"
COR_AZUL = "#1B4F72"
COR_BORDA = "#D5DDE3"


# ---------------------------------------------------------------------------
# Download ATPV (e-CRV)
# ---------------------------------------------------------------------------

def _versao_chrome() -> int | None:
    candidatos = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]
    for exe in candidatos:
        if not os.path.isfile(exe):
            continue
        try:
            import win32api

            info = win32api.GetFileVersionInfo(exe, "\\")
            return int(win32api.HIWORD(info["FileVersionMS"]))
        except Exception:
            pasta = os.path.dirname(exe)
            for nome in os.listdir(pasta):
                if nome.isdigit() and os.path.isdir(os.path.join(pasta, nome)):
                    return int(nome.split(".")[0])
    try:
        import winreg

        chave = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Google\Chrome\BLBeacon")
        ver, _ = winreg.QueryValueEx(chave, "version")
        return int(str(ver).split(".")[0])
    except Exception:
        return None


def _resolver_caminho_planilha(nome_planilha, pasta_script):
    if os.path.isabs(nome_planilha) and os.path.isfile(nome_planilha):
        return nome_planilha
    candidato = os.path.join(pasta_script, nome_planilha)
    if os.path.isfile(candidato):
        return candidato
    if os.path.isfile(nome_planilha):
        return os.path.abspath(nome_planilha)
    return candidato


def baixar_atpvs(
    nome_planilha,
    pasta_base=None,
    log=print,
    aguardar_login=None,
    perguntar_continuar=None,
    deve_parar=None,
    progresso=None,
):
    if aguardar_login is None:
        aguardar_login = lambda: input("\nENTER quando estiver em IMPRIMIR ATPV...")
    if perguntar_continuar is None:
        perguntar_continuar = lambda _msg: input("Continuar? (s/n): ").lower() == "s"
    if deve_parar is None:
        deve_parar = lambda: False
    if progresso is None:
        progresso = lambda *_args: None

    driver = None
    try:
        caminho_planilha = _resolver_caminho_planilha(nome_planilha, PASTA_SCRIPT)
        pasta_base = pasta_base or PASTA_PDFS
        df = pd.read_excel(caminho_planilha)
        total_veiculos = len(df)

        if "comitente" not in df.columns and "COMITENTE" not in df.columns:
            log("ERRO: Planilha nao tem coluna COMITENTE")
            return

        coluna_comitente = "COMITENTE" if "COMITENTE" in df.columns else "comitente"
        pasta_temp = os.path.join(PASTA_SCRIPT, "TEMP_DOWNLOADS")
        os.makedirs(pasta_temp, exist_ok=True)

        comitentes = df[coluna_comitente].unique()
        log(f"Comitentes encontrados: {len(comitentes)}")
        for comitente in comitentes:
            if pd.notna(comitente):
                os.makedirs(os.path.join(pasta_base, str(comitente).strip()), exist_ok=True)

        log(f"Total de veiculos: {total_veiculos}")
        downloads_por_minuto = 0
        timestamp_minuto_atual = time.time()
        sucessos = 0
        falhas = 0

        profile_dir = os.path.join(PASTA_SCRIPT, "chrome_profile_undetected")
        os.makedirs(profile_dir, exist_ok=True)
        options = uc.ChromeOptions()
        options.add_argument(f"--user-data-dir={profile_dir}")
        options.add_experimental_option(
            "prefs",
            {
                "download.default_directory": pasta_temp,
                "download.prompt_for_download": False,
                "plugins.always_open_pdf_externally": True,
                "profile.default_content_setting_values.automatic_downloads": 1,
            },
        )
        for arg in (
            "--disable-blink-features=AutomationControlled",
            "--disable-features=VizDisplayCompositor",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-popup-blocking",
            "--start-maximized",
            "--no-sandbox",
            "--disable-dev-shm-usage",
        ):
            options.add_argument(arg)

        log("Iniciando Chrome...")
        versao = _versao_chrome()
        kwargs = {}
        if versao:
            log(f"Chrome {versao} detectado — usando ChromeDriver da mesma versao.")
            kwargs["version_main"] = versao
        try:
            driver = uc.Chrome(options=options, **kwargs)
        except Exception as e:
            log(f"Falha ao iniciar o Chrome: {e}")
            if versao:
                log("Tentando de novo sem forcar a versao do driver...")
                driver = uc.Chrome(options=options)
            else:
                raise
        try:
            log("Abrindo e-CRV...")
            driver.get("https://www.e-crvsp.sp.gov.br/")
            log("Faca o login e va ate IMPRIMIR ATPV.")
            aguardar_login()
            if deve_parar():
                log("Cancelado antes de processar.")
                return

            aba_principal = driver.current_window_handle
            log("Iniciando processamento...")

            for index, veiculo in df.iterrows():
                if deve_parar():
                    log("Processamento interrompido.")
                    break

                renavam = str(veiculo["renavam"]).strip()
                placa = str(veiculo["placa"]).strip()
                comitente = (
                    str(veiculo[coluna_comitente]).strip()
                    if pd.notna(veiculo[coluna_comitente])
                    else "SEM_COMITENTE"
                )
                log(f"[{index + 1}/{total_veiculos}] {placa} - {comitente}")
                progresso(index + 1, total_veiculos, placa, "processando")

                tempo_atual = time.time()
                if tempo_atual - timestamp_minuto_atual >= 60:
                    downloads_por_minuto = 0
                    timestamp_minuto_atual = tempo_atual
                if downloads_por_minuto >= 70:
                    tempo_espera = 60 - (tempo_atual - timestamp_minuto_atual)
                    log(f"Limite de downloads - aguardando {tempo_espera:.0f}s")
                    time.sleep(max(0, tempo_espera))
                    downloads_por_minuto = 0
                    timestamp_minuto_atual = time.time()

                try:
                    driver.switch_to.window(aba_principal)
                    driver.switch_to.default_content()
                    try:
                        driver.switch_to.frame("body")
                    except Exception:
                        frames = driver.find_elements(By.TAG_NAME, "frame")
                        if frames:
                            driver.switch_to.frame(0)

                    campo_renavam = WebDriverWait(driver, 15).until(
                        EC.presence_of_element_located((By.ID, "renavam"))
                    )
                    campo_placa = WebDriverWait(driver, 15).until(
                        EC.presence_of_element_located((By.ID, "placa"))
                    )
                    campo_renavam.clear()
                    campo_renavam.send_keys(renavam)
                    campo_placa.clear()
                    campo_placa.send_keys(placa)
                    try:
                        btn = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable(
                                (By.XPATH, "//*[contains(text(), 'IMPRIMIR')]")
                            )
                        )
                    except Exception:
                        btn = driver.find_element(By.XPATH, "//input[@value='IMPRIMIR']")
                    btn.click()
                    log("Aguardando download...")

                    arquivo_baixado = None
                    espera = 0
                    while espera < 30:
                        if deve_parar():
                            break
                        time.sleep(1)
                        arquivos_pdf = [
                            f
                            for f in os.listdir(pasta_temp)
                            if f.lower().endswith(".pdf")
                        ]
                        if arquivos_pdf:
                            completo = os.path.join(pasta_temp, arquivos_pdf[0])
                            if os.path.exists(completo) and os.path.getsize(completo) > 10000:
                                arquivo_baixado = arquivos_pdf[0]
                                break
                        espera += 1

                    if arquivo_baixado:
                        origem = os.path.join(pasta_temp, arquivo_baixado)
                        if os.path.exists(origem) and os.path.getsize(origem) > 0:
                            pasta_destino = os.path.join(pasta_base, comitente)
                            os.makedirs(pasta_destino, exist_ok=True)
                            nome_novo = f"{placa}.pdf"
                            destino = os.path.join(pasta_destino, nome_novo)
                            n = 1
                            while os.path.exists(destino):
                                nome_novo = f"{placa}_{n}.pdf"
                                destino = os.path.join(pasta_destino, nome_novo)
                                n += 1
                            shutil.move(origem, destino)
                            log(f"Download: {nome_novo}")
                            downloads_por_minuto += 1
                            df.at[index, "processado"] = "Sim"
                            df.at[index, "data_processamento"] = time.strftime(
                                "%Y-%m-%d %H:%M:%S"
                            )
                            sucessos += 1
                            progresso(index + 1, total_veiculos, placa, "ok")
                        else:
                            log("Arquivo vazio")
                            falhas += 1
                            progresso(index + 1, total_veiculos, placa, "falha")
                    else:
                        log("Download nao detectado")
                        falhas += 1
                        progresso(index + 1, total_veiculos, placa, "falha")
                        if index < total_veiculos - 1 and not deve_parar():
                            if not perguntar_continuar("Download nao detectado. Continuar?"):
                                break
                except Exception as e:
                    log(f"Erro: {e}")
                    falhas += 1
                    progresso(index + 1, total_veiculos, placa, "falha")
                    if index < total_veiculos - 1 and not deve_parar():
                        if not perguntar_continuar(f"Erro em {placa}. Continuar?"):
                            break

            relatorio = os.path.join(PASTA_SCRIPT, "RELATORIO.xlsx")
            df.to_excel(relatorio, index=False)
            log(f"Relatorio salvo em: {relatorio}")
            log(f"Resumo: {sucessos} sucessos, {falhas} falhas")
        finally:
            if driver is not None:
                try:
                    driver.quit()
                except Exception:
                    pass
                log("Chrome fechado.")
            try:
                shutil.rmtree(pasta_temp)
                log("Pasta temp limpa")
            except Exception:
                pass
    except Exception as e:
        log(f"Erro: {e}")


# ---------------------------------------------------------------------------
# Protocolos Word
# ---------------------------------------------------------------------------

def _hex_rgb(cell) -> str | None:
    fill = cell.fill
    if not fill or fill.fill_type in (None, "none"):
        return None
    rgb = getattr(fill.fgColor, "rgb", None)
    if rgb is None:
        return None
    return str(rgb).upper()


def celula_verde(cell) -> bool:
    rgb = _hex_rgb(cell)
    if not rgb:
        return False
    if any(verde in rgb for verde in VERDE_HEX):
        return True
    hex6 = rgb[-6:]
    if len(hex6) != 6 or any(c not in "0123456789ABCDEF" for c in hex6):
        return False
    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    return g >= 140 and g > r + 30 and g > b + 30


def linha_verde(ws, row: int) -> bool:
    for col in range(1, ws.max_column + 1):
        if celula_verde(ws.cell(row, col)):
            return True
    return False


def _norm_header(value) -> str:
    if value is None:
        return ""
    texto = str(value).strip().upper()
    return re.sub(r"\s+", " ", texto)


def mapear_colunas(ws) -> dict[str, int]:
    mapa = {}
    for col in range(1, ws.max_column + 1):
        chave = _norm_header(ws.cell(1, col).value)
        if chave and chave not in mapa:
            mapa[chave] = col
    return mapa


def formatar_data(valor) -> str:
    if valor is None or valor == "":
        return ""
    if isinstance(valor, datetime):
        return valor.strftime("%d/%m/%Y")
    if isinstance(valor, date):
        return valor.strftime("%d/%m/%Y")
    texto = str(valor).strip()
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto[:19], fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return texto


def formatar_lote(valor) -> str:
    if valor is None or valor == "":
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if isinstance(valor, int):
        return str(valor)
    texto = str(valor).strip()
    if re.fullmatch(r"\d+\.0+", texto):
        return texto.split(".")[0]
    return texto


def placa_valida(placa) -> bool:
    if placa is None:
        return False
    texto = str(placa).strip().upper()
    if texto in ("", "PLACA", "NONE", "NAN"):
        return False
    return bool(
        re.fullmatch(r"[A-Z]{3}\d[A-Z0-9]\d{2}", texto)
        or re.fullmatch(r"[A-Z]{3}\d{4}", texto)
    )


def ler_linhas_verdes(caminho_planilha: str) -> list[dict]:
    wb = load_workbook(caminho_planilha, data_only=True)
    ws = wb.active
    colunas = mapear_colunas(ws)
    col_placa = colunas.get("PLACA")
    col_data = colunas.get("DATA LEILAO") or colunas.get("DATA LEILÃO")
    col_lote = colunas.get("LOTE")
    if not col_placa or not col_data or not col_lote:
        raise ValueError(f"Planilha sem PLACA / DATA LEILAO / LOTE: {caminho_planilha}")
    registros = []
    for row in range(2, ws.max_row + 1):
        if not linha_verde(ws, row):
            continue
        placa = ws.cell(row, col_placa).value
        if not placa_valida(placa):
            continue
        registros.append(
            {
                "placa": str(placa).strip().upper(),
                "data_leilao": formatar_data(ws.cell(row, col_data).value),
                "lote": formatar_lote(ws.cell(row, col_lote).value),
            }
        )
    registros.sort(
        key=lambda item: (
            int(item["lote"]) if str(item["lote"]).isdigit() else 10**9,
            item["placa"],
        )
    )
    return registros


def comitente_da_pasta(nome_pasta: str) -> str | None:
    primeiro = nome_pasta.strip().split()[0].lower()
    return COMITENTES_PROTOCOLO.get(primeiro)


def achar_planilha(pasta: str) -> str | None:
    for nome in os.listdir(pasta):
        if nome.startswith("~$"):
            continue
        if nome.lower().endswith((".xlsx", ".xlsm")):
            return os.path.join(pasta, nome)
    return None


def set_cell_text(cell, texto: str) -> None:
    if cell.paragraphs and cell.paragraphs[0].runs:
        cell.paragraphs[0].runs[0].text = str(texto)
        for run in cell.paragraphs[0].runs[1:]:
            run.text = ""
        return
    cell.text = str(texto)


def _borda(edge: str, tamanho: str = "4") -> OxmlElement:
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), tamanho)
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")
    return el


def aplicar_bordas_planilha(table) -> None:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        table._tbl.insert(0, tbl_pr)
    existente = tbl_pr.find(qn("w:tblBorders"))
    if existente is not None:
        tbl_pr.remove(existente)
    tbl_borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tbl_borders.append(_borda(edge))
    tbl_pr.append(tbl_borders)
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            velho = tc_pr.find(qn("w:tcBorders"))
            if velho is not None:
                tc_pr.remove(velho)
            tc_borders = OxmlElement("w:tcBorders")
            for edge in ("top", "left", "bottom", "right"):
                tc_borders.append(_borda(edge))
            tc_pr.append(tc_borders)


def repetir_cabecalho(table) -> None:
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


def ajustar_linhas_tabela(table, quantidade_dados: int) -> None:
    if len(table.rows) - 1 < 1:
        raise ValueError("Tabela do protocolo nao tem linha de modelo.")
    modelo = table.rows[1]._tr
    while len(table.rows) - 1 < quantidade_dados:
        table._tbl.append(copy.deepcopy(modelo))
    while len(table.rows) - 1 > quantidade_dados:
        table._tbl.remove(table.rows[-1]._tr)


def preencher_protocolo(modelo: str, comitente: str, registros: list[dict], destino: str) -> str:
    doc = Document(modelo)
    if not doc.tables:
        raise ValueError("O PROTOCOLO.docx nao tem tabela.")
    table = doc.tables[0]
    ajustar_linhas_tabela(table, len(registros))
    for i, item in enumerate(registros, start=1):
        row = table.rows[i]
        set_cell_text(row.cells[0], comitente)
        set_cell_text(row.cells[1], item["data_leilao"])
        set_cell_text(row.cells[2], item["lote"])
        set_cell_text(row.cells[3], item["placa"])
    aplicar_bordas_planilha(table)
    repetir_cabecalho(table)
    try:
        doc.save(destino)
    except PermissionError:
        raiz, ext = os.path.splitext(destino)
        destino_alt = raiz + "_NOVO" + ext
        doc.save(destino_alt)
        return destino_alt
    return destino


def gerar_protocolos(pasta_base: str | None = None, modelo: str | None = None, log=None) -> list[str]:
    def _log(msg: str) -> None:
        (log or print)(msg)

    pasta_base = pasta_base or PASTA_PDFS
    modelo = modelo or MODELO_PROTOCOLO
    if not os.path.isfile(modelo):
        raise FileNotFoundError(f"Modelo nao encontrado: {modelo}")
    if not os.path.isdir(pasta_base):
        raise FileNotFoundError(f"Pasta nao encontrada: {pasta_base}")

    gerados = []
    for nome_pasta in sorted(os.listdir(pasta_base)):
        caminho_pasta = os.path.join(pasta_base, nome_pasta)
        if not os.path.isdir(caminho_pasta):
            continue
        comitente = comitente_da_pasta(nome_pasta)
        if not comitente:
            _log(f"[pular] Sem protocolo para: {nome_pasta}")
            continue
        planilha = achar_planilha(caminho_pasta)
        if not planilha:
            _log(f"[aviso] Sem planilha em: {nome_pasta}")
            continue
        registros = ler_linhas_verdes(planilha)
        if not registros:
            _log(f"[aviso] Nenhuma linha verde em: {os.path.basename(planilha)}")
            continue
        destino = os.path.join(caminho_pasta, "PROTOCOLO.docx")
        destino = preencher_protocolo(modelo, comitente, registros, destino)
        gerados.append(destino)
        _log(f"[ok] {comitente}: {len(registros)} placas -> {destino}")
    return gerados


# ---------------------------------------------------------------------------
# Impressao
# ---------------------------------------------------------------------------

def listar_impressoras() -> list[str]:
    import win32print

    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    nomes = [item[2] for item in win32print.EnumPrinters(flags)]
    reais = sorted((n for n in nomes if not _eh_virtual(n)), key=str.lower)
    virtuais = sorted((n for n in nomes if _eh_virtual(n)), key=str.lower)
    return reais + virtuais


def _eh_virtual(nome: str) -> bool:
    baixo = nome.lower()
    return any(p in baixo for p in IMPRESSORAS_VIRTUAIS)


def impressora_padrao() -> str:
    import win32print

    nomes = listar_impressoras()
    for nome in nomes:
        if "laserjet" in nome.lower() or "hp " in nome.lower():
            if not _eh_virtual(nome):
                return nome
    atual = win32print.GetDefaultPrinter()
    if atual and not _eh_virtual(atual):
        return atual
    for nome in nomes:
        if not _eh_virtual(nome):
            return nome
    return atual or ""


def achar_protocolo(pasta: str) -> str | None:
    candidatos = []
    for nome in os.listdir(pasta):
        if nome.startswith("~$"):
            continue
        baixo = nome.lower()
        if baixo.endswith(".docx") and "protocolo" in baixo:
            candidatos.append(os.path.join(pasta, nome))
    for caminho in candidatos:
        if os.path.basename(caminho).lower() == "protocolo.docx":
            return caminho
    return candidatos[0] if candidatos else None


def listar_pdfs_por_modificacao(pasta: str) -> list[str]:
    arquivos = []
    for nome in os.listdir(pasta):
        if nome.startswith("~$"):
            continue
        caminho = os.path.join(pasta, nome)
        if not os.path.isfile(caminho):
            continue
        ext = os.path.splitext(nome)[1].lower()
        if ext in EXTENSOES_PLANILHA or ext != ".pdf":
            continue
        arquivos.append(caminho)
    arquivos.sort(key=lambda p: os.path.getmtime(p))
    return arquivos


def pastas_com_protocolo(pasta_base: str | None = None) -> list[str]:
    pasta_base = pasta_base or PASTA_PDFS
    if not os.path.isdir(pasta_base):
        return []
    saida = []
    for nome in sorted(os.listdir(pasta_base)):
        caminho = os.path.join(pasta_base, nome)
        if os.path.isdir(caminho) and comitente_da_pasta(nome):
            saida.append(caminho)
    return saida


def montar_fila(
    pasta_base: str | None = None,
    incluir_protocolos: bool = True,
    incluir_pdfs: bool = True,
    vias_protocolo: int = 2,
) -> list[dict]:
    vias_protocolo = max(1, int(vias_protocolo))
    fila = []
    for pasta in pastas_com_protocolo(pasta_base):
        comitente = comitente_da_pasta(os.path.basename(pasta)) or os.path.basename(pasta)
        if incluir_protocolos:
            protocolo = achar_protocolo(pasta)
            if protocolo:
                for via in range(1, vias_protocolo + 1):
                    fila.append(
                        {
                            "tipo": "protocolo",
                            "caminho": protocolo,
                            "copias": 1,
                            "via": via,
                            "vias_total": vias_protocolo,
                            "comitente": comitente,
                            "pasta": pasta,
                        }
                    )
        if incluir_pdfs:
            for pdf in listar_pdfs_por_modificacao(pasta):
                fila.append(
                    {
                        "tipo": "pdf",
                        "caminho": pdf,
                        "copias": 1,
                        "via": 1,
                        "vias_total": 1,
                        "comitente": comitente,
                        "pasta": pasta,
                    }
                )
    return fila


def _imprimir_pdf(caminho: str, impressora: str) -> None:
    if not os.path.isfile(PDF_TO_PRINTER):
        raise FileNotFoundError("PDFtoPrinter nao encontrado em tools\\PDFtoPrinter.exe")
    if _eh_virtual(impressora):
        raise RuntimeError(
            f"A impressora '{impressora}' grava ficheiro em vez de imprimir. "
            "Escolha a HP LaserJet."
        )
    caminho = os.path.abspath(caminho)
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    cmd = [
        PDF_TO_PRINTER,
        caminho,
        impressora,
        "copies=1",
        "/s",
        "/no-autotray",
    ]
    resultado = subprocess.run(cmd, timeout=180, creationflags=flags)
    if resultado.returncode not in (0, None):
        raise RuntimeError(
            f"PDFtoPrinter falhou ({resultado.returncode}) em {os.path.basename(caminho)}"
        )
    time.sleep(1.2)


def _docx_para_pdf(caminho_docx: str, pasta_temp: str, comitente: str = "") -> str:
    import hashlib
    import win32com.client

    chave = hashlib.md5(os.path.abspath(caminho_docx).encode("utf-8")).hexdigest()[:10]
    seguro = re.sub(r"[^A-Za-z0-9_-]+", "_", comitente or "protocolo")
    destino = os.path.join(pasta_temp, f"{seguro}_{chave}.pdf")
    if os.path.isfile(destino) and os.path.getsize(destino) > 1000:
        if os.path.getmtime(destino) >= os.path.getmtime(caminho_docx):
            return destino
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(caminho_docx), ReadOnly=True)
        doc.SaveAs(os.path.abspath(destino), FileFormat=17)
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
    time.sleep(0.4)
    if not os.path.isfile(destino) or os.path.getsize(destino) < 1000:
        raise RuntimeError(f"Nao foi possivel converter {caminho_docx} para PDF.")
    return destino


def imprimir_fila(
    impressora: str | None = None,
    pasta_base: str | None = None,
    log=print,
    deve_parar=None,
    progresso=None,
    incluir_protocolos: bool = True,
    incluir_pdfs: bool = True,
    vias_protocolo: int = 2,
) -> int:
    if deve_parar is None:
        deve_parar = lambda: False
    if progresso is None:
        progresso = lambda *_a: None

    impressora = impressora or impressora_padrao()
    if not impressora:
        raise RuntimeError("Nenhuma impressora encontrada.")
    if _eh_virtual(impressora):
        raise RuntimeError(
            f"A impressora '{impressora}' abre o Explorador para gravar PDF. "
            "Selecione a HP LaserJet Professional P1606dn."
        )

    import win32print

    anterior = win32print.GetDefaultPrinter()
    try:
        win32print.SetDefaultPrinter(impressora)
    except Exception:
        anterior = None

    try:
        return _imprimir_fila_interno(
            impressora,
            pasta_base,
            log,
            deve_parar,
            progresso,
            incluir_protocolos,
            incluir_pdfs,
            vias_protocolo,
        )
    finally:
        if anterior:
            try:
                win32print.SetDefaultPrinter(anterior)
            except Exception:
                pass


def _imprimir_fila_interno(
    impressora,
    pasta_base,
    log,
    deve_parar,
    progresso,
    incluir_protocolos,
    incluir_pdfs,
    vias_protocolo,
) -> int:
    fila = montar_fila(
        pasta_base,
        incluir_protocolos=incluir_protocolos,
        incluir_pdfs=incluir_pdfs,
        vias_protocolo=vias_protocolo,
    )
    if not fila:
        log("Nada para imprimir nas pastas Allianz / Bradesco / Daycoval / Pan.")
        return 0

    n_prot = sum(1 for i in fila if i["tipo"] == "protocolo")
    n_pdf = sum(1 for i in fila if i["tipo"] == "pdf")
    log(f"Impressora: {impressora}")
    log(
        f"Fila: {n_prot} via(s) de protocolo + {n_pdf} PDF(s). "
        f"Cada via do protocolo e um envio separado (a HP ignora copias=2)."
    )

    pasta_temp = tempfile.mkdtemp(prefix="protocolo_print_")
    cache_pdf = {}
    enviados = 0
    total = len(fila)
    try:
        for i, item in enumerate(fila, start=1):
            if deve_parar():
                log("Impressao interrompida.")
                break
            nome = os.path.basename(item["caminho"])
            progresso(i, total, nome, item["tipo"])
            if item["tipo"] == "protocolo":
                log(
                    f"[{i}/{total}] {item['comitente']} | protocolo via "
                    f"{item['via']}/{item['vias_total']} | {nome}"
                )
                chave = item["caminho"]
                if chave not in cache_pdf:
                    log("  Convertendo protocolo para PDF...")
                    cache_pdf[chave] = _docx_para_pdf(
                        chave, pasta_temp, item["comitente"]
                    )
                    log(f"  PDF temporario: {os.path.basename(cache_pdf[chave])}")
                _imprimir_pdf(cache_pdf[chave], impressora)
            else:
                log(f"[{i}/{total}] {item['comitente']} | PDF | {nome}")
                _imprimir_pdf(item["caminho"], impressora)
            enviados += 1
        time.sleep(1.5)
    finally:
        shutil.rmtree(pasta_temp, ignore_errors=True)

    log(f"Envio concluido: {enviados}/{total}")
    return enviados


# ---------------------------------------------------------------------------
# Interface
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Gerador de ATPV e Protocolos")
        self.geometry("960x800")
        self.minsize(720, 520)
        self.configure(bg=COR_FUNDO)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=3)
        self.rowconfigure(2, weight=2)

        self.planilha_var = tk.StringVar(
            value=PLANILHA_PADRAO if os.path.isfile(PLANILHA_PADRAO) else ""
        )
        self.status_var = tk.StringVar(value="Pronto.")
        self.progresso_var = tk.StringVar(value="0 / 0")
        self.auto_protocolo = tk.BooleanVar(value=True)
        self.impressora_var = tk.StringVar()
        self.vias_protocolo = tk.IntVar(value=2)

        self._rodando = False
        self._parar = threading.Event()
        self._login_ok = threading.Event()
        self._continuar_resposta = None
        self._continuar_evento = threading.Event()

        self._montar_estilo()
        self._montar_ui()
        self._atualizar_resumo_planilha()
        self._carregar_impressoras()
        self.protocol("WM_DELETE_WINDOW", self._ao_fechar)

    def _montar_estilo(self) -> None:
        estilo = ttk.Style(self)
        try:
            estilo.theme_use("vista")
        except tk.TclError:
            estilo.theme_use("clam")
        estilo.configure("TFrame", background=COR_FUNDO)
        estilo.configure("Card.TFrame", background=COR_PAINEL)
        estilo.configure("TLabel", background=COR_FUNDO, foreground=COR_TEXTO, font=("Segoe UI", 10))
        estilo.configure("Card.TLabel", background=COR_PAINEL, foreground=COR_TEXTO, font=("Segoe UI", 10))
        estilo.configure("Titulo.TLabel", background=COR_FUNDO, foreground=COR_AZUL, font=("Segoe UI Semibold", 18))
        estilo.configure("Sub.TLabel", background=COR_FUNDO, foreground=COR_SUAVE, font=("Segoe UI", 10))
        estilo.configure("CardTitulo.TLabel", background=COR_PAINEL, foreground=COR_AZUL, font=("Segoe UI Semibold", 11))
        estilo.configure("TButton", font=("Segoe UI", 10), padding=(10, 7))
        estilo.configure("Horizontal.TProgressbar", troughcolor="#E6ECEF", background=COR_VERDE)

    def _card(self, parent):
        externo = tk.Frame(parent, bg=COR_BORDA, bd=0)
        interno = ttk.Frame(externo, style="Card.TFrame", padding=16)
        interno.pack(fill="both", expand=True, padx=1, pady=1)
        return externo, interno

    def _montar_ui(self) -> None:
        header = ttk.Frame(self, padding=(18, 14, 18, 8))
        header.grid(row=0, column=0, sticky="ew")
        ttk.Label(header, text="Gerador de ATPV e Protocolos", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Baixa ATPVs, gera protocolos e imprime — tudo neste programa.",
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        meio = ttk.Frame(self)
        meio.grid(row=1, column=0, sticky="nsew", padx=18)
        meio.columnconfigure(0, weight=1)
        meio.rowconfigure(0, weight=1)

        self._canvas = tk.Canvas(meio, bg=COR_FUNDO, highlightthickness=0, bd=0)
        vsb = ttk.Scrollbar(meio, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=vsb.set)
        self._canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        raiz = ttk.Frame(self._canvas, style="TFrame")
        self._inner_id = self._canvas.create_window((0, 0), window=raiz, anchor="nw")
        raiz.columnconfigure(0, weight=1)

        def _inner_cfg(_event=None) -> None:
            self._canvas.configure(scrollregion=self._canvas.bbox("all"))

        def _canvas_cfg(event) -> None:
            self._canvas.itemconfigure(self._inner_id, width=event.width)
            wrap = max(400, event.width - 40)
            for lbl in getattr(self, "_labels_wrap", []):
                lbl.configure(wraplength=wrap)

        raiz.bind("<Configure>", _inner_cfg)
        self._canvas.bind("<Configure>", _canvas_cfg)
        self._canvas.bind("<Enter>", lambda _e: self._canvas.bind_all("<MouseWheel>", self._on_mousewheel))
        self._canvas.bind("<Leave>", lambda _e: self._canvas.unbind_all("<MouseWheel>"))

        self._labels_wrap = []

        card1, c1 = self._card(raiz)
        card1.pack(fill="x", pady=(0, 12))
        ttk.Label(c1, text="1. Planilha de veículos", style="CardTitulo.TLabel").pack(anchor="w")
        lbl1 = ttk.Label(
            c1,
            text="Colunas necessárias: renavam, placa, comitente",
            style="Card.TLabel",
            foreground=COR_SUAVE,
        )
        lbl1.pack(anchor="w", pady=(2, 8))
        self._labels_wrap.append(lbl1)
        linha = ttk.Frame(c1, style="Card.TFrame")
        linha.pack(fill="x")
        ttk.Entry(linha, textvariable=self.planilha_var).pack(side="left", fill="x", expand=True)
        ttk.Button(linha, text="Procurar", command=self._escolher_planilha).pack(side="left", padx=(8, 0))
        self.lbl_resumo = ttk.Label(c1, text="", style="Card.TLabel")
        self.lbl_resumo.pack(anchor="w", pady=(8, 0))
        self.planilha_var.trace_add("write", lambda *_: self._atualizar_resumo_planilha())

        card2, c2 = self._card(raiz)
        card2.pack(fill="x", pady=(0, 12))
        ttk.Label(c2, text="2. Download das ATPVs", style="CardTitulo.TLabel").pack(anchor="w")
        lbl2 = ttk.Label(
            c2,
            text="O Chrome abre no e-CRV. Faça o login, vá em Imprimir ATPV e clique no botão amarelo.",
            style="Card.TLabel",
            foreground=COR_SUAVE,
        )
        lbl2.pack(anchor="w", pady=(2, 10))
        self._labels_wrap.append(lbl2)
        botoes = ttk.Frame(c2, style="Card.TFrame")
        botoes.pack(fill="x")
        self.btn_iniciar = ttk.Button(
            botoes, text="Iniciar Chrome e baixar ATPVs", command=self._iniciar_atpv
        )
        self.btn_iniciar.pack(side="left")
        self.btn_login = ttk.Button(
            botoes, text="Já estou em Imprimir ATPV", command=self._confirmar_login, state="disabled"
        )
        self.btn_login.pack(side="left", padx=8)
        self.btn_parar = ttk.Button(botoes, text="Parar", command=self._parar_processo, state="disabled")
        self.btn_parar.pack(side="left")
        prog = ttk.Frame(c2, style="Card.TFrame")
        prog.pack(fill="x", pady=(12, 0))
        self.barra = ttk.Progressbar(prog, mode="determinate")
        self.barra.pack(side="left", fill="x", expand=True)
        ttk.Label(prog, textvariable=self.progresso_var, style="Card.TLabel", width=12).pack(
            side="left", padx=(10, 0)
        )

        card3, c3 = self._card(raiz)
        card3.pack(fill="x", pady=(0, 12))
        ttk.Label(c3, text="3. Protocolos Word", style="CardTitulo.TLabel").pack(anchor="w")
        ttk.Checkbutton(
            c3,
            text="Gerar protocolos automaticamente ao terminar os downloads",
            variable=self.auto_protocolo,
        ).pack(anchor="w", pady=(8, 10))
        linha3 = ttk.Frame(c3, style="Card.TFrame")
        linha3.pack(fill="x")
        self.btn_protocolo = ttk.Button(
            linha3, text="Gerar protocolos agora", command=self._gerar_protocolos
        )
        self.btn_protocolo.pack(side="left")
        ttk.Button(linha3, text="Abrir pasta dos PDFs", command=self._abrir_pasta_pdfs).pack(
            side="left", padx=8
        )

        card4, c4 = self._card(raiz)
        card4.pack(fill="x", pady=(0, 12))
        ttk.Label(c4, text="4. Impressão", style="CardTitulo.TLabel").pack(anchor="w")
        lbl4 = ttk.Label(
            c4,
            text="A HP LaserJet ignora “2 cópias” num único envio. Cada via do protocolo é impressa à parte. Planilhas não entram.",
            style="Card.TLabel",
            foreground=COR_SUAVE,
        )
        lbl4.pack(anchor="w", pady=(2, 8))
        self._labels_wrap.append(lbl4)
        linha_imp = ttk.Frame(c4, style="Card.TFrame")
        linha_imp.pack(fill="x")
        ttk.Label(linha_imp, text="Impressora:", style="Card.TLabel").pack(side="left")
        self.combo_impressora = ttk.Combobox(
            linha_imp, textvariable=self.impressora_var, state="readonly"
        )
        self.combo_impressora.pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(linha_imp, text="Atualizar", command=self._carregar_impressoras).pack(side="left")

        linha_vias = ttk.Frame(c4, style="Card.TFrame")
        linha_vias.pack(fill="x", pady=(10, 0))
        ttk.Label(linha_vias, text="Vias de cada protocolo:", style="Card.TLabel").pack(side="left")
        ttk.Spinbox(linha_vias, from_=1, to=10, width=5, textvariable=self.vias_protocolo).pack(
            side="left", padx=8
        )

        linha_imp2 = ttk.Frame(c4, style="Card.TFrame")
        linha_imp2.pack(fill="x", pady=(12, 0))
        linha_imp2.columnconfigure((0, 1, 2), weight=1)
        estilo_btn = {
            "font": ("Segoe UI", 10),
            "bg": "#E8EEF2",
            "fg": "#1F2A33",
            "activebackground": "#D5DDE3",
            "activeforeground": "#1F2A33",
            "relief": "groove",
            "bd": 1,
            "padx": 12,
            "pady": 6,
            "cursor": "hand2",
        }
        self.btn_imp_prot = tk.Button(
            linha_imp2,
            text="Imprimir somente protocolos",
            command=self._imprimir_so_protocolos,
            **estilo_btn,
        )
        self.btn_imp_prot.grid(row=0, column=0, sticky="ew", padx=(0, 8), pady=2)
        self.btn_imprimir = tk.Button(
            linha_imp2,
            text="Imprimir protocolos + ATPVs",
            command=self._imprimir_tudo,
            **estilo_btn,
        )
        self.btn_imprimir.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=2)
        self.btn_ver_fila = tk.Button(
            linha_imp2, text="Ver fila (sem imprimir)", command=self._ver_fila, **estilo_btn
        )
        self.btn_ver_fila.grid(row=0, column=2, sticky="ew", pady=2)

        rodape = ttk.Frame(self, padding=(18, 8, 18, 12))
        rodape.grid(row=2, column=0, sticky="nsew")
        rodape.columnconfigure(0, weight=1)
        rodape.rowconfigure(0, weight=1)
        card5, c5 = self._card(rodape)
        card5.grid(row=0, column=0, sticky="nsew")
        c5.pack_propagate(True)
        ttk.Label(c5, text="Log", style="CardTitulo.TLabel").pack(anchor="w")
        self.log_txt = tk.Text(
            c5,
            height=6,
            wrap="word",
            font=("Consolas", 9),
            bg="#0F1C24",
            fg="#D7E6DC",
            insertbackground="#D7E6DC",
            relief="flat",
            padx=10,
            pady=8,
        )
        self.log_txt.pack(fill="both", expand=True, pady=(8, 0))
        self.log_txt.configure(state="disabled")
        ttk.Label(rodape, textvariable=self.status_var, style="Sub.TLabel").grid(
            row=1, column=0, sticky="w", pady=(8, 0)
        )

    def _on_mousewheel(self, event) -> None:
        self._canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def log(self, mensagem: str) -> None:
        self.after(0, lambda m=mensagem: self._log_ui(m))

    def _log_ui(self, mensagem: str) -> None:
        self.log_txt.configure(state="normal")
        self.log_txt.insert("end", mensagem.rstrip() + "\n")
        self.log_txt.see("end")
        self.log_txt.configure(state="disabled")
        self.status_var.set(mensagem)

    def _vias(self) -> int:
        try:
            return max(1, int(self.vias_protocolo.get()))
        except (tk.TclError, ValueError, TypeError):
            return 2

    def _ocupado(self, valor: bool) -> None:
        estado = "disabled" if valor else "normal"
        self.btn_iniciar.configure(state=estado)
        self.btn_protocolo.configure(state=estado)
        self.btn_imprimir.configure(state=estado)
        self.btn_imp_prot.configure(state=estado)
        self.btn_parar.configure(state="normal" if valor else "disabled")
        if not valor:
            self.btn_login.configure(state="disabled")

    def _escolher_planilha(self) -> None:
        caminho = filedialog.askopenfilename(
            title="Selecionar planilha",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
            initialdir=PASTA_SCRIPT,
        )
        if caminho:
            self.planilha_var.set(caminho)

    def _atualizar_resumo_planilha(self) -> None:
        caminho = self.planilha_var.get().strip()
        if not caminho or not os.path.isfile(caminho):
            self.lbl_resumo.configure(text="Nenhuma planilha selecionada.")
            return
        try:
            df = pd.read_excel(caminho)
            cols = ", ".join(str(c) for c in df.columns)
            self.lbl_resumo.configure(text=f"{len(df)} veículos  |  colunas: {cols}")
        except Exception as e:
            self.lbl_resumo.configure(text=f"Não foi possível ler a planilha: {e}")

    def _set_progresso(self, atual: int, total: int) -> None:
        def _ui() -> None:
            self.barra["maximum"] = max(total, 1)
            self.barra["value"] = atual
            self.progresso_var.set(f"{atual} / {total}")

        self.after(0, _ui)

    def _iniciar_atpv(self) -> None:
        if self._rodando:
            return
        planilha = self.planilha_var.get().strip()
        if not planilha or not os.path.isfile(planilha):
            messagebox.showerror("Planilha", "Selecione a planilha de veículos.")
            return
        self._rodando = True
        self._parar.clear()
        self._login_ok.clear()
        self._ocupado(True)
        self._set_progresso(0, 0)
        self.log("Iniciando download das ATPVs...")
        threading.Thread(target=self._thread_atpv, args=(planilha,), daemon=True).start()

    def _thread_atpv(self, planilha: str) -> None:
        try:
            baixar_atpvs(
                planilha,
                pasta_base=PASTA_PDFS,
                log=self.log,
                aguardar_login=self._aguardar_login,
                perguntar_continuar=self._perguntar_continuar,
                deve_parar=self._parar.is_set,
                progresso=self._on_progresso,
            )
            if self.auto_protocolo.get():
                if self._parar.is_set():
                    self.log("Download interrompido. Gerando protocolos com o que ja existe...")
                else:
                    self.log("Downloads concluidos. Gerando protocolos automaticamente...")
                self._executar_protocolos(avisar=True)
        except Exception as e:
            self.log(f"Erro geral: {e}")
        finally:
            self.after(0, self._fim_atpv)

    def _aguardar_login(self) -> None:
        self.after(0, lambda: self.btn_login.configure(state="normal"))
        self.log("Aguardando confirmação: faça o login e clique em 'Já estou em Imprimir ATPV'.")
        while not self._login_ok.is_set() and not self._parar.is_set():
            self._login_ok.wait(timeout=0.3)

    def _confirmar_login(self) -> None:
        self.btn_login.configure(state="disabled")
        self.log("Login confirmado. Processando veículos...")
        self._login_ok.set()

    def _perguntar_continuar(self, mensagem: str) -> bool:
        self._continuar_evento.clear()
        self._continuar_resposta = False

        def _ui() -> None:
            self._continuar_resposta = messagebox.askyesno("Continuar?", mensagem)
            self._continuar_evento.set()

        self.after(0, _ui)
        self._continuar_evento.wait()
        return bool(self._continuar_resposta)

    def _on_progresso(self, atual: int, total: int, placa: str, status: str) -> None:
        self._set_progresso(atual, total)
        if status != "processando":
            self.log(f"{placa}: {status}")

    def _parar_processo(self) -> None:
        if not self._rodando:
            return
        self._parar.set()
        self._login_ok.set()
        self.log("Pedido de parada enviado...")
        self.btn_parar.configure(state="disabled")

    def _fim_atpv(self) -> None:
        self._rodando = False
        self._ocupado(False)
        self.status_var.set("Download finalizado (ou interrompido).")

    def _gerar_protocolos(self) -> None:
        if self._rodando:
            messagebox.showinfo("Aguarde", "Espere o processo atual terminar.")
            return
        self.btn_protocolo.configure(state="disabled")
        self.log("Gerando protocolos...")
        threading.Thread(target=self._thread_protocolos, daemon=True).start()

    def _thread_protocolos(self) -> None:
        try:
            self._executar_protocolos(avisar=True)
        finally:
            self.after(0, lambda: self.btn_protocolo.configure(state="normal"))

    def _executar_protocolos(self, avisar: bool = True) -> None:
        try:
            arquivos = gerar_protocolos(log=self.log)
            if arquivos:
                self.log(f"Protocolos gerados: {len(arquivos)}")
                if avisar:
                    self.after(
                        0,
                        lambda n=len(arquivos): messagebox.showinfo(
                            "Protocolos",
                            f"{n} protocolo(s) gerado(s) nas pastas dos comitentes.",
                        ),
                    )
            else:
                self.log("Nenhum protocolo gerado.")
                if avisar:
                    self.after(
                        0,
                        lambda: messagebox.showwarning(
                            "Protocolos",
                            "Nenhum protocolo gerado. Confira pastas Allianz, Bradesco, Daycoval ou Pan.",
                        ),
                    )
        except Exception as e:
            self.log(f"Erro ao gerar protocolos: {e}")
            if avisar:
                self.after(0, lambda err=str(e): messagebox.showerror("Protocolos", err))

    def _carregar_impressoras(self) -> None:
        try:
            nomes = listar_impressoras()
        except Exception as e:
            self.log(f"Nao foi possivel listar impressoras: {e}")
            return
        self.combo_impressora["values"] = nomes
        atual = self.impressora_var.get()
        if atual and atual in nomes and not _eh_virtual(atual):
            return
        try:
            preferida = impressora_padrao()
        except Exception:
            preferida = next((n for n in nomes if not _eh_virtual(n)), nomes[0] if nomes else "")
        if preferida:
            self.impressora_var.set(preferida)

    def _ver_fila(self) -> None:
        vias = self._vias()
        fila = montar_fila(incluir_protocolos=True, incluir_pdfs=True, vias_protocolo=vias)
        n_prot = sum(1 for i in fila if i["tipo"] == "protocolo")
        n_pdf = sum(1 for i in fila if i["tipo"] == "pdf")
        self.log(f"Fila: {n_prot} via(s) de protocolo ({vias} por documento) + {n_pdf} PDF(s).")
        for item in fila:
            extra = (
                f" via {item['via']}/{item['vias_total']}"
                if item["tipo"] == "protocolo"
                else ""
            )
            self.log(
                f"  {item['comitente']} | {item['tipo']}{extra} | {os.path.basename(item['caminho'])}"
            )
        if not fila:
            messagebox.showinfo("Fila", "Nada para imprimir.")
            return
        messagebox.showinfo(
            "Fila de impressão",
            f"{n_prot} envio(s) de protocolo ({vias} via(s) cada um)\n"
            f"{n_pdf} ATPV(s) em PDF\n\nNada foi enviado à impressora.",
        )

    def _imprimir_so_protocolos(self) -> None:
        self._iniciar_impressao(incluir_protocolos=True, incluir_pdfs=False)

    def _imprimir_tudo(self) -> None:
        self._iniciar_impressao(incluir_protocolos=True, incluir_pdfs=True)

    def _iniciar_impressao(self, incluir_protocolos: bool, incluir_pdfs: bool) -> None:
        if self._rodando:
            messagebox.showinfo("Aguarde", "Espere o processo atual terminar.")
            return
        impressora = self.impressora_var.get().strip()
        if not impressora:
            messagebox.showerror("Impressora", "Selecione uma impressora.")
            return
        if _eh_virtual(impressora):
            messagebox.showerror(
                "Impressora",
                f"'{impressora}' não imprime em papel — abre o Explorador para gravar um ficheiro.\n\n"
                "Escolha a HP LaserJet Professional P1606dn.",
            )
            return
        vias = self._vias()
        fila = montar_fila(
            incluir_protocolos=incluir_protocolos,
            incluir_pdfs=incluir_pdfs,
            vias_protocolo=vias,
        )
        if not fila:
            messagebox.showwarning("Impressão", "Nada para imprimir.")
            return
        n_prot = sum(1 for i in fila if i["tipo"] == "protocolo")
        n_pdf = sum(1 for i in fila if i["tipo"] == "pdf")
        texto = f"Impressora: {impressora}\n\n"
        if incluir_protocolos:
            texto += f"{n_prot} envio(s) de protocolo ({vias} via(s) de cada um)\n"
        if incluir_pdfs:
            texto += f"{n_pdf} PDF(s) × 1 via (do mais antigo ao mais novo)\n"
        texto += "\nPlanilhas não serão impressas.\n\nEnviar agora?"
        if not messagebox.askyesno("Confirmar impressão", texto):
            return

        self._rodando = True
        self._parar.clear()
        self._ocupado(True)
        self.log(f"Iniciando impressao em {impressora}...")
        threading.Thread(
            target=self._thread_imprimir,
            args=(impressora, incluir_protocolos, incluir_pdfs, vias),
            daemon=True,
        ).start()

    def _thread_imprimir(self, impressora, incluir_protocolos, incluir_pdfs, vias) -> None:
        try:
            imprimir_fila(
                impressora=impressora,
                log=self.log,
                deve_parar=self._parar.is_set,
                progresso=lambda a, t, n, tipo: self._set_progresso(a, t),
                incluir_protocolos=incluir_protocolos,
                incluir_pdfs=incluir_pdfs,
                vias_protocolo=vias,
            )
        except Exception as e:
            self.log(f"Erro na impressao: {e}")
            self.after(0, lambda err=str(e): messagebox.showerror("Impressão", err))
        finally:
            self.after(0, self._fim_impressao)

    def _fim_impressao(self) -> None:
        self._rodando = False
        self._ocupado(False)
        self.status_var.set("Impressao finalizada (ou interrompida).")

    def _abrir_pasta_pdfs(self) -> None:
        os.makedirs(PASTA_PDFS, exist_ok=True)
        if sys.platform.startswith("win"):
            os.startfile(PASTA_PDFS)  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", PASTA_PDFS])

    def _ao_fechar(self) -> None:
        if self._rodando:
            if not messagebox.askyesno("Sair", "Há um processo em andamento. Sair mesmo assim?"):
                return
            self._parar.set()
            self._login_ok.set()
        try:
            self._canvas.unbind_all("<MouseWheel>")
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
