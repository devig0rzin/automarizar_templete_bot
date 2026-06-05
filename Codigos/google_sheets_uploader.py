"""Atualiza uma guia do Google Sheets com dados de um Excel processado."""

from __future__ import annotations

import argparse
import os
import sys
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


SPREADSHEET_ID = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID", "YOUR_SPREADSHEET_ID_HERE")
DEFAULT_SHEET_NAME = "TESTE"
DEFAULT_EXCEL_SHEET = "Templete"
CLIENT_HEADER = "d_cliente_code"
SCOPES = ("https://www.googleapis.com/auth/spreadsheets",)
DATE_HEADERS = {"d_date_of_birth", "today", "tomorrow"}
PTP_OVERVIEW_EXCEL_SHEET = "Overview"
PTP_OVERVIEW_FALLBACK_SHEET = "PTP_PTPR"
PTP_OVERVIEW_GOOGLE_SHEET = "PTP OVERVIEW"
PTP_OVERVIEW_FIRST_HEADER = "today"
PTP_OVERVIEW_LAST_HEADER = "mobile status"
PTP_ALLOWED_CLIENTS = {"211", "213", "505", "813"}
PTP_ALLOWED_CASE_STATUS = {"in collection", "ptp routine program"}
PTP_REQUIRED_DEPARTMENT = "bot"
PTP_REQUIRED_LAST_PROMISE = "yes"
PTP_REQUIRED_PAID_STATE = "unpaid"
APP_ROOT = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent
LOG_DIR = APP_ROOT / "Logs"
LOG_FILE = LOG_DIR / "mba_templates_bot.log"


def registrar_log(mensagem: str) -> None:
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with LOG_FILE.open("a", encoding="utf-8") as arquivo:
            arquivo.write(f"[{timestamp}] {mensagem}\n")
    except Exception:
        pass


def normalizar_header(valor: object) -> str:
    return str(valor or "").strip().casefold()


def normalizar_codigo_cliente(valor: object) -> str:
    texto = str(valor or "").strip()
    if texto.endswith(".0") and texto[:-2].isdigit():
        texto = texto[:-2]
    return texto


def texto_filtro(valor: object) -> str:
    return str(valor or "").strip().casefold()


def indice_obrigatorio(headers_norm: list[str], nome: str) -> int:
    nome_norm = normalizar_header(nome)
    if nome_norm not in headers_norm:
        raise ValueError(f"Coluna obrigatoria nao encontrada no Excel: {nome}")
    return headers_norm.index(nome_norm)


def coluna_para_letra(indice: int) -> str:
    if indice < 1:
        raise ValueError("Indice de coluna invalido.")
    letras = ""
    while indice:
        indice, resto = divmod(indice - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def valor_para_sheets(valor: object) -> str | int | float:
    if valor is None:
        return ""
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(valor, date):
        return valor.strftime("%Y-%m-%d")
    if isinstance(valor, time):
        return valor.strftime("%H:%M:%S")
    return valor


def carregar_linhas_excel(caminho: Path, cliente: str, aba: str = DEFAULT_EXCEL_SHEET) -> tuple[list[str], list[list[Any]]]:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo Excel nao encontrado: {caminho}")

    workbook = load_workbook(caminho, read_only=True, data_only=True)
    try:
        if aba not in workbook.sheetnames:
            raise ValueError(f"Aba '{aba}' nao encontrada no Excel. Abas: {', '.join(workbook.sheetnames)}")
        worksheet = workbook[aba]
        headers = [worksheet.cell(1, coluna).value for coluna in range(1, worksheet.max_column + 1)]
        headers_texto = [str(header or "").strip() for header in headers]
        headers_norm = [normalizar_header(header) for header in headers]
        if CLIENT_HEADER not in headers_norm:
            raise ValueError(f"Coluna obrigatoria nao encontrada no Excel: {CLIENT_HEADER}")
        coluna_cliente = headers_norm.index(CLIENT_HEADER)

        linhas: list[list[Any]] = []
        for row in worksheet.iter_rows(min_row=2, max_col=len(headers_texto), values_only=True):
            if not any(valor not in (None, "") for valor in row):
                continue
            codigo = normalizar_codigo_cliente(row[coluna_cliente])
            if codigo != cliente:
                continue
            linhas.append([valor_para_sheets(valor) for valor in row])
        return headers_texto, linhas
    finally:
        workbook.close()


def localizar_header_linha(worksheet: Any, ultimo_header: str, limite_busca: int = 40) -> tuple[int, int]:
    ultimo_norm = normalizar_header(ultimo_header)
    max_linhas = min(worksheet.max_row or 0, limite_busca)
    for linha in range(1, max_linhas + 1):
        valores = [worksheet.cell(linha, coluna).value for coluna in range(1, worksheet.max_column + 1)]
        headers_norm = [normalizar_header(header) for header in valores]
        if ultimo_norm in headers_norm:
            return linha, headers_norm.index(ultimo_norm) + 1
    raise ValueError(f"Coluna final nao encontrada no Excel: {ultimo_header}")


def carregar_ptp_overview(
    caminho: Path,
    aba: str = PTP_OVERVIEW_EXCEL_SHEET,
    ultimo_header: str = PTP_OVERVIEW_LAST_HEADER,
) -> tuple[list[str], list[list[Any]]]:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo Excel nao encontrado: {caminho}")

    registrar_log(f"PTP Overview: lendo arquivo {caminho}")
    workbook = load_workbook(caminho, read_only=False, data_only=True)
    try:
        registrar_log(f"PTP Overview: abas encontradas: {', '.join(workbook.sheetnames)}")
        abas_candidatas = [aba]
        if PTP_OVERVIEW_FALLBACK_SHEET not in abas_candidatas:
            abas_candidatas.append(PTP_OVERVIEW_FALLBACK_SHEET)
        worksheet = None
        aba_usada = ""
        linha_header = 1
        limite_colunas = 0
        erros: list[str] = []
        for aba_candidata in abas_candidatas:
            if aba_candidata not in workbook.sheetnames:
                erros.append(f"Aba '{aba_candidata}' nao encontrada")
                registrar_log(f"PTP Overview: aba candidata ausente: {aba_candidata}")
                continue
            tentativa = workbook[aba_candidata]
            registrar_log(
                f"PTP Overview: testando aba {aba_candidata} "
                f"({tentativa.max_row} linhas x {tentativa.max_column} colunas)"
            )
            try:
                linha_header, limite_colunas = localizar_header_linha(tentativa, ultimo_header)
            except ValueError as erro:
                erros.append(str(erro))
                registrar_log(f"PTP Overview: {aba_candidata} rejeitada: {erro}")
                continue
            worksheet = tentativa
            aba_usada = aba_candidata
            break
        if worksheet is None:
            registrar_log(f"PTP Overview: falha ao localizar coluna final. Erros: {'; '.join(erros)}")
            raise ValueError("; ".join(erros) or f"Coluna final nao encontrada no Excel: {ultimo_header}")

        headers = [worksheet.cell(linha_header, coluna).value for coluna in range(1, worksheet.max_column + 1)]
        headers_texto = [str(header or "").strip() for header in headers]
        headers_texto = headers_texto[:limite_colunas]
        headers_norm = [normalizar_header(header) for header in headers_texto]
        coluna_cliente = indice_obrigatorio(headers_norm, "Client")
        coluna_status = indice_obrigatorio(headers_norm, "Case status")
        coluna_departamento = indice_obrigatorio(headers_norm, "Department")
        coluna_ultima_promessa = indice_obrigatorio(headers_norm, "Is last promise")
        coluna_pago = indice_obrigatorio(headers_norm, "Paid state")
        registrar_log(
            f"PTP Overview: usando aba {aba_usada}, linha header {linha_header}, "
            f"coluna final {limite_colunas} ({headers_texto[-1] if headers_texto else 'sem header'})"
        )

        linhas: list[list[Any]] = []
        ignoradas = 0
        for row in worksheet.iter_rows(min_row=linha_header + 1, max_col=limite_colunas, values_only=True):
            if not any(valor not in (None, "") for valor in row):
                continue
            cliente = normalizar_codigo_cliente(row[coluna_cliente] if coluna_cliente < len(row) else "")
            status = texto_filtro(row[coluna_status] if coluna_status < len(row) else "")
            departamento = texto_filtro(row[coluna_departamento] if coluna_departamento < len(row) else "")
            ultima_promessa = texto_filtro(row[coluna_ultima_promessa] if coluna_ultima_promessa < len(row) else "")
            pago = texto_filtro(row[coluna_pago] if coluna_pago < len(row) else "")
            if (
                cliente not in PTP_ALLOWED_CLIENTS
                or status not in PTP_ALLOWED_CASE_STATUS
                or departamento != PTP_REQUIRED_DEPARTMENT
                or ultima_promessa != PTP_REQUIRED_LAST_PROMISE
                or pago != PTP_REQUIRED_PAID_STATE
            ):
                ignoradas += 1
                continue
            linhas.append([valor_para_sheets(valor) for valor in row])
        registrar_log(
            "PTP Overview: filtros aplicados "
            f"clientes={sorted(PTP_ALLOWED_CLIENTS)}, status={sorted(PTP_ALLOWED_CASE_STATUS)}, "
            f"department=BOT, is_last_promise=Yes, paid_state=unpaid"
        )
        registrar_log(f"PTP Overview: linhas filtradas={len(linhas)} ignoradas={ignoradas} colunas={len(headers_texto)}")
        return headers_texto, linhas
    finally:
        workbook.close()


def importar_google() -> tuple[Any, Any]:
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
    except ModuleNotFoundError as erro:
        raise RuntimeError(
            "Bibliotecas do Google nao instaladas. Instale com: "
            "python -m pip install google-api-python-client google-auth"
        ) from erro
    return service_account, build


def criar_servico(credentials_path: Path) -> Any:
    if not credentials_path.exists():
        raise FileNotFoundError(f"Credencial Google nao encontrada: {credentials_path}")
    registrar_log(f"Google Sheets: criando servico com credencial {credentials_path}")
    service_account, build = importar_google()
    credentials = service_account.Credentials.from_service_account_file(str(credentials_path), scopes=SCOPES)
    return build("sheets", "v4", credentials=credentials)


def obter_valores(service: Any, spreadsheet_id: str, aba: str) -> list[list[Any]]:
    resposta = service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=f"{aba}!A:ZZ").execute()
    return resposta.get("values", [])


def obter_sheet_id(service: Any, spreadsheet_id: str, aba: str) -> int:
    metadata = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    for sheet in metadata.get("sheets", []):
        properties = sheet.get("properties", {})
        if properties.get("title") == aba:
            return int(properties["sheetId"])
    raise RuntimeError(f"Guia nao encontrada no Google Sheets: {aba}")


def obter_row_count(service: Any, spreadsheet_id: str, aba: str) -> int:
    metadata = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    for sheet in metadata.get("sheets", []):
        properties = sheet.get("properties", {})
        if properties.get("title") == aba:
            return int(properties.get("gridProperties", {}).get("rowCount", 0))
    raise RuntimeError(f"Guia nao encontrada no Google Sheets: {aba}")


def ajustar_total_linhas(service: Any, spreadsheet_id: str, aba: str, total_necessario: int) -> None:
    sheet_id = obter_sheet_id(service, spreadsheet_id, aba)
    row_count = obter_row_count(service, spreadsheet_id, aba)
    if row_count <= total_necessario:
        return
    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={
            "requests": [
                {
                    "deleteDimension": {
                        "range": {
                            "sheetId": sheet_id,
                            "dimension": "ROWS",
                            "startIndex": total_necessario,
                            "endIndex": row_count,
                        }
                    }
                }
            ]
        },
    ).execute()


def garantir_total_linhas(service: Any, spreadsheet_id: str, aba: str, total_necessario: int) -> None:
    sheet_id = obter_sheet_id(service, spreadsheet_id, aba)
    row_count = obter_row_count(service, spreadsheet_id, aba)
    if row_count >= total_necessario:
        return
    registrar_log(f"{aba}: expandindo linhas da grade de {row_count} para {total_necessario}")
    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={
            "requests": [
                {
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": sheet_id,
                            "gridProperties": {"rowCount": total_necessario},
                        },
                        "fields": "gridProperties.rowCount",
                    }
                }
            ]
        },
    ).execute()


def agrupar_linhas_consecutivas(linhas: list[int]) -> list[tuple[int, int]]:
    if not linhas:
        return []
    grupos: list[tuple[int, int]] = []
    inicio = anterior = linhas[0]
    for linha in linhas[1:]:
        if linha == anterior + 1:
            anterior = linha
            continue
        grupos.append((inicio, anterior))
        inicio = anterior = linha
    grupos.append((inicio, anterior))
    return grupos


def alinhar_linhas(headers_excel: list[str], headers_google: list[str], linhas_excel: list[list[Any]]) -> list[list[Any]]:
    indice_excel = {normalizar_header(header): indice for indice, header in enumerate(headers_excel)}
    alinhadas: list[list[Any]] = []
    for linha in linhas_excel:
        nova_linha: list[Any] = []
        for header_google in headers_google:
            indice = indice_excel.get(normalizar_header(header_google))
            nova_linha.append(linha[indice] if indice is not None and indice < len(linha) else "")
        alinhadas.append(nova_linha)
    return alinhadas


def alinhar_linhas_ptp_overview(
    headers_excel: list[str], headers_google: list[str], linhas_excel: list[list[Any]]
) -> list[list[Any]]:
    indice_excel = {normalizar_header(header): indice for indice, header in enumerate(headers_excel)}
    hoje = date.today().strftime("%Y-%m-%d")
    amanha = date.fromordinal(date.today().toordinal() + 1).strftime("%Y-%m-%d")
    aliases = {
        "phone 1": "phone number p=1",
        "phone 2": "phone number p=2",
        "phone number": "phone number contact",
    }
    alinhadas: list[list[Any]] = []
    for linha in linhas_excel:
        nova_linha: list[Any] = []
        for header_google in headers_google:
            header_norm = normalizar_header(header_google)
            if header_norm == "today":
                nova_linha.append(hoje)
                continue
            if header_norm == "tomorrow":
                nova_linha.append(amanha)
                continue
            header_excel = aliases.get(header_norm, header_norm)
            indice = indice_excel.get(header_excel)
            nova_linha.append(linha[indice] if indice is not None and indice < len(linha) else "")
        alinhadas.append(nova_linha)
    return alinhadas


def carregar_linhas_excel_multiplas_abas(
    caminho: Path, cliente: str, abas: list[str]
) -> tuple[list[str], list[list[Any]], dict[str, int]]:
    headers_final: list[str] | None = None
    linhas_final: list[list[Any]] = []
    contagem: dict[str, int] = {}
    for aba in abas:
        headers, linhas = carregar_linhas_excel(caminho, cliente, aba)
        if headers_final is None:
            headers_final = headers
        elif [normalizar_header(h) for h in headers] != [normalizar_header(h) for h in headers_final]:
            raise ValueError(f"A aba '{aba}' tem headers diferentes da primeira aba informada.")
        linhas_final.extend(linhas)
        contagem[aba] = len(linhas)
    return headers_final or [], linhas_final, contagem


def aplicar_formatacao_datas(service: Any, spreadsheet_id: str, aba: str, headers_google: list[str]) -> None:
    sheet_id = obter_sheet_id(service, spreadsheet_id, aba)
    requests = []
    for indice, header in enumerate(headers_google):
        if normalizar_header(header) not in DATE_HEADERS:
            continue
        requests.append(
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "startColumnIndex": indice,
                        "endColumnIndex": indice + 1,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {
                                "type": "DATE",
                                "pattern": "dd/mm/yyyy",
                            }
                        }
                    },
                    "fields": "userEnteredFormat.numberFormat",
                }
            }
        )
    if requests:
        service.spreadsheets().batchUpdate(spreadsheetId=spreadsheet_id, body={"requests": requests}).execute()


def atualizar_ptp_overview(
    service: Any,
    spreadsheet_id: str,
    aba: str,
    headers_excel: list[str],
    linhas_excel: list[list[Any]],
    primeiro_header: str = PTP_OVERVIEW_FIRST_HEADER,
    ultimo_header: str = PTP_OVERVIEW_LAST_HEADER,
) -> dict[str, int]:
    registrar_log(f"PTP Overview: iniciando atualizacao Google aba={aba}")
    valores_atuais = obter_valores(service, spreadsheet_id, aba)
    if not valores_atuais:
        raise RuntimeError(f"A guia '{aba}' esta vazia. A linha 1 precisa conter os headers.")

    headers_google = [str(header or "").strip() for header in valores_atuais[0]]
    headers_norm = [normalizar_header(header) for header in headers_google]
    primeiro_norm = normalizar_header(primeiro_header)
    ultimo_norm = normalizar_header(ultimo_header)
    if primeiro_norm not in headers_norm:
        registrar_log(
            "PTP Overview: coluna inicial ausente no Google. "
            f"Headers Google: {headers_google}"
        )
        raise RuntimeError(f"Coluna inicial nao encontrada no Google Sheets: {primeiro_header}")
    if ultimo_norm not in headers_norm:
        registrar_log(
            "PTP Overview: coluna final ausente no Google. "
            f"Headers Google: {headers_google}"
        )
        raise RuntimeError(f"Coluna final nao encontrada no Google Sheets: {ultimo_header}")
    coluna_inicial = headers_norm.index(primeiro_norm) + 1
    limite_colunas = headers_norm.index(ultimo_norm) + 1
    if coluna_inicial > limite_colunas:
        raise RuntimeError(f"Intervalo invalido no Google Sheets: {primeiro_header} vem depois de {ultimo_header}")

    headers_google_intervalo = headers_google[coluna_inicial - 1 : limite_colunas]
    novas = alinhar_linhas_ptp_overview(headers_excel, headers_google_intervalo, linhas_excel)
    registrar_log(
        f"PTP Overview: Google headers={len(headers_google)}, intervalo={primeiro_header}->{ultimo_header}, "
        f"colunas {coluna_inicial}-{limite_colunas}, "
        f"linhas atuais={max(len(valores_atuais) - 1, 0)}, linhas novas={len(novas)}"
    )

    primeira_coluna = coluna_para_letra(coluna_inicial)
    ultima_coluna = coluna_para_letra(limite_colunas)
    row_count = obter_row_count(service, spreadsheet_id, aba)
    fim_limpeza = max(row_count, len(valores_atuais), len(novas) + 1, 2)
    garantir_total_linhas(service, spreadsheet_id, aba, fim_limpeza)
    registrar_log(f"PTP Overview: limpando intervalo {aba}!{primeira_coluna}2:{ultima_coluna}{fim_limpeza}")
    service.spreadsheets().values().clear(
        spreadsheetId=spreadsheet_id,
        range=f"{aba}!{primeira_coluna}2:{ultima_coluna}{fim_limpeza}",
        body={},
    ).execute()

    tamanho_bloco = 4000
    for inicio in range(0, len(novas), tamanho_bloco):
        bloco = novas[inicio : inicio + tamanho_bloco]
        linha_destino = 2 + inicio
        registrar_log(
            f"PTP Overview: enviando bloco linhas {linha_destino}-{linha_destino + len(bloco) - 1} "
            f"para {aba}!{primeira_coluna}{linha_destino}"
        )
        service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range=f"{aba}!{primeira_coluna}{linha_destino}",
            valueInputOption="USER_ENTERED",
            body={"values": bloco},
        ).execute()

    registrar_log(f"PTP Overview: atualizacao concluida. Inseridas={len(novas)}")
    return {
        "removidas": max(len(valores_atuais) - 1, 0),
        "inseridas": len(novas),
        "mantidas": 0,
    }


def atualizar_google_sheet_por_linhas(
    service: Any,
    spreadsheet_id: str,
    aba: str,
    cliente: str,
    headers_excel: list[str],
    linhas_excel: list[list[Any]],
    valores_atuais: list[list[Any]] | None = None,
) -> dict[str, int]:
    valores_atuais = valores_atuais if valores_atuais is not None else obter_valores(service, spreadsheet_id, aba)
    if not valores_atuais:
        raise RuntimeError(f"A guia '{aba}' esta vazia. A linha 1 precisa conter os headers.")

    headers_google = [str(header or "").strip() for header in valores_atuais[0]]
    headers_norm = [normalizar_header(header) for header in headers_google]
    if CLIENT_HEADER not in headers_norm:
        raise RuntimeError(f"Coluna obrigatoria nao encontrada no Google Sheets: {CLIENT_HEADER}")
    coluna_cliente_google = headers_norm.index(CLIENT_HEADER)

    linhas_para_remover: list[int] = []
    for indice, linha in enumerate(valores_atuais[1:], start=2):
        codigo = normalizar_codigo_cliente(linha[coluna_cliente_google] if coluna_cliente_google < len(linha) else "")
        if codigo == cliente:
            linhas_para_remover.append(indice)

    sheet_id = obter_sheet_id(service, spreadsheet_id, aba)
    grupos = agrupar_linhas_consecutivas(linhas_para_remover)
    delete_requests = [
        {
            "deleteDimension": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": inicio - 1,
                    "endIndex": fim,
                }
            }
        }
        for inicio, fim in reversed(grupos)
    ]
    for inicio in range(0, len(delete_requests), 100):
        service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={"requests": delete_requests[inicio : inicio + 100]},
        ).execute()

    novas = alinhar_linhas(headers_excel, headers_google, linhas_excel)
    linha_inicial = len(valores_atuais) - len(linhas_para_remover) + 1
    if novas:
        start_index = linha_inicial - 1
        service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={
                "requests": [
                    {
                        "insertDimension": {
                            "range": {
                                "sheetId": sheet_id,
                                "dimension": "ROWS",
                                "startIndex": start_index,
                                "endIndex": start_index + len(novas),
                            },
                            "inheritFromBefore": True,
                        }
                    }
                ]
            },
        ).execute()

    tamanho_bloco = 4000
    for inicio in range(0, len(novas), tamanho_bloco):
        bloco = novas[inicio : inicio + tamanho_bloco]
        linha_destino = linha_inicial + inicio
        service.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range=f"{aba}!A{linha_destino}",
            valueInputOption="USER_ENTERED",
            body={"values": bloco},
        ).execute()

    aplicar_formatacao_datas(service, spreadsheet_id, aba, headers_google)
    ajustar_total_linhas(service, spreadsheet_id, aba, linha_inicial + len(novas) - 1)

    return {
        "removidas": len(linhas_para_remover),
        "inseridas": len(novas),
        "mantidas": len(valores_atuais) - 1 - len(linhas_para_remover),
    }


def atualizar_google_sheet(
    service: Any,
    spreadsheet_id: str,
    aba: str,
    cliente: str,
    headers_excel: list[str],
    linhas_excel: list[list[Any]],
) -> dict[str, int]:
    valores_atuais = obter_valores(service, spreadsheet_id, aba)
    if not valores_atuais:
        raise RuntimeError(f"A guia '{aba}' esta vazia. A linha 1 precisa conter os headers.")

    if len(valores_atuais) > 50000:
        return atualizar_google_sheet_por_linhas(
            service, spreadsheet_id, aba, cliente, headers_excel, linhas_excel, valores_atuais
        )

    headers_google = [str(header or "").strip() for header in valores_atuais[0]]
    headers_norm = [normalizar_header(header) for header in headers_google]
    if CLIENT_HEADER not in headers_norm:
        raise RuntimeError(f"Coluna obrigatoria nao encontrada no Google Sheets: {CLIENT_HEADER}")
    coluna_cliente_google = headers_norm.index(CLIENT_HEADER)

    antigas = valores_atuais[1:]
    mantidas = [
        linha
        for linha in antigas
        if normalizar_codigo_cliente(linha[coluna_cliente_google] if coluna_cliente_google < len(linha) else "") != cliente
    ]
    novas = alinhar_linhas(headers_excel, headers_google, linhas_excel)
    resultado = [headers_google] + mantidas + novas

    body = {"values": resultado}
    service.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=f"{aba}!A1",
        valueInputOption="USER_ENTERED",
        body=body,
    ).execute()

    if len(valores_atuais) > len(resultado):
        inicio_limpeza = len(resultado) + 1
        fim_limpeza = len(valores_atuais)
        service.spreadsheets().values().clear(
            spreadsheetId=spreadsheet_id,
            range=f"{aba}!A{inicio_limpeza}:ZZ{fim_limpeza}",
            body={},
        ).execute()

    aplicar_formatacao_datas(service, spreadsheet_id, aba, headers_google)
    ajustar_total_linhas(service, spreadsheet_id, aba, len(resultado))

    return {"removidas": len(antigas) - len(mantidas), "inseridas": len(novas), "mantidas": len(mantidas)}


def main() -> int:
    parser = argparse.ArgumentParser(description="Envia dados processados para uma guia do Google Sheets.")
    parser.add_argument("--excel", required=True, help="Arquivo .xlsx processado.")
    parser.add_argument("--cliente", default="505", help="Codigo do cliente em d_cliente_code.")
    parser.add_argument("--aba-excel", default=DEFAULT_EXCEL_SHEET, help="Aba do Excel. Use virgula para multiplas abas.")
    parser.add_argument("--aba-google", default=DEFAULT_SHEET_NAME)
    parser.add_argument("--spreadsheet-id", default=SPREADSHEET_ID)
    parser.add_argument("--credentials", default=str(Path(__file__).resolve().parent / "data" / "google_service_account.json"))
    parser.add_argument("--ptp-overview", action="store_true", help="Atualiza a guia PTP OVERVIEW a partir da aba Overview.")
    parser.add_argument("--dry-run", action="store_true", help="Valida o Excel sem alterar o Google Sheets.")
    args = parser.parse_args()

    cliente = normalizar_codigo_cliente(args.cliente)
    abas_excel = [aba.strip() for aba in args.aba_excel.split(",") if aba.strip()]
    if args.ptp_overview:
        headers, linhas = carregar_ptp_overview(Path(args.excel), PTP_OVERVIEW_EXCEL_SHEET)
        contagem_abas = {PTP_OVERVIEW_EXCEL_SHEET: len(linhas)}
        args.aba_google = PTP_OVERVIEW_GOOGLE_SHEET
    else:
        headers, linhas, contagem_abas = carregar_linhas_excel_multiplas_abas(Path(args.excel), cliente, abas_excel)
    print(f"Excel: {args.excel}")
    print(f"Aba Excel: {PTP_OVERVIEW_EXCEL_SHEET if args.ptp_overview else ', '.join(abas_excel)}")
    if not args.ptp_overview:
        print(f"Cliente: {cliente}")
    print(f"Linhas encontradas: {len(linhas)}")
    if len(contagem_abas) > 1:
        for aba, quantidade in contagem_abas.items():
            print(f" - {aba}: {quantidade}")
    print(f"Colunas: {len(headers)}")
    if linhas:
        print(f"Primeiro d_reference_number: {linhas[0][headers.index('d_reference_number')] if 'd_reference_number' in headers else 'N/A'}")

    if args.dry_run:
        print("DRY-RUN: Google Sheets nao foi alterado.")
        return 0

    service = criar_servico(Path(args.credentials))
    if args.ptp_overview:
        resumo = atualizar_ptp_overview(service, args.spreadsheet_id, args.aba_google, headers, linhas)
    else:
        resumo = atualizar_google_sheet(service, args.spreadsheet_id, args.aba_google, cliente, headers, linhas)
    print(
        "Google Sheets atualizado: "
        f"{resumo['removidas']} antigas removidas, "
        f"{resumo['inseridas']} novas inseridas, "
        f"{resumo['mantidas']} outras linhas mantidas."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
