"""Monitora a pasta Entrada e envia arquivos Active Cases ao Excel."""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path


if getattr(sys, "frozen", False):
    ROOT = Path(sys.executable).resolve().parent
    CODIGOS = ROOT / "Codigos"
else:
    CODIGOS = Path(__file__).resolve().parent
    ROOT = CODIGOS.parent
TEMPLATE = ROOT / "Templete - Fintech MX - Active Cases Google Sheets.xlsx"
TEMPLATE_BP = ROOT / "Templete - BP - Active Cases Google Sheets.xlsx"
TEMPLATE_SANTANDER = ROOT / "Templete - 813 - Santander - Active Cases Google Sheets.xlsx"
ENTRADA = ROOT / "Entrada"
SAIDA = ROOT / "Saida"
PROCESSADOS = ROOT / "Processados"
ERROS = ROOT / "Erros"
LOGS = ROOT / "Logs"
LOG_FILE = LOGS / "mba_templates_bot.log"
WORKER = CODIGOS / "processar_no_excel.ps1"
WORKER_BP = CODIGOS / "processar_booking_promise.ps1"
WORKER_SANTANDER = CODIGOS / "processar_santander_active_cases.ps1"
IDENTIFICADOR_RELATORIO = "ant-mbac-mx-active-cases"

PROCESSO_ACTIVE_CASES = "active_cases_bot"
PROCESSO_BOOKING_PROMISE = "gui_booking_promise"
PROCESSO_SANTANDER = "active_cases_santander"
PROCESSO_PTP_OVERVIEW = "ptp_overview"

PROCESSOS = {
    PROCESSO_ACTIVE_CASES: {
        "nome": "Active Cases Fintech MX",
        "template": TEMPLATE,
        "worker": WORKER,
        "identificador": IDENTIFICADOR_RELATORIO,
        "sufixo": "BOT",
        "mensagem_entrada": "ANT-MBAC-MX-active-cases",
    },
    PROCESSO_BOOKING_PROMISE: {
        "nome": "Broken Promise MX",
        "template": TEMPLATE_BP,
        "worker": WORKER_BP,
        "identificador": "mbac-mx-ptp-ptpr-overview",
        "sufixo": "Broken Promise MX",
        "mensagem_entrada": "MBAC-MX-PTP-PTPR-overview",
    },
    PROCESSO_SANTANDER: {
        "nome": "Active Cases Santander",
        "template": TEMPLATE_SANTANDER,
        "worker": WORKER_SANTANDER,
        "identificador": IDENTIFICADOR_RELATORIO,
        "sufixo": "Santander",
        "mensagem_entrada": "ANT-MBAC-MX-active-cases",
    },
    PROCESSO_PTP_OVERVIEW: {
        "nome": "PTP Overview MX",
        "template": None,
        "worker": None,
        "identificador": "mbac-mx-ptp-ptpr-overview",
        "sufixo": "PTP Overview MX",
        "mensagem_entrada": "MBAC-MX-PTP-PTPR-overview",
    },
}


def log(mensagem: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {mensagem}", flush=True)
    try:
        LOGS.mkdir(parents=True, exist_ok=True)
        with LOG_FILE.open("a", encoding="utf-8") as arquivo:
            arquivo.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {mensagem}\n")
    except Exception:
        pass


def preparar_pastas() -> None:
    for pasta in (ENTRADA, SAIDA, PROCESSADOS, ERROS, LOGS):
        pasta.mkdir(parents=True, exist_ok=True)


def caminho_unico(pasta: Path, nome: str) -> Path:
    destino = pasta / nome
    if not destino.exists():
        return destino
    timestamp = time.strftime("%Y%m%d-%H%M%S")
    return pasta / f"{destino.stem} - {timestamp}{destino.suffix}"


def mover(arquivo: Path, destino: Path, prefixo: str = "") -> Path:
    nome = f"{prefixo}{arquivo.name}"
    caminho = caminho_unico(destino, nome)
    shutil.move(str(arquivo), str(caminho))
    return caminho


def processo_config(processo: str) -> dict[str, object]:
    if processo not in PROCESSOS:
        raise ValueError(f"Processo desconhecido: {processo}")
    return PROCESSOS[processo]


def arquivo_aceito(arquivo: Path, processo: str = PROCESSO_ACTIVE_CASES) -> bool:
    config = processo_config(processo)
    nome = arquivo.name.casefold().replace(" ", "")
    identificador = str(config["identificador"]).replace("-", "")
    return (
        arquivo.suffix.casefold() == ".xlsx"
        and not arquivo.name.startswith("~$")
        and identificador in nome.replace("-", "")
    )


def arquivos_pendentes(processo: str = PROCESSO_ACTIVE_CASES) -> list[Path]:
    return sorted(
        (arquivo for arquivo in ENTRADA.iterdir() if arquivo.is_file() and arquivo_aceito(arquivo, processo)),
        key=lambda arquivo: arquivo.stat().st_mtime,
    )


def esperar_arquivo_pronto(arquivo: Path, limite: int = 60) -> None:
    tamanho_anterior = -1
    fim = time.time() + limite
    while time.time() < fim:
        if arquivo.exists():
            tamanho = arquivo.stat().st_size
            if tamanho > 0 and tamanho == tamanho_anterior:
                try:
                    with arquivo.open("rb"):
                        return
                except OSError:
                    pass
            tamanho_anterior = tamanho
        time.sleep(1)
    raise RuntimeError("O arquivo ainda esta sendo copiado ou esta aberto.")


def processar(entrada: Path, departamento: str = "BOT", processo: str = PROCESSO_ACTIVE_CASES) -> dict[str, object]:
    config = processo_config(processo)
    sufixo = str(config["sufixo"])
    esperar_arquivo_pronto(entrada)
    if processo == PROCESSO_PTP_OVERVIEW:
        arquivado = mover(entrada, PROCESSADOS)
        log(f"Arquivo pronto para Google Sheets: {arquivado.name}")
        return {"saida": arquivado, "arquivado": arquivado, "quantidade": None, "processo": config["nome"]}

    template = Path(config["template"])
    worker = Path(config["worker"])
    if not template.exists():
        raise RuntimeError(f"Template nao encontrado: {template}")
    if not worker.exists():
        raise RuntimeError(f"Componente interno nao encontrado: {worker}")
    saida = caminho_unico(SAIDA, f"{entrada.stem} - {sufixo} - Processado.xlsx")
    comando = [
        "powershell.exe",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(worker),
        "-ArquivoEntrada",
        str(entrada),
        "-ArquivoTemplate",
        str(template),
        "-ArquivoSaida",
        str(saida),
    ]
    if processo == PROCESSO_ACTIVE_CASES:
        comando.extend(["-Departamento", departamento])
    log(f"Processando: {entrada.name}")
    processo = subprocess.run(comando, capture_output=True, text=True, timeout=900)
    mensagem = (processo.stdout or "").strip()
    if processo.returncode != 0:
        detalhe = (processo.stderr or mensagem or "Falha desconhecida no Excel.").strip()
        if saida.exists():
            mover(saida, ERROS, "INCOMPLETO - ")
        erro_entrada = mover(entrada, ERROS)
        raise RuntimeError(f"{detalhe}\nEntrada movida para: {erro_entrada}")
    if mensagem:
        log(mensagem)
    arquivado = mover(entrada, PROCESSADOS)
    log(f"Pronto. Resultado salvo em: {saida.name}")
    log(f"Arquivo original arquivado em: {arquivado.name}")
    localizado = re.search(r"Finalizado:\s+(\d+)\s+registros", mensagem)
    if localizado:
        quantidade = int(localizado.group(1))
    else:
        santander = re.search(r"Finalizado:\s+(\d+)\s+Cred Card\s+e\s+(\d+)\s+Consumo", mensagem)
        quantidade = (int(santander.group(1)) + int(santander.group(2))) if santander else None
    return {"saida": saida, "arquivado": arquivado, "quantidade": quantidade, "processo": config["nome"]}


def monitorar(departamento: str, processo: str = PROCESSO_ACTIVE_CASES) -> None:
    log("AUTOMACAO ATIVA")
    log(f"Agora coloque o arquivo novo na pasta: {ENTRADA}")
    log("Quando concluir, o resultado aparecera na pasta Saida.")
    log("Para parar, feche esta janela.")
    vistos: set[str] = set()
    while True:
        for arquivo in arquivos_pendentes(processo):
            assinatura = str(arquivo.resolve())
            if assinatura in vistos:
                continue
            vistos.add(assinatura)
            try:
                processar(arquivo, departamento, processo)
            except Exception as erro:
                log(f"ERRO: {erro}")
        time.sleep(2)


def main() -> int:
    parser = argparse.ArgumentParser(description="Automacao Active Cases BOT.")
    parser.add_argument("--departamento", default="BOT")
    parser.add_argument("--processo", default=PROCESSO_ACTIVE_CASES, choices=tuple(PROCESSOS.keys()))
    parser.add_argument("--uma-vez", action="store_true")
    args = parser.parse_args()
    preparar_pastas()
    config = processo_config(args.processo)
    if config["template"] is not None and not Path(config["template"]).exists():
        log(f"ERRO: template nao encontrado: {config['template']}")
        return 1
    if config["worker"] is not None and not Path(config["worker"]).exists():
        log(f"ERRO: componente interno nao encontrado: {config['worker']}")
        return 1
    try:
        if args.uma_vez:
            pendentes = arquivos_pendentes(args.processo)
            if not pendentes:
                log("Nenhum arquivo compativel encontrado na pasta Entrada.")
                return 1
            processar(pendentes[0], args.departamento, args.processo)
        else:
            monitorar(args.departamento, args.processo)
    except KeyboardInterrupt:
        log("Automacao encerrada.")
    except Exception as erro:
        log(f"ERRO: {erro}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
