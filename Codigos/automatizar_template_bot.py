"""Monitora a pasta Entrada e envia arquivos Active Cases ao Excel."""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path


CODIGOS = Path(__file__).resolve().parent
ROOT = CODIGOS.parent
TEMPLATE = ROOT / "Template - Active Cases.xlsx"
ENTRADA = ROOT / "Entrada"
SAIDA = ROOT / "Saida"
PROCESSADOS = ROOT / "Processados"
ERROS = ROOT / "Erros"
WORKER = CODIGOS / "processar_no_excel.ps1"
IDENTIFICADOR_RELATORIO = "active-cases"


def log(mensagem: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {mensagem}", flush=True)


def preparar_pastas() -> None:
    for pasta in (ENTRADA, SAIDA, PROCESSADOS, ERROS):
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


def arquivo_aceito(arquivo: Path) -> bool:
    nome = arquivo.name.casefold().replace(" ", "")
    identificador = IDENTIFICADOR_RELATORIO.replace("-", "")
    return (
        arquivo.suffix.casefold() == ".xlsx"
        and not arquivo.name.startswith("~$")
        and identificador in nome.replace("-", "")
    )


def arquivos_pendentes() -> list[Path]:
    return sorted(
        (arquivo for arquivo in ENTRADA.iterdir() if arquivo.is_file() and arquivo_aceito(arquivo)),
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


def processar(entrada: Path, departamento: str) -> dict[str, object]:
    esperar_arquivo_pronto(entrada)
    saida = caminho_unico(SAIDA, f"{entrada.stem} - {departamento} - Processado.xlsx")
    comando = [
        "powershell.exe",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(WORKER),
        "-ArquivoEntrada",
        str(entrada),
        "-ArquivoTemplate",
        str(TEMPLATE),
        "-ArquivoSaida",
        str(saida),
        "-Departamento",
        departamento,
    ]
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
    quantidade = int(localizado.group(1)) if localizado else None
    return {"saida": saida, "arquivado": arquivado, "quantidade": quantidade}


def monitorar(departamento: str) -> None:
    log("AUTOMACAO ATIVA")
    log(f"Agora coloque o arquivo novo na pasta: {ENTRADA}")
    log("Quando concluir, o resultado aparecera na pasta Saida.")
    log("Para parar, feche esta janela.")
    vistos: set[str] = set()
    while True:
        for arquivo in arquivos_pendentes():
            assinatura = str(arquivo.resolve())
            if assinatura in vistos:
                continue
            vistos.add(assinatura)
            try:
                processar(arquivo, departamento)
            except Exception as erro:
                log(f"ERRO: {erro}")
        time.sleep(2)


def main() -> int:
    parser = argparse.ArgumentParser(description="Automacao Active Cases BOT.")
    parser.add_argument("--departamento", default="BOT")
    parser.add_argument("--uma-vez", action="store_true")
    args = parser.parse_args()
    preparar_pastas()
    if not TEMPLATE.exists():
        log(f"ERRO: template nao encontrado: {TEMPLATE}")
        return 1
    if not WORKER.exists():
        log(f"ERRO: componente interno nao encontrado: {WORKER}")
        return 1
    try:
        if args.uma_vez:
            pendentes = arquivos_pendentes()
            if not pendentes:
                log("Nenhum arquivo Active Cases encontrado na pasta Entrada.")
                return 1
            processar(pendentes[0], args.departamento)
        else:
            monitorar(args.departamento)
    except KeyboardInterrupt:
        log("Automacao encerrada.")
    except Exception as erro:
        log(f"ERRO: {erro}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
