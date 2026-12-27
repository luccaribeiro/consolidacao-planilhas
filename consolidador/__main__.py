import argparse
import logging
import sys
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

from .consolidation import consolidate
from .demo_data import generate_demo_files
from .reader import load_column_map, read_folder
from .writer import write_excel

log = logging.getLogger("consolidador")

DEFAULT_CONFIG = Path(__file__).resolve().parent.parent / "colunas.toml"
DEMO_FOLDER = Path("entrada_demo")


def run(input_folder: Path, output_path: Path, config_path: Path) -> dict:
    if not input_folder.is_dir():
        raise FileNotFoundError(f"Pasta de entrada não encontrada: {input_folder}")
    column_map = load_column_map(config_path)
    files = read_folder(input_folder, column_map, exclude=output_path)
    if not files:
        raise ValueError(f"Nenhum arquivo .xlsx ou .csv em {input_folder}")

    tabs, totals = consolidate(files, column_map.required)
    write_excel(tabs, output_path)
    return totals


def _setup_logging() -> None:
    Path("logs").mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.StreamHandler(sys.stdout),
            RotatingFileHandler("logs/consolidador.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8"),
        ],
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m consolidador", description="Consolida planilhas de vendas de várias filiais em um único Excel.")
    parser.add_argument("--demo", action="store_true", help="gera planilhas de exemplo em entrada_demo/ e consolida")
    parser.add_argument("--entrada", type=Path, help="pasta com os arquivos .xlsx e .csv")
    parser.add_argument("--saida", type=Path, default=Path("output/consolidado.xlsx"), help="arquivo .xlsx gerado")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="mapa de nomes de colunas (.toml)")
    args = parser.parse_args(argv)
    if args.demo == bool(args.entrada):
        parser.error("informe --entrada PASTA ou use --demo")
    if args.saida.suffix.lower() != ".xlsx":
        parser.error("--saida precisa terminar em .xlsx")

    _setup_logging()
    started = time.perf_counter()
    try:
        input_folder = generate_demo_files(DEMO_FOLDER) if args.demo else args.entrada
        if args.demo:
            log.info("Modo demonstração: planilhas fictícias geradas em %s", DEMO_FOLDER)
        totals = run(input_folder, args.saida, args.config)
    except Exception:
        log.exception("Falha na consolidação")
        return 1

    log.info("Arquivos: %d lidos, %d com problema de arquivo", totals["arquivos"], totals["arquivos_com_erro"])
    log.info(
        "Linhas: %d lidas | %d válidas | %d duplicadas | %d com problema",
        totals["lidas"], totals["validas"], totals["duplicadas"], totals["problema"],
    )
    log.info("Planilha gerada em %s (%.1f s)", args.saida, time.perf_counter() - started)
    return 0


if __name__ == "__main__":
    sys.exit(main())
