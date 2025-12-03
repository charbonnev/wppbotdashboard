from pathlib import Path

from lead_analysis import build_workbook


def main() -> None:
    input_path = Path(__file__).parent / "DadosBot.xlsx"
    output_path = Path(__file__).parent / "DadosBot_enriquecido.xlsx"

    workbook = build_workbook(input_path)
    output_path.write_bytes(workbook.read())
    print(f"Arquivo salvo em: {output_path}")


if __name__ == "__main__":
    main()
