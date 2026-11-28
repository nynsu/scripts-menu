import difflib
import os
import sys
import tempfile
import unicodedata
from pathlib import Path
from docx2pdf import convert
from pypdf import PdfWriter


def normalizar_texto(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return "".join(c for c in sem_acento.lower() if c.isalnum())


def encontrar_arquivo_unico(pasta: Path, extensao: str) -> Path:
    arquivos = [
        f for f in pasta.iterdir()
        if f.is_file()
        and f.suffix.lower() == extensao.lower()
        and not f.name.startswith("~$")  # ignora arquivos temporários do Word
    ]
    if not arquivos:
        raise FileNotFoundError(f"Nenhum arquivo {extensao} encontrado em: {pasta}")
    if len(arquivos) > 1:
        nomes = ", ".join(f.name for f in arquivos)
        raise ValueError(f"Mais de um arquivo {extensao} encontrado em {pasta}: {nomes}")
    return arquivos[0]


def encontrar_dimensionamento(pasta_ref: Path, nome_aldeia: str | None) -> Path:
    pdfs = sorted(
        f for f in pasta_ref.iterdir()
        if f.is_file() and f.suffix.lower() == ".pdf" and not f.name.startswith("~$")
    )
    if not pdfs:
        raise FileNotFoundError(f"Nenhum PDF encontrado em REF: {pasta_ref}")

    if nome_aldeia is None:
        preferidos = [f for f in pdfs if "dimensionamento" in f.stem.lower()]
        candidatos = preferidos if preferidos else pdfs
        if len(candidatos) == 1:
            return candidatos[0]
        return escolher_pdf_manual(candidatos, "projeto")

    alvo = normalizar_texto(nome_aldeia)
    melhor_pdf = None
    melhor_score = 0.0

    for pdf in pdfs:
        base_stem = pdf.stem
        for sufixo in ("_Dimensionamento", "-Dimensionamento", " Dimensionamento"):
            if base_stem.lower().endswith(sufixo.lower()):
                base_stem = base_stem[: -len(sufixo)]
                break
        candidato_norm = normalizar_texto(base_stem)
        if candidato_norm == alvo:
            return pdf
        score = difflib.SequenceMatcher(None, alvo, candidato_norm).ratio()
        if score > melhor_score:
            melhor_score = score
            melhor_pdf = pdf

    if melhor_pdf is not None and melhor_score >= 0.75:
        return melhor_pdf

    return escolher_pdf_manual(pdfs, nome_aldeia)


def escolher_pdf_manual(pdfs: list[Path], contexto: str) -> Path:
    print(f"\nSelecione o PDF de dimensionamento em REF para '{contexto}':")
    for idx, pdf in enumerate(pdfs, start=1):
        print(f"  [{idx}] {pdf.name}")
    while True:
        resp = input("Digite o número correspondente: ").strip()
        if resp.isdigit():
            pos = int(resp)
            if 1 <= pos <= len(pdfs):
                return pdfs[pos - 1]
        print("Opção inválida. Tente novamente.")


def confirmar_geracao(arquivo_saida: Path) -> bool:
    if not arquivo_saida.exists():
        return True
    while True:
        resp = input(
            f"O arquivo '{arquivo_saida.name}' já existe. "
            "Sobrescrever (S) ou pular (N)? [S/N]: "
        ).strip().lower()
        if resp in ("s", "sim"):
            return True
        if resp in ("n", "nao", "não"):
            print(f"Pulando {arquivo_saida.name}.\n")
            return False
        print("Resposta inválida. Digite S para sobrescrever ou N para pular.")


def mesclar_pdfs(ordem_pdfs: list[Path], arquivo_saida: Path) -> None:
    writer = PdfWriter()
    for pdf in ordem_pdfs:
        print(f"Adicionando: {pdf.name}")
        writer.append(str(pdf))

    with open(arquivo_saida, "wb") as f_out:
        writer.write(f_out)
    print(f"Salvo em: {arquivo_saida}\n")


def processar_conjunto(
    pasta_ele: Path,
    pasta_spda: Path,
    pasta_ref: Path,
    pasta_saida: Path,
    nome_aldeia: str | None = None,
) -> None:
    if not pasta_spda.is_dir():
        raise FileNotFoundError(f"Pasta SPDA não encontrada: {pasta_spda}")

    pdf_ele = encontrar_arquivo_unico(pasta_ele, ".pdf")
    docx_ele = encontrar_arquivo_unico(pasta_ele, ".docx")
    dim_pdf = encontrar_dimensionamento(pasta_ref, nome_aldeia)

    pdf_spda = encontrar_arquivo_unico(pasta_spda, ".pdf")
    docx_spda = encontrar_arquivo_unico(pasta_spda, ".docx")

    pasta_saida.mkdir(parents=True, exist_ok=True)
    saida_ele = pasta_saida / "ELE.pdf"
    saida_spd = pasta_saida / "SPD.pdf"

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)

        print("=== ELE.pdf ===")
        if confirmar_geracao(saida_ele):
            docx_ele_pdf = tmp_path / f"ele_{docx_ele.stem}.pdf"
            print(f"Convertendo DOCX -> PDF: {docx_ele.name}")
            convert(str(docx_ele), str(docx_ele_pdf))
            mesclar_pdfs(
                [pdf_ele, docx_ele_pdf, dim_pdf],
                saida_ele,
            )

        print("=== SPD.pdf ===")
        if confirmar_geracao(saida_spd):
            docx_spda_pdf = tmp_path / f"spda_{docx_spda.stem}.pdf"
            print(f"Convertendo DOCX -> PDF: {docx_spda.name}")
            convert(str(docx_spda), str(docx_spda_pdf))
            mesclar_pdfs(
                [pdf_spda, docx_spda_pdf],
                saida_spd,
            )


def main():
    raiz = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else Path.cwd()

    pasta_ele = raiz / "Instalações Elétricas"
    pasta_spda = raiz / "SPDA"
    pasta_ref = raiz / "REF"
    pasta_saida = raiz / "Arquivos enviados (PDF)"

    for p in (pasta_ele, pasta_spda, pasta_ref):
        if not p.is_dir():
            raise FileNotFoundError(f"Pasta não encontrada: {p}")

    subpastas_ele = sorted(
        d for d in pasta_ele.iterdir()
        if d.is_dir() and not d.name.startswith((".", "_"))
    )
    arquivos_diretos_ele = [
        f for f in pasta_ele.iterdir()
        if f.is_file()
        and f.suffix.lower() in (".pdf", ".docx")
        and not f.name.startswith("~$")
    ]

    if arquivos_diretos_ele:
        processar_conjunto(pasta_ele, pasta_spda, pasta_ref, pasta_saida, nome_aldeia=None)
        print("Concluído!")
        return

    if not subpastas_ele:
        raise FileNotFoundError(
            f"Nenhum arquivo ou subpasta de aldeia encontrado em: {pasta_ele}"
        )

    print(f"Projeto multi-aldeia detectado ({len(subpastas_ele)} aldeias).\n")
    sucessos = 0
    for sub_ele in subpastas_ele:
        aldeia = sub_ele.name
        print(f"--------------------------------------------------")
        print(f"Aldeia: {aldeia}")
        print(f"--------------------------------------------------")
        try:
            processar_conjunto(
                sub_ele,
                pasta_spda / aldeia,
                pasta_ref,
                pasta_saida / aldeia,
                nome_aldeia=aldeia,
            )
            sucessos += 1
        except Exception as e:
            print(f"[AVISO] Aldeia '{aldeia}' pulada: {e}\n")

    print(f"Concluído! {sucessos}/{len(subpastas_ele)} aldeia(s) processada(s).")


if __name__ == "__main__":
    codigo_saida = 0
    try:
        main()
    except Exception as e:
        print(f"\nErro: {e}")
        codigo_saida = 1
    finally:
        if os.environ.get("MESCLAR_SEM_PAUSA") != "1":
            input("\nPressione ENTER para sair...")
    sys.exit(codigo_saida)
