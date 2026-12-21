"""Convert UTF-8 GitHub source into CP932/CRLF modules for Japanese Windows VBE."""
from pathlib import Path

def prepare(root: Path) -> list[Path]:
    out = root / "import"
    out.mkdir(exist_ok=True)
    paths = []
    for p in sorted((root / "src").glob("*.bas")):
        target = out / p.name
        target.write_bytes(p.read_text(encoding="utf-8").replace("\n", "\r\n").encode("cp932"))
        paths.append(target)
    return paths

if __name__ == "__main__":
    for path in prepare(Path(__file__).resolve().parents[1]):
        print(path.name)
