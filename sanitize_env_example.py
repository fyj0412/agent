from pathlib import Path
p = Path(".env.example")
if p.exists():
    lines = p.read_text(encoding="utf-8", errors="replace").splitlines()
    out = []
    for line in lines:
        if line.startswith("DEEPSEEK_API_KEY="):
            out.append("DEEPSEEK_API_KEY=")
        else:
            out.append(line)
    p.write_text("
".join(out) + "
", encoding="utf-8")
