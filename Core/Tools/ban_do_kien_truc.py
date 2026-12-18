"""Bản đồ kiến trúc mã nguồn bằng graphify (https://pypi.org/project/graphifyy/).

Chạy hoàn toàn tại máy, không gửi gì ra ngoài:
  1. `graphify extract . --code-only`  — đọc AST của mã nguồn (tree-sitter), bỏ tài liệu / ảnh;
  2. đặt tên từng cụm (community) theo file chiếm nhiều nút nhất + nút trung tâm (không dùng LLM);
  3. `graphify cluster-only .`         — sinh GRAPH_REPORT.md, graph.html.

Phạm vi quét: theo `.gitignore` + `.graphifyignore` ở gốc workspace (bỏ Input\\, Nước\\, form,
HieuChuan\\, MTLD\\ … — không đụng dữ liệu hồ sơ). Kết quả trong `graphify-out\\` (không vào git).

Dùng:
  python Core/Tools/ban_do_kien_truc.py            # dựng lại toàn bộ
  python Core/Tools/ban_do_kien_truc.py --ten       # chỉ đặt lại tên cụm + báo cáo
Sau đó: mở graphify-out\\graph.html, đọc graphify-out\\GRAPH_REPORT.md, hoặc tra
  graphify explain "Dossier" / graphify path "lam.py" "PDFExporter" / graphify query "..."
Cài: pip install graphifyy (lệnh `graphify`).
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "graphify-out"


def _graphify(*args: str) -> None:
    exe = shutil.which("graphify")
    if not exe:
        sys.exit("Chưa cài graphify: pip install graphifyy")
    env = dict(os.environ, GRAPHIFY_BACKEND="none", GRAPHIFY_QUERY_LOG_DISABLE="1")
    subprocess.run([exe, *args], cwd=ROOT, env=env, check=True)


def _ten_cum(nodes: list[dict], links: list[dict]) -> dict[str, str]:
    """Tên cụm = file chủ đạo (+ số file khác) · nút có nhiều cạnh nhất trong cụm."""
    deg: Counter = Counter()
    for e in links:
        deg[e.get("source")] += 1
        deg[e.get("target")] += 1
    by_cid: dict[int, list[dict]] = defaultdict(list)
    for n in nodes:
        if n.get("community") is not None:
            by_cid[n["community"]].append(n)
    labels: dict[str, str] = {}
    for cid, members in by_cid.items():
        files = Counter(n.get("source_file") or "?" for n in members)
        top_file, _ = files.most_common(1)[0]
        hub = max(members, key=lambda n: deg[n["id"]])
        hub_label = hub.get("label") or hub["id"]
        more = f" (+{len(files) - 1} file)" if len(files) > 1 else ""
        name = f"{top_file}{more}"
        if hub_label not in top_file:
            name += f" · {hub_label}"
        labels[str(cid)] = name
    return labels


def dat_ten() -> None:
    graph = json.loads((OUT / "graph.json").read_text(encoding="utf-8"))
    labels = _ten_cum(graph["nodes"], graph.get("links", []))
    (OUT / ".graphify_labels.json").write_text(
        json.dumps(labels, ensure_ascii=False, indent=1), encoding="utf-8")
    sig = OUT / ".graphify_labels.json.sig"
    if sig.exists():
        sig.unlink()  # chữ ký cũ không khớp tên mới
    print(f"Đã đặt tên {len(labels)} cụm.")


def main() -> None:
    if "--ten" not in sys.argv:
        _graphify("extract", ".", "--code-only")
        _graphify("cluster-only", ".", "--no-label")  # chốt phân cụm trước khi đặt tên
    dat_ten()
    _graphify("cluster-only", ".")
    print(f"Xong: {OUT / 'GRAPH_REPORT.md'} và {OUT / 'graph.html'}")


if __name__ == "__main__":
    main()
