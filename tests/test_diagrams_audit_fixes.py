# -*- coding: utf-8 -*-
"""
Unit tests for core/diagrams audit fixes (diagrams-1..12, diagrams-15).
"""

from __future__ import annotations

import os
import subprocess
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pytest
from PIL import Image

from core.diagrams.bridge import render_diagram_code_to_png, render_diagram_file_to_png
from core.diagrams.code_to_diagram import scan_python_ast_to_spec, scan_sql_or_prisma_to_erd_spec
from core.diagrams.legacy.canvas import PrecisionDiagram
from core.diagrams.legacy.mermaid import render_mermaid_to_png
from core.diagrams.legacy.plantuml import render_plantuml_to_png
from core.diagrams.mxgraph import (
    _layout_spec_nodes,
    build_mxgraph_model_xml,
    calculate_auto_layout,
    parse_mermaid_erd,
    render_diagram,
    render_mxgraph_to_png,
)


def test_bridge_cache_invalidation_and_file_render(tmp_path: Path) -> None:
    out_png = tmp_path / "out.png"
    spec_v1 = {
        "engine": "canvas",
        "width": 500,
        "height": 260,
        "nodes": [{"id": "a", "label": "Alpha", "x": 40, "y": 40, "width": 120, "height": 60}],
        "edges": [],
    }
    spec_v2 = {
        "engine": "canvas",
        "width": 500,
        "height": 260,
        "nodes": [{"id": "b", "label": "Beta", "x": 40, "y": 40, "width": 160, "height": 60}],
        "edges": [],
    }

    res1 = render_diagram_code_to_png(spec_v1, "canvas", output_png=str(out_png), scale=2)
    assert res1 is not None and res1["cached"] is False
    assert out_png.is_file()

    # Identical content + scale hits cache
    res2 = render_diagram_code_to_png(spec_v1, "canvas", output_png=str(out_png), scale=2)
    assert res2 is not None and res2["cached"] is True

    # Changed diagram content must invalidate stale PNG on disk
    res3 = render_diagram_code_to_png(spec_v2, "canvas", output_png=str(out_png), scale=2)
    assert res3 is not None and res3["cached"] is False

    # Scale change must invalidate stale cache
    res4 = render_diagram_code_to_png(spec_v2, "canvas", output_png=str(out_png), scale=1)
    assert res4 is not None and res4["cached"] is False

    # render_diagram_file_to_png on .drawio with mocked headless render
    drawio_path = tmp_path / "sample.drawio"
    drawio_path.write_text("<mxGraphModel><root/></mxGraphModel>", encoding="utf-8")

    def _fake_mx_render(xml_str: str, png_path: str, scale: int = 2) -> dict:
        Image.new("RGB", (100, 100), (255, 255, 255)).save(png_path)
        return {"png_path": png_path, "dimensions_px": (100, 100), "file_size_bytes": os.path.getsize(png_path)}

    with patch("core.diagrams.mxgraph.render_mxgraph_to_png", side_effect=_fake_mx_render):
        res_file = render_diagram_file_to_png(str(drawio_path), output_png=str(tmp_path / "from_drawio.png"))
    assert res_file is not None and res_file["success"] is True


def test_mxgraph_parse_mermaid_erd_multiline_dashed_and_xml_pipeline() -> None:
    mmd = """
    erDiagram
      USER {
        int id PK
        string email
      }
      ORDER {
        int id PK
        int user_id FK
      }
      ITEM {
        int id PK
      }
      USER ||--o{ ORDER : places
      ORDER }|..|| ITEM : "contains line"
    """
    entities, rels = parse_mermaid_erd(mmd)
    assert set(entities.keys()) == {"USER", "ORDER", "ITEM"}
    assert len(rels) == 2
    assert rels[0].label == "places"
    assert rels[1].label == "contains line"
    assert "dashed=1;" in rels[1].style

    calculate_auto_layout(entities, rels)
    xml_out = build_mxgraph_model_xml(entities, rels)
    root = ET.fromstring(xml_out)
    table_cells = [c for c in root.findall(".//mxCell") if str(c.attrib.get("id", "")).startswith("table_")]
    assert len(table_cells) == 3


def test_code_to_diagram_sql_parens_missing_paths_and_prisma_relations() -> None:
    # Missing file path must raise FileNotFoundError cleanly
    with pytest.raises(FileNotFoundError):
        scan_python_ast_to_spec("nonexistent/models/user.py")
    with pytest.raises(FileNotFoundError):
        scan_sql_or_prisma_to_erd_spec("missing_schema.sql")

    # Raw inline code string still works
    cls_spec = scan_python_ast_to_spec("class Invoice:\n  amount: float = 0.0\n")
    assert cls_spec["classes_count"] == 1

    # SQL DDL with NUMERIC(12, 2) and composite PK/FK must not split on inner commas
    sql = """
    CREATE TABLE orgs (
      org_id INT,
      code VARCHAR(32),
      PRIMARY KEY (org_id, code)
    );
    CREATE TABLE invoices (
      org_id INT,
      code VARCHAR(32),
      total NUMERIC(12, 2) NOT NULL,
      PRIMARY KEY (org_id, code),
      FOREIGN KEY (org_id, code) REFERENCES orgs(org_id, code)
    );
    """
    sql_spec = scan_sql_or_prisma_to_erd_spec(sql)
    inv_cols = {c["name"]: c for c in next(n for n in sql_spec["nodes"] if n["id"] == "invoices")["columns"]}
    assert set(inv_cols.keys()) == {"org_id", "code", "total"}
    assert inv_cols["total"]["type"] == "numeric"
    assert inv_cols["org_id"]["is_pk"] is True
    assert len(sql_spec["edges"]) == 1
    assert sql_spec["edges"][0]["target"] == "orgs"

    # Prisma schema @relation extraction without duplicating inverse array field
    prisma = """
    model User {
      id    Int    @id
      posts Post[]
    }
    model Post {
      id       Int  @id
      authorId Int
      author   User @relation(fields: [authorId], references: [id])
    }
    """
    prisma_spec = scan_sql_or_prisma_to_erd_spec(prisma)
    assert len(prisma_spec["edges"]) == 1
    assert prisma_spec["edges"][0]["source"] == "Post"
    assert prisma_spec["edges"][0]["target"] == "User"
    assert prisma_spec["edges"][0]["label"] == "authorId"


def test_canvas_dangling_edges_unresolved_string_edges_and_xml_escaping() -> None:
    spec = {
        "font_family": 'Segoe "Pro" <UI> & Co',
        "bg_color": "#FFFFFF",
        "nodes": [
            {"id": 'node"&1', "label": 'A < B & "C"', "x": 50, "y": 50, "width": 160, "height": 80},
            {"id": "n2", "label": "Two", "x": 320, "y": 50, "width": 160, "height": 80},
        ],
        "edges": "does_not_exist_connections.json",
    }
    diag = PrecisionDiagram.from_spec(spec, base_dir=None)
    assert diag.edges == []

    # Dangling edge must not KeyError during route computation, SVG render, or collision check
    diag.add_edge("node\"&1", "missing_target", label="orphan")
    assert diag._calculate_manhattan_route(diag.edges[0]) == []
    assert diag.check_label_node_collisions() == []
    svg = diag.to_svg()
    parsed = ET.fromstring(svg)
    assert parsed.tag.endswith("svg")


def test_mxgraph_layout_non_overlapping_table_type_labels_and_unique_temp(tmp_path: Path) -> None:
    # Tall + wide nodes in grid fallback & layered DAG must never overlap (AABB)
    grid_nodes = [
        {"id": f"g{i}", "width": 340, "height": 220}
        for i in range(4)
    ]
    _layout_spec_nodes(grid_nodes, [])
    for i in range(len(grid_nodes)):
        for j in range(i + 1, len(grid_nodes)):
            a, b = grid_nodes[i], grid_nodes[j]
            ox = not (a["x"] + a["width"] <= b["x"] or b["x"] + b["width"] <= a["x"])
            oy = not (a["y"] + a["height"] <= b["y"] or b["y"] + b["height"] <= a["y"])
            assert not (ox and oy), f"Grid overlap between {a['id']} and {b['id']}"

    dag_nodes = [
        {"id": "d1", "width": 360, "height": 240},
        {"id": "d2", "width": 360, "height": 240},
        {"id": "d3", "width": 320, "height": 220},
    ]
    dag_edges = [{"source": "d1", "target": "d3"}, {"source": "d2", "target": "d3"}]
    _layout_spec_nodes(dag_nodes, dag_edges)
    for i in range(len(dag_nodes)):
        for j in range(i + 1, len(dag_nodes)):
            a, b = dag_nodes[i], dag_nodes[j]
            ox = not (a["x"] + a["width"] <= b["x"] or b["x"] + b["width"] <= a["x"])
            oy = not (a["y"] + a["height"] <= b["y"] or b["y"] + b["height"] <= a["y"])
            assert not (ox and oy), f"DAG overlap between {a['id']} and {b['id']}"

    # type='table' with columns must take ERD branch & preserve custom display label
    captured_xml: list[str] = []

    def _cap_mx(xml_str: str, png_path: str, scale: int = 2) -> dict:
        captured_xml.append(xml_str)
        Image.new("RGB", (60, 60), (255, 255, 255)).save(png_path)
        return {"png_path": png_path, "dimensions_px": (60, 60), "file_size_bytes": os.path.getsize(png_path)}

    spec = {
        "output_path": str(tmp_path / "tbl.png"),
        "nodes": [
            {
                "id": "cust",
                "type": "table",
                "label": "Khach Hang",
                "columns": [{"name": "id", "type": "int", "is_pk": True}],
            }
        ],
        "edges": [],
    }
    with patch("core.diagrams.mxgraph.render_mxgraph_to_png", side_effect=_cap_mx):
        render_diagram(spec)
    assert len(captured_xml) == 1
    assert 'value="Khach Hang"' in captured_xml[0]

    # render_mxgraph_to_png unique temp paths + cleanup on error
    seen_shots: list[str] = []

    def _fake_browser(cmd, capture_output=True, text=True, timeout=60):
        for arg in cmd:
            if isinstance(arg, str) and arg.startswith("--screenshot="):
                seen_shots.append(arg.split("=", 1)[1])
        return SimpleNamespace(returncode=1, stderr="simulated fail", stdout="")

    with patch("core.diagrams.mxgraph._find_chromium_executable", return_value="chrome.exe"), \
         patch("core.diagrams.mxgraph.subprocess.run", side_effect=_fake_browser):
        for idx in range(2):
            with pytest.raises(RuntimeError):
                render_mxgraph_to_png("<mxGraphModel><root/></mxGraphModel>", str(tmp_path / f"fail_{idx}.png"))
    assert len(seen_shots) == 2
    assert seen_shots[0] != seen_shots[1]
    assert not any(os.path.exists(p) for p in seen_shots)


def test_legacy_mermaid_and_plantuml_temp_cleanup_and_timeouts(tmp_path: Path) -> None:
    # Missing mmdc -> raises before writing stray .mmd file
    before_tmp = set(os.listdir(tempfile.gettempdir()))
    with patch("core.diagrams.legacy.mermaid._find_mmdc_cmd", side_effect=FileNotFoundError("no mmdc")):
        with pytest.raises(FileNotFoundError):
            render_mermaid_to_png({"mermaid_code": "graph TD\nA-->B", "output_path": str(tmp_path / "m.png")})
    after_tmp = set(os.listdir(tempfile.gettempdir()))
    assert not [f for f in (after_tmp - before_tmp) if f.endswith(".mmd")]

    # Mermaid TimeoutExpired -> cleans temp .mmd and passes timeout + encoding='utf-8'
    captured_kwargs = {}

    def _timeout_run(cmd, **kwargs):
        captured_kwargs.update(kwargs)
        raise subprocess.TimeoutExpired(cmd=cmd, timeout=120)

    with patch("core.diagrams.legacy.mermaid._find_mmdc_cmd", return_value=["mmdc"]), \
         patch("core.diagrams.legacy.mermaid.subprocess.run", side_effect=_timeout_run):
        with pytest.raises(subprocess.TimeoutExpired):
            render_mermaid_to_png({"mermaid_code": "graph TD\nA-->B", "output_path": str(tmp_path / "m2.png")})
    assert captured_kwargs.get("timeout") == 120
    assert captured_kwargs.get("encoding") == "utf-8"

    # PlantUML TimeoutExpired -> cleans BOTH temp .puml AND temp_out_dir
    before_puml = set(os.listdir(tempfile.gettempdir()))
    with patch("core.diagrams.legacy.plantuml._find_java_cmd", return_value="java"), \
         patch("core.diagrams.legacy.plantuml._find_plantuml_jar", return_value="plantuml.jar"), \
         patch("core.diagrams.legacy.plantuml.subprocess.run", side_effect=_timeout_run):
        with pytest.raises(subprocess.TimeoutExpired):
            render_plantuml_to_png({"plantuml_code": "@startuml\nA->B\n@enduml", "output_path": str(tmp_path / "p.png")})
    after_puml = set(os.listdir(tempfile.gettempdir()))
    leaked = [f for f in (after_puml - before_puml) if f.startswith("plantuml_out_") or f.endswith(".puml")]
    assert leaked == []
