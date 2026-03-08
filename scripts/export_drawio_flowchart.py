#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
from html import escape
from pathlib import Path


BASE_STYLE = (
    "whiteSpace=wrap;html=1;strokeColor=#5B7CFA;fillColor=#FFFFFF;"
    "fontColor=#1F1F1F;fontSize=20;fontFamily=Microsoft YaHei;"
)

SHAPE_STYLES = {
    "rounded": f"rounded=1;arcSize=14;{BASE_STYLE}",
    "rect": f"rounded=0;{BASE_STYLE}",
    "para": f"shape=parallelogram;perimeter=parallelogramPerimeter;{BASE_STYLE}",
    "diamond": f"shape=rhombus;{BASE_STYLE}",
    "ellipse": f"ellipse;{BASE_STYLE}",
}

EDGE_STYLE = (
    "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;"
    "html=1;strokeColor=#5B7CFA;endArrow=classic;endFill=1;"
    "fontColor=#1F1F1F;fontSize=20;fontFamily=Microsoft YaHei;"
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convert layout JSON to a draw.io XML file.")
    parser.add_argument("--input-json", required=True, help="Path to the flowchart layout JSON file.")
    parser.add_argument("--drawio-output", required=True, help="Path to write the .drawio file.")
    parser.add_argument("--default-page-width", type=int, default=1200, help="Fallback page width.")
    parser.add_argument("--default-page-height", type=int, default=1800, help="Fallback page height.")
    return parser.parse_args()


def get_shape_style(shape: str) -> str:
    return SHAPE_STYLES.get(shape, SHAPE_STYLES["rect"])


def xml_escape(text: str) -> str:
    return escape(text, quote=True).replace("\n", "&#xa;")


def build_drawio_xml(data: dict, page_width: int, page_height: int) -> str:
    lines: list[str] = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<mxfile host="app.diagrams.net" version="26.0.11">',
        '  <diagram name="Page-1">',
        (
            f'    <mxGraphModel dx="{page_width}" dy="{page_height}" grid="1" '
            f'gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" '
            f'fold="1" page="1" pageScale="1" pageWidth="{page_width}" '
            f'pageHeight="{page_height}" background="#FFFFFF" math="0" shadow="0">'
        ),
        "      <root>",
        '        <mxCell id="0"/>',
        '        <mxCell id="1" parent="0"/>',
    ]

    for node in data["nodes"]:
        value = xml_escape(str(node["text"]))
        style = get_shape_style(str(node["shape"]))
        lines.extend(
            [
                (
                    f'        <mxCell id="{node["id"]}" value="{value}" '
                    f'style="{style}" vertex="1" parent="1">'
                ),
                (
                    f'          <mxGeometry x="{node["x"]}" y="{node["y"]}" '
                    f'width="{node["w"]}" height="{node["h"]}" as="geometry"/>'
                ),
                "        </mxCell>",
            ]
        )

    for edge in data["edges"]:
        label = ""
        if edge.get("label") is not None:
            label = xml_escape(str(edge["label"]))

        lines.extend(
            [
                (
                    f'        <mxCell id="{edge["id"]}" value="{label}" '
                    f'style="{EDGE_STYLE}" edge="1" parent="1" '
                    f'source="{edge["from"]}" target="{edge["to"]}">'
                ),
                '          <mxGeometry relative="1" as="geometry">',
            ]
        )

        points = edge.get("points", [])
        if len(points) > 2:
            lines.append('            <Array as="points">')
            for point in points[1:-1]:
                lines.append(f'              <mxPoint x="{point[0]}" y="{point[1]}"/>')
            lines.append("            </Array>")

        label_pos = edge.get("labelPos")
        if label_pos is not None:
            lines.append(f'            <mxPoint x="{label_pos[0]}" y="{label_pos[1]}" as="offset"/>')

        lines.extend(
            [
                "          </mxGeometry>",
                "        </mxCell>",
            ]
        )

    lines.extend(
        [
            "      </root>",
            "    </mxGraphModel>",
            "  </diagram>",
            "</mxfile>",
        ]
    )
    return "\n".join(lines) + "\n"


def main() -> int:
    args = parse_args()
    input_path = Path(args.input_json)
    if not input_path.exists():
        raise FileNotFoundError(f"Input JSON not found: {input_path}")

    output_path = Path(args.drawio_output)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    data = json.loads(input_path.read_text(encoding="utf-8"))
    page_width = int(data.get("width", args.default_page_width))
    page_height = int(data.get("height", args.default_page_height))

    xml = build_drawio_xml(data, page_width, page_height)
    output_path.write_text(xml, encoding="utf-8")

    print(f"[OK] drawio={output_path}")
    print("[OK] font_size=20")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
