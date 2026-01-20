# -*- coding: utf-8 -*-
# Rigorous Join Diagram generator (Graphviz) - ENGLISH + CJK FONT SUPPORT
# Output: SAP_Join_Diagram_Rigorous_v1.0.{dot,png,pdf}
#
# Prereq:
#   1) Install Graphviz and ensure `dot` is in PATH
#   2) Install a CJK-capable font
#      Windows: Microsoft YaHei
#      macOS:   PingFang SC
#      Linux:   Noto Sans CJK SC (recommended)
#
# Notes (rigorous join principle):
#   - Build the Sales Order LINE grain hub first: SO_LINE = VBAK JOIN VBAP (VBELN+POSNR).
#   - Other domains (Billing/Delivery/etc.) should JOIN via the SO_LINE hub on composite reference keys,
#     otherwise joins may "break the chain" or cause row explosion.

from pathlib import Path
import subprocess
import shutil
import platform

out_dir = Path(".")
dot_path = out_dir / "SAP_Join_Diagram_Rigorous_v1.0.dot"
png_path = out_dir / "SAP_Join_Diagram_Rigorous_v1.0.png"
pdf_path = out_dir / "SAP_Join_Diagram_Rigorous_v1.0.pdf"

# 1) Check whether Graphviz 'dot' is available
dot_bin = shutil.which("dot")
if not dot_bin:
    raise RuntimeError(
        "Graphviz 'dot' was not found. Please install Graphviz and add its bin folder to PATH.\n"
        "Windows: install Graphviz and add ...\\Graphviz\\bin to PATH\n"
        "macOS: brew install graphviz\n"
        "Linux: sudo apt-get install graphviz"
    )

# 2) Pick a CJK-capable font by OS (edit if needed)
sys_name = platform.system()
if sys_name == "Windows":
    FONTNAME = "Microsoft YaHei"
elif sys_name == "Darwin":
    FONTNAME = "PingFang SC"
else:
    FONTNAME = "Noto Sans CJK SC"  # Linux recommended
    # FONTNAME = "WenQuanYi Zen Hei"  # alternative

# 3) DOT source (all English labels; font supports Chinese if you later add CN text)
rigorous_dot = f'''
digraph JOIN_RIGOROUS {{
  graph [
    rankdir=LR,
    bgcolor="white",
    pad="0.25",
    nodesep="0.55",
    ranksep="0.80",
    dpi=240,
    labelloc="t",
    label="Rigorous Version (Build SO Line Grain First; Other Domains Join via SO Line)",
    fontsize=18,
    fontname="{FONTNAME}",
    charset="UTF-8"
  ];
  node  [shape=plaintext, fontname="{FONTNAME}"];
  edge  [color="#444444", fontcolor="#222222", fontsize=11, fontname="{FONTNAME}", penwidth=1.4];

  subgraph cluster_master {{
    label="Master Data";
    color="#C7D2FE";
    style="rounded";

    KNA1 [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E8F3FF"><B>KNA1</B> Customer Master</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: KUNNR</TD></TR>
      </TABLE>
    >];

    KNVV [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E8F3FF"><B>KNVV</B> Customer Sales Area</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: KUNNR+VKORG+VTWEG+SPART</TD></TR>
        <TR><TD ALIGN="LEFT">Common filter: VKORG=1900</TD></TR>
      </TABLE>
    >];

    MARA [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E9FBEA"><B>MARA</B> Material Master</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: MATNR</TD></TR>
      </TABLE>
    >];

    MAKT [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E9FBEA"><B>MAKT</B> Material Description</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: MATNR+SPRAS</TD></TR>
        <TR><TD ALIGN="LEFT">Common filter: SPRAS=ZH</TD></TR>
      </TABLE>
    >];

    MARM [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E9FBEA"><B>MARM</B> Units of Measure / Conversion</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: MATNR+MEINH</TD></TR>
      </TABLE>
    >];

    KNA1 -> KNVV [label="1 : N\nKNA1.KUNNR = KNVV.KUNNR", arrowsize=0.9];
    MARA -> MAKT [label="1 : N\nMARA.MATNR = MAKT.MATNR", arrowsize=0.9];
    MARA -> MARM [label="1 : N\nMARA.MATNR = MARM.MATNR", arrowsize=0.9];
  }}

  subgraph cluster_sales {{
    label="Sales Order";
    color="#FDBA74";
    style="rounded";

    VBAK [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#FFF7ED"><B>VBAK</B> Sales Order Header</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: VBELN</TD></TR>
        <TR><TD ALIGN="LEFT">KUNNR (Sold-to)</TD></TR>
        <TR><TD ALIGN="LEFT">AUDAT (order date)</TD></TR>
      </TABLE>
    >];

    VBAP [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#FFF7ED"><B>VBAP</B> Sales Order Item</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: VBELN+POSNR</TD></TR>
        <TR><TD ALIGN="LEFT">MATNR</TD></TR>
      </TABLE>
    >];

    SO_LINE [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#FFEDD5"><B>SO_LINE (Fact Grain)</B></TD></TR>
        <TR><TD ALIGN="LEFT"><B>Grain</B>: VBELN+POSNR</TD></TR>
        <TR><TD ALIGN="LEFT">= (VBAK JOIN VBAP) on VBELN</TD></TR>
        <TR><TD ALIGN="LEFT">Use this as the hub for downstream joins</TD></TR>
      </TABLE>
    >];

    KNA1 -> VBAK [label="1 : N\nKNA1.KUNNR = VBAK.KUNNR", arrowsize=0.9];
    VBAK -> VBAP [label="1 : N\nVBAK.VBELN = VBAP.VBELN", arrowsize=0.9];

    // Build the hub first
    VBAP -> SO_LINE [style=dashed, label="Base grain: VBELN+POSNR", arrowsize=0.8];
    VBAK -> SO_LINE [style=dashed, label="Enrich header attrs on VBELN", arrowsize=0.8];

    MARA -> VBAP [label="1 : N\nMARA.MATNR = VBAP.MATNR", arrowsize=0.9];
  }}

  subgraph cluster_billing {{
    label="Billing";
    color="#FCA5A5";
    style="rounded";

    VBRK [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#FEF2F2"><B>VBRK</B> Billing Document Header</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: VBELN</TD></TR>
        <TR><TD ALIGN="LEFT">FKDAT (billing date)</TD></TR>
      </TABLE>
    >];

    VBRP [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#FEF2F2"><B>VBRP</B> Billing Document Item</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: VBELN+POSNR</TD></TR>
        <TR><TD ALIGN="LEFT">AUBEL (Ref Sales Order)</TD></TR>
        <TR><TD ALIGN="LEFT">AUPOS (Ref Sales Order Item)</TD></TR>
      </TABLE>
    >];

    VBRK -> VBRP [label="1 : N\nVBRK.VBELN = VBRP.VBELN", arrowsize=0.9];

    // Join billing items to the SO_LINE hub on the composite ref key
    SO_LINE -> VBRP [label="1 : N\n(SO_LINE.VBELN, SO_LINE.POSNR) = (VBRP.AUBEL, VBRP.AUPOS)\n(avoid using AUPOS alone)", arrowsize=0.9];
  }}

  subgraph cluster_delivery {{
    label="Delivery";
    color="#A7F3D0";
    style="rounded";

    LIPS [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#ECFDF5"><B>LIPS</B> Delivery Item</TD></TR>
        <TR><TD ALIGN="LEFT"><B>PK</B>: VBELN+POSNR</TD></TR>
        <TR><TD ALIGN="LEFT">VGBEL (Ref Sales Order)</TD></TR>
        <TR><TD ALIGN="LEFT">VGPOS (Ref Sales Order Item)</TD></TR>
      </TABLE>
    >];

    // Join delivery items to the SO_LINE hub on the composite ref key
    SO_LINE -> LIPS [label="1 : N\n(SO_LINE.VBELN, SO_LINE.POSNR) = (LIPS.VGBEL, LIPS.VGPOS)", arrowsize=0.9];
  }}

  subgraph cluster_rebate {{
    label="Rebate / Condition Contract";
    color="#93C5FD";
    style="rounded";

    Month [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#F5F7FA"><B>Month Key</B></TD></TR>
        <TR><TD ALIGN="LEFT">YYYY-MM</TD></TR>
        <TR><TD ALIGN="LEFT">AnchorDate = 1st day of month</TD></TR>
      </TABLE>
    >];

    WCOCOH [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E8F3FF"><B>WCOCOH</B> Condition Contract Header</TD></TR>
        <TR><TD ALIGN="LEFT"><B>Key</B>: NUM</TD></TR>
        <TR><TD ALIGN="LEFT">CUST_OWNER (Customer), DEACT</TD></TR>
        <TR><TD ALIGN="LEFT">Validity: DATE_FROM &lt;= AnchorDate &lt;= DATE_TO</TD></TR>
      </TABLE>
    >];

    KONH [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E8F3FF"><B>KONH</B> Condition Record Header</TD></TR>
        <TR><TD ALIGN="LEFT"><B>Key</B>: CCNUM + KNUMH</TD></TR>
        <TR><TD ALIGN="LEFT">Filter: KSCHL=ZRB1</TD></TR>
        <TR><TD ALIGN="LEFT">Validity: DATAB &lt;= AnchorDate &lt;= DATBI</TD></TR>
      </TABLE>
    >];

    KONP [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E8F3FF"><B>KONP</B> Condition Record Item</TD></TR>
        <TR><TD ALIGN="LEFT"><B>Key</B>: KNUMH</TD></TR>
        <TR><TD ALIGN="LEFT">Filter: KSCHL=ZRB1</TD></TR>
        <TR><TD ALIGN="LEFT">KBETR (Condition Value)</TD></TR>
      </TABLE>
    >];

    RateMap [label=<
      <TABLE BORDER="0" CELLBORDER="1" CELLSPACING="0" CELLPADDING="7">
        <TR><TD BGCOLOR="#E9FBEA"><B>RateMap (Final Output)</B></TD></TR>
        <TR><TD ALIGN="LEFT"><B>Grain (1:1)</B>: Customer + Month + DEACT</TD></TR>
        <TR><TD ALIGN="LEFT"><B>RebateRate</B> = (KBETR/10) * (-1) (positive)</TD></TR>
        <TR><TD ALIGN="LEFT"><B>Dedup</B>: if multiple rows per key, pick 1 by priority rules</TD></TR>
      </TABLE>
    >];

    WCOCOH -> KONH [label="1 : N\nWCOCOH.NUM = KONH.CCNUM", arrowsize=0.9];
    KONH   -> KONP [label="1 : N\nKONH.KNUMH = KONP.KNUMH", arrowsize=0.9];
    KONP   -> RateMap [label="Derive + Deduplicate → RateMap", arrowsize=0.9];

    Month  -> WCOCOH [style=dashed, label="Validity check by AnchorDate", arrowsize=0.8];
    Month  -> KONH   [style=dashed, label="Validity check by AnchorDate", arrowsize=0.8];
    Month  -> RateMap [style=dashed, label="RateMap.Month", arrowsize=0.8];
  }}

  // Apply RateMap (anchored to SO_LINE so downstream stays connected)
  RateMap -> SO_LINE [label="1 : N\nRateMap.Customer = VBAK.KUNNR (in SO_LINE)\nRateMap.Month = Month(VBAK.AUDAT)", arrowsize=0.9];
}}
'''

dot_path.write_text(rigorous_dot, encoding="utf-8")
subprocess.run([dot_bin, "-Tpng", str(dot_path), "-o", str(png_path)], check=True)
subprocess.run([dot_bin, "-Tpdf", str(dot_path), "-o", str(pdf_path)], check=True)

print("Generated:")
print(" PY :", Path(__file__).resolve())
print(" DOT:", dot_path.resolve())
print(" PNG:", png_path.resolve())
print(" PDF:", pdf_path.resolve())
