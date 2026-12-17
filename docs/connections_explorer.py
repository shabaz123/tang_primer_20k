#!/usr/bin/env python3
"""GW2A-18 / PG256 / Tang Primer 20k Connections Explorer. Rev 1.0

Run with Python 3.9+ (no pip dependencies):
    python connections_explorer.py

The GUI needs Tkinter, included with most Python installers. On Linux, use
your distribution's python3-tk package if Tkinter is unavailable.

Optional headless export (Tkinter not needed):
    python connections_explorer.py --export ballmap.svg
    python connections_explorer.py --list-themes
    python connections_explorer.py --theme "Resistor Classic" --export classic.svg
    python connections_explorer.py --preset my_palette.json --export custom.svg

Data source: Gowin UG110-1.7.3E_GW2A-18 Pinout.xlsx,
"Pin List" worksheet, PG256 column (NOT PG256S/C/E/CF/SF).
The embedded table includes all 256 balls. Coordinates are displayed in the
same order as the supplied diagram; no top/bottom-view assumption is made.
Preview and SVG export use the same drawing model.
Tang Primer mode uses the attached Sipeed SOM schematic, revision 1.2.
    python connections_explorer.py --view tang --export tang.svg
    python connections_explorer.py --export-board-csv tang.csv
    python connections_explorer.py --export-edge-csv edge.csv
"""

from __future__ import annotations
import argparse
from collections import Counter
import csv
from dataclasses import dataclass, asdict, field, replace
import json
from pathlib import Path
import re
import sys
from typing import Optional
import xml.etree.ElementTree as ET

ROWS = "ABCDEFGHJKLMNPRT"
COLS = tuple(range(1, 17))
SOURCE = "Source: Gowin UG110-1.7.3E · Pin List / PG256"
BANKS = tuple(str(i) for i in range(8))
PIN_TYPES = BANKS + ("POWER", "GND", "EXTR", "NC")
PALETTE_KEYS = PIN_TYPES + ("background", "grid", "text")
# Edit these dictionaries to add permanent themes. Order: banks 0–7,
# power, ground, EXTR, NC, page background, grid, page text.
THEME_VALUES = {
    "Resistor Pastel": (
        "#C9CDD2", "#C5A58B", "#F0A5A5", "#F6C09A",
        "#F2DF86", "#ACD5B0", "#9FC7EA", "#C7B3E5",
        "#2E405E", "#425052", "#705A74", "#E8E8E8",
        "#FFFFFF", "#FFFFFF", "#25313D"),
    "Resistor Classic": (
        "#232427", "#85532D", "#D93836", "#ED8B24",
        "#F3D13A", "#398B50", "#3675CD", "#8254B7",
        "#233750", "#5C5F63", "#9D416C", "#DEDEDE",
        "#FFFFFF", "#FFFFFF", "#17202A"),
    "Resistor Muted": (
        "#8B909A", "#AA8066", "#C96E70", "#D99358",
        "#CFB660", "#78A17A", "#729AC7", "#9981B8",
        "#31435B", "#484B4F", "#7E536C", "#E2E3E5",
        "#FBFAF8", "#F7F6F1", "#30383E"),
    "Nordic": (
        "#D3DBE7", "#AABED2", "#E9B4AE", "#E9CDA4",
        "#F1E7AA", "#B4D5C9", "#83B3BD", "#B8ADD5",
        "#354E64", "#465957", "#9B6E76", "#DADADA",
        "#F8FAFA", "#F8FAFA", "#263C47"),
    "Botanical": (
        "#D8D4C8", "#C3A084", "#D99FAD", "#E8B882",
        "#E6D48A", "#80B58E", "#91BBC4", "#B2A1CE",
        "#315B51", "#3C4840", "#875B66", "#E5E3DC",
        "#FFFEF8", "#FFFEF8", "#303E35"),
    "Reference Soft": (
        "#D97E82", "#B0DB83", "#86B8EB", "#E5C15E",
        "#E7A0CA", "#69A982", "#B39BE1", "#84D0D1",
        "#33415D", "#65454A", "#686B75", "#E4E5E7",
        "#FFFFFF", "#FFFFFF", "#27313D"),
    "Scientific Bright": (
        "#5B91C5", "#E0A13D", "#66B6A8", "#D77E91",
        "#B7C95A", "#AC93CD", "#E18F57", "#9CC7E3",
        "#263D66", "#4E5359", "#784B70", "#D9DADD",
        "#FCFCFD", "#FCFCFD", "#242D37"),
    "Dark Slate": (
        "#778292", "#BC967A", "#D87882", "#E8A16F",
        "#E1CA79", "#80BC94", "#82B6EA", "#B7A0E2",
        "#334E76", "#3F5A53", "#925A7C", "#525C68",
        "#1B242F", "#1B242F", "#E9EFF7"),
}
THEMES = {name: dict(zip(PALETTE_KEYS, values))
          for name, values in THEME_VALUES.items()}
DEFAULT_THEME = "Resistor Pastel"
COLOR_LABELS = {**{str(i): f"Bank {i}" for i in range(8)},
                "POWER": "Power", "GND": "Ground", "EXTR": "EXTR",
                "NC": "NC", "background": "Paper", "grid": "Grid",
                "text": "Text"}

# TSV: ball, category, pin name, DQS, configuration, differential pair,
# LVDS column, package note. Blank fields mean blank in the source.
PIN_DATA = """\
A1	POWER	VCC					
A2	5	IOB13B	DQ5		Comp_of_IOB13A	NONE	
A3	5	IOB4A	DQ4		True_of_IOB4B	Yes	
A4	5	IOB2A	DQ4		True_of_IOB2B	Yes	
A5	5	IOB7A	DQ4		True_of_IOB7B	NONE	
A6	2	IOR26B/TDI	DQ10	TDI	Comp_of_IOR26A	Yes	
A7	2	IOR26A/TCK	DQ10	TCK	True_of_IOR26B	Yes	
A8	6	IOL29B/GCLKC_6	DQ2	GCLKC_6	Comp_of_IOL29A	Yes	
A9	7	IOL27A/GCLKT_7	DQ1	GCLKT_7	True_of_IOL27B	NONE	
A10	6	IOL33B	DQ2		Comp_of_IOL33A	Yes	
A11	7	IOL15A	DQ1		True_of_IOL15B	Yes	
A12	7	IOL13B	DQ1		Comp_of_IOL13A	Yes	
A13	3	IOR32A/READY	DQ9	READY	True_of_IOR32B	NONE	
A14	7	IOL8B/LPLL1_C_fb	DQ0	LPLL1_C_fb	Comp_of_IOL8A	Yes	
A15	7	IOL2B	DQ0		Comp_of_IOL2A	Yes	
A16	POWER	VCC					
B1	5	IOB8A	DQ4		True_of_IOB8B	Yes	
B2	GND	VSS					
B3	5	IOB13A	DQ5		True_of_IOB13B	NONE	
B4	5	IOB4B	DQ4		Comp_of_IOB4A	Yes	
B5	6	IOL47B/LPLL2_C_fb	DQ3	LPLL2_C_fb	Comp_of_IOL47A	Yes	
B6	5	IOB7B	DQ4		Comp_of_IOB7A	NONE	
B7	6	IOL40A	DQ2		True_of_IOL40B	Yes	
B8	2	IOR25B/TMS	DQ10	TMS	Comp_of_IOR25A	NONE	
B9	6	IOL33A	DQ2		True_of_IOL33B	Yes	
B10	3	IOR31B/RECONFIG_N	DQ9	RECONFIG_N	Comp_of_IOR31A	Yes	
B11	7	IOL13A	DQ1		True_of_IOL13B	Yes	
B12	7	IOL7B/LPLL1_C_in	DQ0	LPLL1_C_in	Comp_of_IOL7A	NONE	
B13	7	IOL8A/LPLL1_T_fb	DQ0	LPLL1_T_fb	True_of_IOL8B	Yes	
B14	7	IOL2A	DQ0		True_of_IOL2B	Yes	
B15	GND	VSS					
B16	3	IOR30B/MODE1	DQ9	MODE1	Comp_of_IOR30A	NONE	
C1	5	IOB14A	DQ5		True_of_IOB14B	Yes	
C2	5	IOB8B	DQ4		Comp_of_IOB8A	Yes	
C3	GND	VSS					
C4	6	IOL47A/LPLL2_T_fb	DQ3	LPLL2_T_fb	True_of_IOL47B	Yes	
C5	5	IOB2B	DQ4		Comp_of_IOB2A	Yes	
C6	2	IOR25A/TDO	DQ10	TDO	True_of_IOR25B	NONE	
C7	6	IOL40B	DQ2		Comp_of_IOL40A	Yes	
C8	6	IOL29A/GCLKT_6	DQ2	GCLKT_6	True_of_IOL29B	Yes	
C9	7	IOL27B/GCLKC_7	DQ1	GCLKC_7	Comp_of_IOL27A	NONE	
C10	3	IOR39A/SCLK	DQ9	SCLK	True_of_IOR39B	NONE	
C11	7	IOL15B	DQ1		Comp_of_IOL15A	Yes	
C12	7	IOL7A/LPLL1_T_in	DQ0	LPLL1_T_in	True_of_IOL7B	NONE	
C13	3	IOR32B/DONE	DQ9	DONE	Comp_of_IOR32A	NONE	
C14	GND	VSS					
C15	3	IOR31A/MODE2	DQ9	MODE2	True_of_IOR31B	Yes	
C16	0	IOT5A	DQ15		True_of_IOT5B	NONE	
D1	5	IOB9B	DQS4		Comp_of_IOB9A	NONE	
D2	5	IOB14B	DQ5		Comp_of_IOB14A	Yes	
D3	5	IOB9A	DQS4		True_of_IOB9B	NONE	
D4	GND	VSS					
D5	POWER	VCCIO6					
D6	5	IOB3A	DQ4		True_of_IOB3B	NONE	
D7	6	IOL53B	DQ3		Comp_of_IOL53A	Yes	
D8	6	IOL38A	DQ2		True_of_IOL38B	Yes	
D9	6	IOL35B	DQ2		Comp_of_IOL35A	Yes	
D10	7	IOL17A	DQ1		True_of_IOL17B	Yes	
D11	7	IOL22A	DQS1		True_of_IOL22B	Yes	
D12	POWER	VCCIO7					
D13	GND	VSS					
D14	1	IOT44A	DQ13		True_of_IOT44B	Yes	
D15	0	IOT5B	DQ15		Comp_of_IOT5A	NONE	
D16	0	IOT4A	DQ15		True_of_IOT4B	Yes	
E1	5	IOB16A	DQ5		True_of_IOB16B	Yes	
E2	5	IOB12A	DQ5		True_of_IOB12B	Yes	
E3	5	IOB12B	DQ5		Comp_of_IOB12A	Yes	
E4	POWER	VCCIO5					
E5	GND	VSS					
E6	6	IOL53A	DQ3		True_of_IOL53B	Yes	
E7	5	IOB3B	DQ4		Comp_of_IOB3A	NONE	
E8	6	IOL45B/LPLL2_C_in	DQ2	LPLL2_C_in	Comp_of_IOL45A	NONE	
E9	6	IOL38B	DQ2		Comp_of_IOL38A	Yes	
E10	7	IOL17B	DQ1		Comp_of_IOL17A	Yes	
E11	6	IOL31B	DQ2		Comp_of_IOL31A	Yes	
E12	GND	VSS					
E13	POWER	VCCIO0					
E14	0	IOT4B	DQ15		Comp_of_IOT4A	Yes	
E15	1	IOT44B	DQ13		Comp_of_IOT44A	Yes	
E16	0	IOT6A	DQ15		True_of_IOT6B	Yes	
F1	5	IOB19B	DQ5		Comp_of_IOB19A	NONE	
F2	5	IOB16B	DQ5		Comp_of_IOB16A	Yes	
F3	5	IOB19A	DQ5		True_of_IOB19B	NONE	
F4	5	IOB18A	DQ5		True_of_IOB18B	Yes	
F5	5	IOB22A	DQ5		True_of_IOB22B	Yes	
F6	GND	VSS					
F7	6	IOL45A/LPLL2_T_in	DQ2	LPLL2_T_in	True_of_IOL45B	NONE	
F8	6	IOL35A	DQ2		True_of_IOL35B	Yes	
F9	6	IOL31A	DQ2		True_of_IOL31B	Yes	
F10	7	IOL11A	DQ1		True_of_IOL11B	Yes	
F11	GND	VSS					
F12	0	IOT12A	DQ14		True_of_IOT12B	Yes	
F13	0	IOT8A	DQ15		True_of_IOT8B	Yes	
F14	0	IOT9A	DQS15		True_of_IOT9B	NONE	
F15	0	IOT6B	DQ15		Comp_of_IOT6A	Yes	
F16	0	IOT9B	DQS15		Comp_of_IOT9A	NONE	
G1	5	IOB24A	DQ5		True_of_IOB24B	Yes	
G2	5	IOB21A	DQS5		True_of_IOB21B	NONE	
G3	5	IOB21B	DQS5		Comp_of_IOB21A	NONE	
G4	5	IOB20B	DQ5		Comp_of_IOB20A	Yes	
G5	5	IOB20A	DQ5		True_of_IOB20B	Yes	
G6	5	IOB18B	DQ5		Comp_of_IOB18A	Yes	
G7	POWER	VCC					
G8	POWER	VCCX					
G9	POWER	VCCIO7					
G10	POWER	VCCPLLL					
G11	0	IOT14A	DQ14		True_of_IOT14B	Yes	
G12	0	IOT8B	DQ15		Comp_of_IOT8A	Yes	
G13	0	IOT12B	DQ14		Comp_of_IOT12A	Yes	
G14	0	IOT13B	DQ14		Comp_of_IOT13A	NONE	
G15	0	IOT13A	DQ14		True_of_IOT13B	NONE	
G16	0	IOT16A	DQ14		True_of_IOT16B	Yes	
H1	4	IOB32B	DQ6		Comp_of_IOB32A	Yes	
H2	5	IOB24B	DQ5		Comp_of_IOB24A	Yes	
H3	4	IOB32A	DQ6		True_of_IOB32B	Yes	
H4	5	IOB26A	DQ5		True_of_IOB26B	Yes	
H5	4	IOB35A	DQ6		True_of_IOB35B	NONE	
H6	5	IOB22B	DQ5		Comp_of_IOB22A	Yes	
H7	POWER	VCCIO5					
H8	GND	VSS					
H9	GND	VSS					
H10	POWER	VCCIO0					
H11	0	IOT27A/GCLKT_0	DQ14	GCLKT_0	True_of_IOT27B	NONE	
H12	0	IOT14B	DQ14		Comp_of_IOT14A	Yes	
H13	0	IOT18A	DQ14		True_of_IOT18B	Yes	
H14	0	IOT20A	DQ14		True_of_IOT20B	Yes	
H15	0	IOT16B	DQ14		Comp_of_IOT16A	Yes	
H16	0	IOT20B	DQ14		Comp_of_IOT20A	Yes	
J1	5	IOB27A/GCLKT_5	DQ5	GCLKT_5	True_of_IOB27B	NONE	
J2	4	IOB34A	DQ6		True_of_IOB34B	Yes	
J3	5	IOB27B/GCLKC_5	DQ5	GCLKC_5	Comp_of_IOB27A	NONE	
J4	4	IOB35B	DQ6		Comp_of_IOB35A	NONE	
J5	4	IOB37A	DQS6		True_of_IOB37B	NONE	
J6	5	IOB26B	DQ5		Comp_of_IOB26A	Yes	
J7	POWER	VCCIO4					
J8	GND	VSS					
J9	GND	VSS					
J10	POWER	VCCIO1					
J11	1	IOT32A	DQ13		True_of_IOT32B	Yes	
J12	0	IOT18B	DQ14		Comp_of_IOT18A	Yes	
J13	0	IOT27B/GCLKC_0	DQ14	GCLKC_0	Comp_of_IOT27A	NONE	
J14	0	IOT22B	DQ14		Comp_of_IOT22A	Yes	
J15	0	IOT24A	DQ14		True_of_IOT24B	Yes	
J16	0	IOT22A	DQ14		True_of_IOT22B	Yes	
K1	4	IOB34B	DQ6		Comp_of_IOB34A	Yes	
K2	4	IOB36B	DQ6		Comp_of_IOB36A	Yes	
K3	4	IOB36A	DQ6		True_of_IOB36B	Yes	
K4	4	IOB39A	DQ6		True_of_IOB39B	NONE	
K5	4	IOB40A	DQ6		True_of_IOB40B	Yes	
K6	4	IOB37B	DQS6		Comp_of_IOB37A	NONE	
K7	POWER	VCCPLLR					
K8	POWER	VCCIO3					
K9	POWER	VCCX					
K10	POWER	VCC					
K11	1	IOT38A	DQ13		True_of_IOT38B	Yes	
K12	1	IOT36B	DQ13		Comp_of_IOT36A	Yes	
K13	1	IOT36A	DQ13		True_of_IOT36B	Yes	
K14	1	IOT30A/GCLKT_1	DQ13	GCLKT_1	True_of_IOT30B	Yes	
K15	1	IOT30B/GCLKC_1	DQ13	GCLKC_1	Comp_of_IOT30A	Yes	
K16	0	IOT24B	DQ14		Comp_of_IOT24A	Yes	
L1	4	IOB38A	DQ6		True_of_IOB38B	Yes	
L2	4	IOB30A/GCLKT_4	DQ6	GCLKT_4	True_of_IOB30B	Yes	
L3	4	IOB38B	DQ6		Comp_of_IOB38A	Yes	
L4	4	IOB40B	DQ6		Comp_of_IOB40A	Yes	
L5	4	IOB39B	DQ6		Comp_of_IOB39A	NONE	
L6	GND	VSS					
L7	EXTR	EXTR[2]					Tie to VSS through 10 kΩ
L8	3	IOR44B	DQ9		Comp_of_IOR44A	Yes	
L9	3	IOR40B	DQ9		Comp_of_IOR40A	Yes	
L10	3	IOR34B/MCLK/D4	DQ9	MCLK/D4	Comp_of_IOR34A	NONE	
L11	GND	VSS					
L12	1	IOT32B	DQ13		Comp_of_IOT32A	Yes	
L13	1	IOT38B	DQ13		Comp_of_IOT38A	Yes	
L14	1	IOT34B	DQ13		Comp_of_IOT34A	Yes	
L15	0	IOT2A	DQ15		True_of_IOT2B	Yes	
L16	1	IOT34A	DQ13		True_of_IOT34B	Yes	
M1	4	IOB30B/GCLKC_4	DQ6	GCLKC_4	Comp_of_IOB30A	Yes	
M2	4	IOB43A	DQ6		True_of_IOB43B	NONE	
M3	4	IOB42A	DQ6		True_of_IOB42B	Yes	
M4	POWER	VCCIO4					
M5	GND	VSS					
M6	3	IOR44A	DQ9		True_of_IOR44B	Yes	
M7	3	IOR47A/RPLL2_T_fb	DQ8	RPLL2_T_fb	True_of_IOR47B	Yes	
M8	3	IOR36A/SO/D1	DQS9	SO/D1	True_of_IOR36B	NONE	
M9	3	IOR34A/MCS_N/D5	DQ9	MCS_N/D5	True_of_IOR34B	NONE	
M10	2	IOR22A	DQS10		True_of_IOR22B	Yes	
M11	2	IOR27B/GCLKC_2	DQ10	GCLKC_2	Comp_of_IOR27A	NONE	
M12	GND	VSS					
M13	POWER	VCCIO1					
M14	1	IOT40A	DQ13		True_of_IOT40B	Yes	
M15	1	IOT40B	DQ13		Comp_of_IOT40A	Yes	
M16	3	IOR30A/MODE0	DQ9	MODE0	True_of_IOR30B	NONE	
N1	4	IOB42B	DQ6		Comp_of_IOB42A	Yes	
N2	4	IOB41A	DQ6		True_of_IOB41B	NONE	
N3	4	IOB43B	DQ6		Comp_of_IOB43A	NONE	
N4	GND	VSS					
N5	POWER	VCCIO3					
N6	3	IOR51A	DQ8		True_of_IOR51B	Yes	
N7	3	IOR47B/RPLL2_C_fb	DQ8	RPLL2_C_fb	Comp_of_IOR47A	Yes	
N8	3	IOR40A	DQ9		True_of_IOR40B	Yes	
N9	3	IOR36B/SSPI_CS_N/D0	DQS9	SSPI_CS_N/D0	Comp_of_IOR36A	NONE	
N10	2	IOR27A/GCLKT_2	DQ10	GCLKT_2	True_of_IOR27B	NONE	
N11	2	IOR22B	DQS10		Comp_of_IOR22A	Yes	
N12	POWER	VCCIO2					
N13	GND	VSS					
N14	1	IOT52B	DQ12		Comp_of_IOT52A	Yes	
N15	1	IOT48A	DQS12		True_of_IOT48B	Yes	
N16	1	IOT52A	DQ12		True_of_IOT52B	Yes	
P1	4	IOB41B	DQ6		Comp_of_IOB41A	NONE	
P2	4	IOB44B	DQ6		Comp_of_IOB44A	Yes	
P3	GND	VSS					
P4	4	IOB45A	DQ6		True_of_IOB45B	NONE	
P5	4	IOB50A	DQ7		True_of_IOB50B	Yes	
P6	3	IOR53A	DQ8		True_of_IOR53B	Yes	
P7	3	IOR49B	DQ8		Comp_of_IOR49A	Yes	
P8	3	IOR42A	DQ9		True_of_IOR42B	Yes	
P9	3	IOR38B/DOUT/WE_N	DQ9	DOUT/WE_N	Comp_of_IOR38A	Yes	
P10	3	IOR33A/MI/D7	DQ9	MI/D7	True_of_IOR33B	Yes	
P11	2	IOR24B	DQ10		Comp_of_IOR24A	Yes	
P12	2	IOR8A/RPLL1_T_fb	DQ11	RPLL1_T_fb	True_of_IOR8B	Yes	
P13	2	IOR11B	DQ10		Comp_of_IOR11A	Yes	
P14	GND	VSS					
P15	1	IOT54A	DQ12		True_of_IOT54B	Yes	
P16	1	IOT48B	DQS12		Comp_of_IOT48A	Yes	
R1	4	IOB44A	DQ6		True_of_IOB44B	Yes	
R2	GND	VSS					
R3	4	IOB48A	DQS7		True_of_IOB48B	Yes	
R4	4	IOB52A	DQ7		True_of_IOB52B	Yes	
R5	4	IOB50B	DQ7		Comp_of_IOB50A	Yes	
R6	4	IOB54A	DQ7		True_of_IOB54B	Yes	
R7	3	IOR49A	DQ8		True_of_IOR49B	Yes	
R8	3	IOR29B/GCLKC_3	DQ9	GCLKC_3	Comp_of_IOR29A	Yes	
R9	3	IOR35A/FASTRD_N/D3	DQ9	FASTRD_N/D3	True_of_IOR35B	Yes	
R10	3	IOR33B/MO/D6	DQ9	MO/D6	Comp_of_IOR33A	Yes	
R11	2	IOR17A	DQ10		True_of_IOR17B	Yes	
R12	2	IOR11A	DQ10		True_of_IOR11B	Yes	
R13	2	IOR20A	DQ10		True_of_IOR20B	Yes	
R14	2	IOR7B/RPLL1_C_in	DQ11	RPLL1_C_in	Comp_of_IOR7A	NONE	
R15	GND	VSS					
R16	1	IOT54B	DQ12		Comp_of_IOT54A	Yes	
T1	POWER	VCC					
T2	4	IOB48B	DQS7		Comp_of_IOB48A	Yes	
T3	4	IOB52B	DQ7		Comp_of_IOB52A	Yes	
T4	4	IOB45B	DQ6		Comp_of_IOB45A	NONE	
T5	4	IOB54B	DQ7		Comp_of_IOB54A	Yes	
T6	3	IOR53B	DQ8		Comp_of_IOR53A	Yes	
T7	3	IOR29A/GCLKT_3	DQ9	GCLKT_3	True_of_IOR29B	Yes	
T8	3	IOR42B	DQ9		Comp_of_IOR42A	Yes	
T9	3	IOR38A/DIN/CLKHOLD_N	DQ9	DIN/CLKHOLD_N	True_of_IOR38B	Yes	
T10	3	IOR35B/SI/D2	DQ9	SI/D2	Comp_of_IOR35A	Yes	
T11	2	IOR24A	DQ10		True_of_IOR24B	Yes	
T12	2	IOR17B	DQ10		Comp_of_IOR17A	Yes	
T13	2	IOR8B/RPLL1_C_fb	DQ11	RPLL1_C_fb	Comp_of_IOR8A	Yes	
T14	2	IOR20B	DQ10		Comp_of_IOR20A	Yes	
T15	2	IOR7A/RPLL1_T_in	DQ11	RPLL1_T_in	True_of_IOR7B	NONE	
T16	POWER	VCC					
"""


@dataclass(frozen=True)
class Pin:
    ball: str
    category: str
    name: str
    dqs: str
    configuration: str
    pair: str
    lvds: str
    note: str

    @property
    def type_name(self):
        return f"I/O bank {self.category}" if self.category in BANKS else {
            "POWER": "Power", "GND": "Ground (VSS)",
            "EXTR": "External resistor", "NC": "Not connected"
        }[self.category]

    def description(self):
        parts = [self.ball, self.name, self.type_name]
        if self.note:
            parts.append(self.note)
        if self.configuration:
            parts.append("Configuration: " + self.configuration)
        if self.dqs:
            parts.append("DQS: " + self.dqs)
        if self.pair:
            parts.append("Pair: " + self.pair)
        if self.lvds:
            parts.append("LVDS (pin list): " + self.lvds)
        return " · ".join(parts)


def load_pins():
    pins = {}
    for line in PIN_DATA.splitlines():
        if not line.strip():
            continue
        pin = Pin(*line.split("\t"))
        if pin.ball in pins or pin.category not in PIN_TYPES:
            raise ValueError(f"Invalid or duplicate pin: {pin}")
        pins[pin.ball] = pin
    expected = {f"{r}{c}" for r in ROWS for c in COLS}
    if set(pins) != expected:
        raise ValueError("Embedded table does not cover exactly the PG256 grid")
    return pins


PINS = load_pins()
PIN_COUNTS = Counter(p.category for p in PINS.values())

# Tang Primer 20K SOM board net map (Sipeed schematic rev 1.2, 2022-09-01).
# Traced from U11A to CARD1A/B and board components; the numeric edge pin
# refers to the physical 204-contact connector, not the adjacent annotation.
# The six JTAG/UART signals traverse 33-ohm series resistors (RN1/R46/R47).
# Columns: ball, U11A net, edge contact, edge-side net, board connection type.
# KiCad's ~{...} syntax denotes active-low signals.
BOARD_DATA = """\
A2				NC
A3	DDR3_A12			DDR
A4	DDR3_A1			DDR
A5	DDR3_A8			DDR
A6	JTAG_TDI	153	A6_IOR26B_JTAG_TDI	JTAG
A7	JTAG_TCK	149	A7_IOR26A_JTAG_TCK	JTAG
A8				NC
A9	A9_IOL27A	148	A9_IOL27A	EDGE
A10				NC
A11	A11_IOL15A	131	A11_IOL15A	EDGE
A12	A12_IOL13B	123	A12_IOL13B	EDGE
A13	A13_IOR32A_READY	98	A13_IOR32A_READY	CFG
A14	A14_IOL8B	113	A14_IOL8B	EDGE
A15	A15_IOL2B	107	A15_IOL2B	EDGE
B1	DDR3_A6			DDR
B3	DDR3_DQ7			DDR
B4				NC
B5				NC
B6				NC
B7	DDR3_A11			DDR
B8	JTAG_TMS	143	B8_IOR25B_JTAG_TMS	JTAG
B9	DDR3_~{RST}			DDR
B10	B10_IOR31B_~{RECFG}	96	B10_IOR31B_~{RECFG}	CFG
B11	B11_IOL13A	129	B11_IOL13A	EDGE
B12	B12_IOL7B	121	B12_IOL7B	EDGE
B13	B13_IOL8A	115	B13_IOL8A	EDGE
B14	B14_IOL2A	109	B14_IOL2A	EDGE
B16	B16_MODE1			MODE
C1	DDR3_DQ5			DDR
C2				NC
C4	DDR3_A4			DDR
C5				NC
C6	JTAG_TDO	147	C6_IOR25A_JTAG_TDO	JTAG
C7	C7_IOL40B_1V5	157	C7_IOL40B_1V5	EDGE
C8	DDR3_A13			DDR
C9	C9_IOL27B	146	C9_IOL27B	EDGE
C10	C10_IOR39A	135	C10_IOR39A	EDGE
C11	C11_IOL15B	125	C11_IOL15B	EDGE
C12	C12_IOL7A	119	C12_IOL7A	EDGE
C13	C13_IOR32B_~{DONE}	136	C13_IOR32B_~{DONE}	CFG
C15	C15_MODE2			MODE
C16	C16_IOT5A_LCD_~{CS}			LCD
D1				NC
D2				NC
D3	DDR3_BA1			DDR
D6	DDR3_A2			DDR
D7	D7_IOL53B_1V5	159	D7_IOL53B_1V5	EDGE
D8	DDR3_A7			DDR
D9				NC
D10	D10_IOL17A	182	D10_IOL17A	EDGE
D11	D11_IOL22A	180	D11_IOL22A	EDGE
D14	LVDS_IOT44_P	103	LVDS_IOT44_P	EDGE
D15	D15_IOR5B_SDIO_DET			SD
D16	LVDS_TX1_P	140	LVDS_TX1_P	TERM
E1	DDR3_DQ6			DDR
E2	DDR3_DQ4			DDR
E3				NC
E6	DDR3_A5			DDR
E7				NC
E8	E8_IOL45B_1V5	160	E8_IOL45B_1V5	EDGE
E9	E9_IOL38B_1V5	158	E9_IOL38B_1V5	EDGE
E10	E10_IOL17B	186	E10_IOL17B	EDGE
E11				NC
E14	LVDS_TX1_N	142	LVDS_TX1_N	TERM
E15	LVDS_IOT44_N	101	LVDS_IOT44_N	EDGE
E16	LVDS_TX2_P	130	LVDS_TX2_P	TERM
F1				NC
F2				NC
F3	DDR3_DQ3			DDR
F4	DDR3_DQ2			DDR
F5	DDR3_DQ1			DDR
F7	DDR3_A0			DDR
F8	DDR3_A3			DDR
F9	DDR3_A9			DDR
F10	F10_IOL11A	176	F10_IOL11A	EDGE
F12	F12_IOT12A_LCD_SCL			LCD
F13	LVDS_IOT8_P	77	LVDS_IOT8_P	EDGE
F14	F14_IOT9A	95	F14_IOT9A	EDGE
F15	LVDS_TX2_N	132	LVDS_TX2_N	TERM
F16	F16_IOT9B	97	F16_IOT9B	EDGE
G1	DDR3_LDM			DDR
G2	DDR3_DQSL_P			DDR
G3	DDR3_DQSL_N			DDR
G4				NC
G5	DDR3_DQ0			DDR
G6				NC
G11	LVDS_IOT14_P	92	LVDS_IOT14_P	EDGE
G12	LVDS_IOT8_N	79	LVDS_IOT8_N	EDGE
G13	G13_IOT12B_LCD_~{RST}			LCD
G14	G14_IOT13B	89	G14_IOT13B	EDGE
G15	G15_IOT13A	91	G15_IOT13A	EDGE
G16	LVDS_TX3_P	68	LVDS_TX3_P	TERM
H1				NC
H2				NC
H3	DDR3_DQ13			DDR
H4	DDR3_BA0			DDR
H5	DDR3_BA2			DDR
H6				NC
H11	H11_IOT27A_OSC_CK			OSC
H12	LVDS_IOT14_N	90	LVDS_IOT14_N	EDGE
H13	LVDS_IOT18_P	84	LVDS_IOT18_P	EDGE
H14	LVDS_TX4_P	64	LVDS_TX4_P	TERM
H15	LVDS_TX3_N	70	LVDS_TX3_N	TERM
H16	LVDS_TX4_N	62	LVDS_TX4_N	TERM
J1	DDR3_CK_P			DDR
J2	DDR3_CKEN			DDR
J3	DDR3_CK_N			DDR
J4				NC
J5	DDR3_DQSU_P			DDR
J6				NC
J11	LVDS_IOT32_P	154	LVDS_IOT32_P	EDGE
J12	LVDS_IOT18_N	86	LVDS_IOT18_N	EDGE
J13	J13_IOT27B_LCD_RS			LCD
J14	LVDS_IOT22_N	85	LVDS_IOT22_N	EDGE
J15	LVDS_TX5_P	58	LVDS_TX5_P	TERM
J16	LVDS_IOT22_P	83	LVDS_IOT22_P	EDGE
K1				NC
K2				NC
K3	DDR3_A10			DDR
K4	DDR3_DQ9			DDR
K5	DDR3_UDM			DDR
K6	DDR3_DQSU_N			DDR
K11	LVDS_IOT38_P	76	LVDS_IOT38_P	EDGE
K12	LVDS_IOT36_N	78	LVDS_IOT36_N	EDGE
K13	LVDS_IOT36_P	80	LVDS_IOT36_P	EDGE
K14	LVDS_RX1_P	52	LVDS_RX1_P	TERM
K15	LVDS_RX1_N	50	LVDS_RX1_N	TERM
K16	LVDS_TX5_N	56	LVDS_TX5_N	TERM
L1	DDR3_DQ11			DDR
L2	DDR3_~{WE}			DDR
L3				NC
L4				NC
L5				NC
L8	LVDS_IOR44_N	200	LVDS_IOR44_N	EDGE
L9	LVDS_IOR40_N	193	LVDS_IOR40_N	EDGE
L10	L10_IOR34B_FLASH_SPI_CLK			FLASH
L12	LVDS_IOT32_N	152	LVDS_IOT32_N	EDGE
L13	LVDS_IOT38_N	74	LVDS_IOT38_N	EDGE
L14	LVDS_RX2_N	46	LVDS_RX2_N	TERM
L15	L15_IOT2A_LCD_SDA			LCD
L16	LVDS_RX2_P	44	LVDS_RX2_P	TERM
M1				NC
M2	DDR3_DQ15			DDR
M3	DDR3_DQ8			DDR
M6	LVDS_IOR44_P	198	LVDS_IOR44_P	EDGE
M7	M7_IOR47A_SDIO_D1			SD
M8	M8_IOR36A_SDIO_D0			SD
M9	M9_IOR34A_FLASH_SPI_~{CS}			FLASH
M10	M10_IOR22A_SDIO_D2			SD
M11	M11_IOR27B_FPGA_TX	11	M11_IOR27B_FPGA_TXO	UART
M14	LVDS_IOT40_P	75	LVDS_IOT40_P	EDGE
M15	LVDS_IOT40_N	73	LVDS_IOT40_N	EDGE
M16	M16_MODE0			MODE
N1				NC
N2	DDR3_DQ10			DDR
N3				NC
N6	N6_IOR51A	175	N6_IOR51A	EDGE
N7	N7_IOR47B	177	N7_IOR47B	EDGE
N8	LVDS_IOR40_P	191	LVDS_IOR40_P	EDGE
N9	N9_IOR36B	181	N9_IOR36B	EDGE
N10	N10_IOR27A_SDIO_CLK			SD
N11	N11_IOR22B_SDIO_D3			SD
N14	LVDS_RX3_N	42	LVDS_RX3_N	TERM
N15	LVDS_RX4_P	36	LVDS_RX4_P	TERM
N16	LVDS_RX3_P	40	LVDS_RX3_P	TERM
P1				NC
P2				NC
P4	DDR3_DQ12			DDR
P5	DDR3_~{CS0}			DDR
P6	LVDS_IOR53_P	29	LVDS_IOR53_P	EDGE
P7	LVDS_IOR49_N	194	LVDS_IOR49_N	EDGE
P8	LVDS_IOR42_P	41	LVDS_IOR42_P	EDGE
P9	LVDS_IOR38_N	47	LVDS_IOR38_N	EDGE
P10	P10_IOR33A_FLASH_SPI_SO			FLASH
P11	LVDS_IOR24_N	51	LVDS_IOR24_N	EDGE
P12	P12_IOR8A_LCD_~{BL}			LCD
P13	LVDS_IOR11_N	65	LVDS_IOR11_N	EDGE
P15	LVDS_RX5_P	30	LVDS_RX5_P	TERM
P16	LVDS_RX4_N	34	LVDS_RX4_N	TERM
R1	DDR3_DQ14			DDR
R3	DDR3_ODT0			DDR
R4	DDR3_~{RAS}			DDR
R5				NC
R6	DDR3_~{CAS}			DDR
R7	LVDS_IOR49_P	192	LVDS_IOR49_P	EDGE
R8	LVDS_IOR29_N	35	LVDS_IOR29_N	EDGE
R9	R9_IOR35A_~{FASTRD}	183	R9_IOR35A_~{FASTRD}	EDGE
R10	R10_IOR33B_FLASH_SPI_SI			FLASH
R11	LVDS_IOR17_P	57	LVDS_IOR17_P	EDGE
R12	LVDS_IOR11_P	63	LVDS_IOR11_P	EDGE
R13	LVDS_IOR20_P	67	LVDS_IOR20_P	EDGE
R14	R14_IOR7B_SDIO_CMD			SD
R16	LVDS_RX5_N	28	LVDS_RX5_N	TERM
T2	T2_IOB48B_1V5	163	T2_IOB48B_1V5	EDGE
T3	T3_IOB52B_1V5	165	T3_IOB52B_1V5	EDGE
T4	T4_IOB45B_1V5	169	T4_IOB45B_1V5	EDGE
T5	T5_IOB54B_1V5	171	T5_IOB54B_1V5	EDGE
T6	LVDS_IOR53_N	27	LVDS_IOR53_N	EDGE
T7	LVDS_IOR29_P	33	LVDS_IOR29_P	EDGE
T8	LVDS_IOR42_N	39	LVDS_IOR42_N	EDGE
T9	LVDS_IOR38_P	45	LVDS_IOR38_P	EDGE
T10	T10_IOR35B_FPGA_~{RST}	15	T10_IOR35B_FPGA_~{RST}	RST
T11	LVDS_IOR24_P	53	LVDS_IOR24_P	EDGE
T12	LVDS_IOR17_N	59	LVDS_IOR17_N	EDGE
T13	T13_IOR8B_FPGA_RX	1	T13_IOR8B_FPGA_RXO	UART
T14	LVDS_IOR20_N	69	LVDS_IOR20_N	EDGE
T15	T15_IOR7A_RPLL1_T_in	81	T15_IOR7A_RPLL1_T_in	EDGE
"""

BOARD_SOURCE = "Source: Sipeed Tang Primer 20K SOM · schematic rev 1.2 · U11 and CARD1A/B; Gowin UG110-1.7.3E"
PACKAGE_VIEW = "FPGA package"
BOARD_VIEW = "Tang Primer 20K"
VIEW_CHOICES = (PACKAGE_VIEW, BOARD_VIEW)
BOARD_GRAY = "#E8EAED"
BOARD_KINDS = {
    "EDGE": "Edge only",
    "TERM": "Optional LVDS termination (NC)",
    "DDR": "DDR3 SDRAM",
    "SD": "microSD / SDIO",
    "LCD": "SPI LCD",
    "FLASH": "SPI flash",
    "MODE": "Boot mode pull-down",
    "OSC": "27 MHz oscillator",
    "JTAG": "JTAG header",
    "UART": "UART header",
    "RST": "Reset supervisor / test point",
    "CFG": "Configuration pull-up",
    "NC": "Unrouted (schematic NC)",
}
BOARD_NOTES = {
    "EDGE": "No other external SOM component shown on this I/O net.",
    "TERM": "Optional LVDS termination resistor footprint R32–R36 or R40–R44, marked NC; verify assembly.",
    "DDR": "Connected to DDR3 SDRAM UD1, including associated series/termination components.",
    "SD": "Connected to microSD socket J2 and associated resistors.",
    "LCD": "Connected to SPI LCD connector J3 or its backlight-control circuit.",
    "FLASH": "Connected to SPI flash U9 via series/stub resistors.",
    "MODE": "Boot mode strap; 4.7 kΩ pull-down to GND (R28/R29/R31).",
    "OSC": "27 MHz oscillator U10 through R20 (22 Ω).",
    "JTAG": "Shared with J1 JTAG/UART header through RN1 (33 Ω).",
    "UART": "Shared with J1 JTAG/UART header through R46/R47 (33 Ω).",
    "RST": "Shared with reset supervisor U4, R1/C18, and test point TP1.",
    "CFG": "Configuration signal with 4.7 kΩ pull-up to +3.3 V (R37/R38/R39).",
    "NC": "Explicit no-connect cross on U11A; not routed to the edge or elsewhere.",
}
# Default rail voltages as drawn; banks 0/1 and 7 can be supplied differently
# via CARD1 voltage inputs, subject to the schematic's R5/R9 warning.
BANK_VOLTAGES = ("3.3 V*", "3.3 V*", "3.3 V", "3.3 V", "1.5 V", "1.5 V", "1.5 V", "3.3 V*")
VOLTAGE_NOTE = "* Banks 0/1 and 7: optional external VCCIO; see schematic R5/R9 notes."


def readable_net(net):
    return re.sub(r"~\{([^}]+)\}", r"\1#", net)

def bank_voltage_note(bank):
    if bank in ("0", "1"):
        return " Banks 0/1 share VCCIO; see schematic R5 before applying an alternate voltage."
    if bank == "7":
        return " Bank 7 VCCIO is selectable; see schematic R9 before applying an alternate voltage."
    return ""


@dataclass(frozen=True)
class BoardConnection:
    ball: str
    net: str
    edge_pin: Optional[int]
    edge_net: str
    kind: str

    @property
    def status(self):
        if self.kind == "EDGE":
            return "Edge only"
        if self.kind == "TERM":
            return "Edge + optional NC termination"
        if self.edge_pin is not None:
            return "Edge + onboard connection"
        if self.kind == "NC":
            return "Unrouted"
        return "Onboard only"

    @property
    def note(self):
        note = BOARD_NOTES[self.kind]
        if self.ball == "A7":
            note += " JTAG_TCK also has R45 (4.7 kΩ) to GND."
        if self.kind == "TERM":
            match = re.fullmatch(r"LVDS_(RX|TX)([1-5])_[PN]", self.net)
            if match:
                ref = (31 if match[1] == "RX" else 39) + int(match[2])
                note = f"Optional LVDS termination resistor R{ref}, marked NC; verify assembly."
        return note + bank_voltage_note(PINS[self.ball].category)

    def description(self):
        where = f"SO-DIMM contact {self.edge_pin}" if self.edge_pin is not None else "No SO-DIMM contact"
        pieces = [where, self.status]
        if self.kind not in ("EDGE", "NC"):
            pieces.append(BOARD_KINDS[self.kind])
        if self.net:
            pieces.append("FPGA net: " + readable_net(self.net))
        if self.edge_net and self.edge_net != self.net:
            pieces.append("Edge net: " + readable_net(self.edge_net))
        voltage = BANK_VOLTAGES[int(PINS[self.ball].category)]
        pieces.append("Bank VCCIO: " + voltage)
        pieces.append(self.note)
        return " · ".join(pieces)


def load_board_connections():
    result = {}
    edges = set()
    for line in BOARD_DATA.splitlines():
        ball, net, edge, edge_net, kind = line.split("\t")
        contact = int(edge) if edge else None
        if ball in result or ball not in PINS or PINS[ball].category not in BANKS or kind not in BOARD_KINDS:
            raise ValueError(f"Invalid Tang Primer ball {ball}")
        if contact is not None:
            if contact in edges or not 1 <= contact <= 204 or not edge_net or not net:
                raise ValueError(f"Invalid Tang Primer edge contact {contact}")
            edges.add(contact)
        elif edge_net:
            raise ValueError(f"Edge net without contact: {ball}")
        if (kind in ("EDGE", "TERM", "JTAG", "UART", "RST", "CFG")) != (contact is not None):
            raise ValueError(f"Board category and edge mapping disagree: {ball}")
        if (kind == "NC") != (not net):
            raise ValueError(f"Missing/unexpected board net: {ball}")
        result[ball] = BoardConnection(ball, net, contact, edge_net, kind)
    assert set(result) == {ball for ball,p in PINS.items() if p.category in BANKS}
    return result


BOARD = load_board_connections()
BOARD_COUNTS = Counter(b.kind for b in BOARD.values())
EDGE_COUNT = sum(b.edge_pin is not None for b in BOARD.values())
SHARED_COUNT = sum(BOARD_COUNTS[k] for k in ("JTAG", "UART", "RST", "CFG"))
EDGE_BY_BANK = Counter(PINS[b.ball].category for b in BOARD.values() if b.edge_pin is not None)
EDGE_CONNECTIONS = {b.edge_pin:b for b in BOARD.values() if b.edge_pin is not None}

# All other connector contacts from CARD1A/B, including contacts wired
# together (e.g. 4/6 and 5/7), not inferred from the adjacent annotations.
EDGE_GROUND = frozenset((
    2,3,8,9,13,14,19,20,25,26,31,32,37,38,43,48,49,54,55,60,61,66,71,72,
    127,128,133,134,138,139,144,145,150,151,155,156,161,162,167,168,172,
    173,178,179,184,185,189,190,195,196
))
EDGE_RAILS = {4:"+5V",5:"+5V",6:"+5V",7:"+5V",22:"+3V3",24:"+3V3",
              164:"F_VCCO0&1",166:"F_VCCO0&1",170:"F_VCCO7",174:"F_VCCO7"}
EDGE_NC = frozenset((10,12,16,17,18,21,23,82,87,88,93,94,99,100,102,104,
                       105,106,108,110,111,112,114,116,117,118,120,122,124,126,
                       137,141,187,188,197,199,201,202,203,204))


def power_board_info(pin):
    """Return board rail and note for non-I/O balls. No unique edge contact."""
    if pin.category == "GND":
        return "GND", "Common board ground; not an individually routed edge I/O."
    if pin.category == "EXTR":
        return "EXTR", "R27, 10 kΩ to GND; not an I/O."
    if pin.name == "VCC":
        return "+1V0", "Core supply rail; not an I/O."
    if pin.name == "VCCX":
        return "+3V3", "VCCX supply rail; not an I/O."
    if pin.name in ("VCCPLLL", "VCCPLLR"):
        return pin.name, "Filtered +1.0 V PLL supply; not an I/O."
    if pin.name.startswith("VCCIO"):
        b = int(pin.name[-1])
        net = "VCCO0&1" if b in (0,1) else "VCCO7" if b == 7 else "+1V5" if b in (4,5,6) else "+3V3"
        return net, f"Bank {b} supply, {BANK_VOLTAGES[b]} as drawn; not an I/O."
    return pin.name, "Non-I/O ball."


def pin_description(pin, board_view=False):
    if not board_view:
        return pin.description()
    if pin.ball in BOARD:
        return f"{pin.ball} · {pin.name} · {pin.type_name} · " + BOARD[pin.ball].description()
    net, note = power_board_info(pin)
    return pin.description() + " · Board rail: " + net + " · " + note


def export_board_csv(path):
    """One record per FPGA ball; filter SO-DIMM contact to obtain edge I/O."""
    with open(path, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow(["FPGA ball", "FPGA pin name", "I/O bank", "Default VCCIO",
                         "SO-DIMM contact", "Connection status", "Onboard purpose",
                         "FPGA net (# = active low)", "Edge net (# = active low)", "Notes"])
        for ball, pin in PINS.items():
            if ball in BOARD:
                b = BOARD[ball]
                writer.writerow([ball, pin.name, pin.category, BANK_VOLTAGES[int(pin.category)],
                                 b.edge_pin or "", b.status, BOARD_KINDS[b.kind],
                                 readable_net(b.net), readable_net(b.edge_net), b.note])
            else:
                net, note = power_board_info(pin)
                writer.writerow([ball, pin.name, "", "", "", "Non-I/O",
                                 pin.type_name, net, "", note])


def export_edge_csv(path):
    """One record per physical SO-DIMM edge contact, including rails and NC."""
    with open(path,"w",newline="",encoding="utf-8-sig") as file:
        writer=csv.writer(file)
        writer.writerow(["SO-DIMM contact","Connection status","Edge net (# = active low)",
                         "FPGA ball","FPGA pin name","I/O bank","Default VCCIO",
                         "Onboard purpose","FPGA net (# = active low)","Notes"])
        for n in range(1,205):
            if n in EDGE_CONNECTIONS:
                b=EDGE_CONNECTIONS[n]
                pin=PINS[b.ball]
                writer.writerow([n,b.status,readable_net(b.edge_net),b.ball,pin.name,
                                 pin.category,BANK_VOLTAGES[int(pin.category)],
                                 BOARD_KINDS[b.kind],readable_net(b.net),b.note])
            elif n in EDGE_GROUND:
                writer.writerow([n,"Ground","GND","","","","","","","Common SOM ground."])
            elif n in EDGE_RAILS:
                rail=EDGE_RAILS[n]
                note=("Board power rail, not I/O." if rail.startswith("+") else
                      "Optional bank supply; see schematic R5/R9 before applying an alternate voltage.")
                writer.writerow([n,"Power / bank supply",rail,"","","","","","",note])
            elif n in EDGE_NC:
                writer.writerow([n,"Unconnected (NC)","","","","","","","","Explicit NC cross on CARD1A/B."])
            else:
                raise ValueError(f"Unmapped edge contact {n}")



@dataclass
class Settings:
    theme: str = DEFAULT_THEME
    colors: dict = field(default_factory=lambda: dict(THEMES[DEFAULT_THEME]))
    title: str = "GW2A-18 · PG256"
    show_title: bool = True
    show_source: bool = True
    show_far_axes: bool = True
    legend: str = "Right"                 # Right, Below, Hidden
    cell_size: int = 44                   # SVG user units / pixels
    cell_gap: float = 0.0
    grid_width: float = 0.9
    corner_radius: float = 0.0
    bank_labels: str = "None"             # None, Bank number, Ball, Pin name
    special_marks: str = "Symbols"        # Symbols, Pin names, None
    include_unused_nc: bool = False
    view: str = PACKAGE_VIEW
    show_edge_numbers: bool = False
    board_gray: str = BOARD_GRAY

    def validate(self):
        if set(self.colors) != set(PALETTE_KEYS):
            raise ValueError("Palette must contain all 15 color entries")
        for key, value in self.colors.items():
            if not isinstance(value, str) or not re.fullmatch(r"#[0-9a-fA-F]{6}", value):
                raise ValueError(f"{key}: expected #RRGGBB color")
        for key, choices in [
            ("legend", LEGEND_CHOICES), ("bank_labels", BANK_LABEL_CHOICES),
            ("special_marks", MARK_CHOICES), ("view", VIEW_CHOICES)
        ]:
            if getattr(self, key) not in choices:
                raise ValueError(f"Invalid {key}")
        if not isinstance(self.board_gray, str) or not re.fullmatch(r"#[0-9a-fA-F]{6}", self.board_gray):
            raise ValueError("Unavailable I/O color must be #RRGGBB")
        if self.theme not in THEMES:
            raise ValueError("Unknown theme")
        if not isinstance(self.title, str) or len(self.title) > 100:
            raise ValueError("Title must be a string of up to 100 characters")
        for key in ("show_title", "show_source", "show_far_axes", "include_unused_nc", "show_edge_numbers"):
            if type(getattr(self, key)) is not bool:
                raise ValueError(f"{key} must be true or false")
        if type(self.cell_size) is not int or not 24 <= self.cell_size <= 96:
            raise ValueError("Cell size must be an integer from 24 to 96")
        for key, maximum in [("cell_gap", 8), ("grid_width", 3), ("corner_radius", 8)]:
            val = getattr(self, key)
            if type(val) not in (float, int) or not 0 <= val <= maximum:
                raise ValueError(f"{key} must be 0–{maximum}")
        return self


LEGEND_CHOICES = ("Right", "Below", "Hidden")
BANK_LABEL_CHOICES = ("None", "Bank number", "Ball", "Pin name")
MARK_CHOICES = ("Symbols", "Pin names", "None")


def theme_settings(name=DEFAULT_THEME):
    return Settings(theme=name, colors=dict(THEMES[name]))


def save_preset(path, settings):
    settings.validate()
    Path(path).write_text(json.dumps({"format": 1, **asdict(settings)},
                                    indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def read_preset(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(data, dict) or data.pop("format", None) != 1:
        raise ValueError("Not a supported ball-map preset (format 1)")
    return Settings(**data).validate()


def luminance(color):
    def linear(v):
        return v / 12.92 if v <= .04045 else ((v + .055) / 1.055) ** 2.4
    r, g, b = [linear(int(color[i:i+2], 16) / 255) for i in (1, 3, 5)]
    return .2126*r + .7152*g + .0722*b


def contrast_ink(fill):
    # Pick the higher-contrast black or white ink automatically.
    l = luminance(fill)
    return "#FFFFFF" if (1.05 / (l + .05)) > ((l + .05) / .05) else "#000000"


@dataclass
class Shape:
    kind: str
    args: dict
    group: str = ""


@dataclass
class Scene:
    width: float
    height: float
    grid_x: float
    grid_y: float
    cell: float
    shapes: list = field(default_factory=list)

    def rect(self, x, y, w, h, fill, stroke="none", sw=0, radius=0, group=""):
        self.shapes.append(Shape("rect", dict(x=x, y=y, width=w, height=h,
                                     fill=fill, stroke=stroke, sw=sw, radius=radius), group))

    def text(self, x, y, value, fill, size, weight="normal", anchor="middle", group=""):
        self.shapes.append(Shape("text", dict(x=x, y=y, value=value, fill=fill,
                                     size=size, weight=weight, anchor=anchor), group))

    def line(self, pts, stroke, sw, group="", dash=None):
        self.shapes.append(Shape("line", dict(points=pts, stroke=stroke, sw=sw, dash=dash), group))

    def circle(self, x, y, radius, fill, group=""):
        self.shapes.append(Shape("circle", dict(x=x, y=y, radius=radius, fill=fill), group))


def marker(scene, x, y, size, category, fill, mode, group="", name=""):
    """Draw non-I/O marks only. Coordinates are center and cell size."""
    if mode == "None":
        return
    ink = contrast_ink(fill)
    if mode == "Pin names":
        value = name or {"POWER": "VCC", "GND": "VSS", "EXTR": "EXTR", "NC": "NC"}[category]
        font = min(size * .34, size * 1.55 / max(1, len(value)))
        scene.text(x, y, value, ink, font, "bold", group=group)
        return
    s = size * .23
    lw = max(.8, size * .045)
    if category == "POWER":
        # A crisp vertical zigzag, akin to the reference power symbol.
        scene.line([(x, y-1.10*s), (x, y-.66*s), (x-.73*s, y-.36*s),
                    (x+.68*s, y-.02*s), (x-.68*s, y+.32*s),
                    (x, y+.64*s), (x, y+1.10*s)], ink, lw, group)
    elif category == "GND":
        scene.line([(x,y-1.08*s), (x,y-.12*s)], ink, lw, group)
        for dy, half in [(-.12, .89), (.25, .61), (.60, .33)]:
            scene.line([(x-half*s, y+dy*s), (x+half*s, y+dy*s)], ink, lw, group)
    elif category in ("EXTR", "NC"):
        scene.text(x, y, "E" if category == "EXTR" else "NC", ink,
                   size*.47 if category == "EXTR" else size*.30, "bold", group=group)


def board_marker(scene, x, y, size, kind, fill, group=""):
    """Compact vector-only marks; shared labels remain legible at small sizes."""
    if kind == "EDGE":
        return
    ink = contrast_ink(fill)
    if kind == "NC":
        # Use a low-contrast ink relative to the configured unavailable fill.
        faint = "#" + "".join(
            f"{round(.72*int(fill[i:i+2],16)+.28*int(ink[i:i+2],16)):02X}"
            for i in (1,3,5))
        a = size*.33
        for direction in (-1,1):
            scene.line([(x-a,y-direction*a),(x+a,y+direction*a)],
                       faint, max(.45,size*.022), group, dash=(size*.085,size*.055))
        return
    if kind == "TERM":
        # Small centered dot, not a reserved-pin abbreviation.
        scene.circle(x,y,size*.053,ink,group)
        return
    lw = max(.65, size*.037)
    def poly(points):
        scene.line([(x+a*size,y+b*size) for a,b in points], ink, lw, group)
    def outline(left, top, w, h, radius=0):
        scene.rect(x+left*size, y+top*size, w*size, h*size,
                   "none", ink, lw, radius*size, group)
    def text(value, dy=0, ratio=.26):
        fs = min(size*ratio, size*1.25/max(1,len(value)))
        scene.text(x, y+dy*size, value, ink, fs, "bold", group=group)

    if kind in ("DDR", "FLASH"):
        # Integrated circuit package and leads; DDR and SPI differ by text.
        outline(-.32,-.25,.64,.50,.035)
        for v in (-.16,0,.16):
            poly([(-.42,v),(-.32,v)])
            poly([(.32,v),(.42,v)])
        scene.text(x,y,"DDR" if kind=="DDR" else "SPI",ink,size*.205,"bold",group=group)
    elif kind == "SD":
        # microSD card silhouette with cut corner and contacts.
        poly([(-.29,-.19),(-.13,-.35),(.27,-.35),(.27,.35),
              (-.29,.35),(-.29,-.19)])
        for v in (-.055,.065,.185):
            poly([(v,-.27),(v,-.12)])
        text("SD",.10,.24)
    elif kind == "LCD":
        outline(-.37,-.29,.74,.58,.035)
        poly([(-.25,.20),(.25,.20)])
        text("LCD",-.04,.22)
    elif kind == "OSC":
        poly([(-.34,-.10),(-.22,-.10),(-.22,-.28),(-.02,-.28),
              (-.02,-.10),(.18,-.10),(.18,-.28),(.34,-.28)])
        text("OSC",.12,.22)
    else:
        text({"MODE":"MODE","JTAG":"JTAG","UART":"UART","RST":"RST",
              "CFG":"CFG"}[kind])


BOARD_LEGEND_NC = [
    ("NC", "Unrouted (NC)"), ("DDR", "DDR3 SDRAM"), ("SD", "microSD / SDIO"),
    ("LCD", "SPI LCD"), ("FLASH", "SPI flash"), ("MODE", "Boot mode straps"),
    ("OSC", "27 MHz clock"),
]
BOARD_LEGEND_EDGE = [
    ("JTAG", "JTAG header"), ("UART", "UART header"),
    ("RST", "Reset / test point"), ("CFG", "Config pull-up"),
    ("TERM", "Optional LVDS term. (NC)"),
]


def board_legend(scene, s, gx, gy, grid, base_w, base_h, gap, pad, u):
    """Show board accessibility, all symbols, counts, and nominal VCCIO."""
    p = s.colors

    def title(x,y,label):
        scene.text(x,y,label,p["text"],17*u,"bold","start")

    def small(x,y,label):
        scene.text(x,y,label,p["text"],11.5*u,anchor="start")

    def item(x,y,kind,label,fill,sz=24*u,font=13*u,show_count=True):
        scene.rect(x,y-sz/2,sz,sz,fill,p["grid"],min(s.grid_width,.65*u),
                   min(s.corner_radius,sz/4))
        if kind in ("POWER","GND","EXTR"):
            marker(scene,x+sz/2,y,sz,kind,fill,s.special_marks,
                   name={"POWER":"VCC","GND":"VSS","EXTR":"EXTR"}[kind])
        elif kind not in BANKS:
            board_marker(scene,x+sz/2,y,sz,kind,fill)
        suffix = f" ({BOARD_COUNTS[kind]})" if show_count and kind in BOARD_COUNTS else ""
        scene.text(x+sz+8*u,y,label+suffix,p["text"],font,anchor="start")

    def bank_item(x,y,bank):
        label=f"Bank {bank} · {BANK_VOLTAGES[int(bank)]}"
        item(x,y,bank,label,p[bank],22*u,12.5*u,False)

    # Shared symbols are shown with a neutral mid-tone sample, not a
    # misleading specific bank color. Actual edge balls retain their bank.
    shared_fill="#A7B0BD"
    if s.legend == "Right":
        lx=base_w+gap-pad
        title(lx,gy+7*u,"Edge I/O · bank colors")
        small(lx,gy+29*u,"No function mark: edge only")
        for i,bank in enumerate(BANKS):
            bank_item(lx+(i%2)*150*u,gy+(57+31*(i//2))*u,bank)
        small(lx,gy+173*u,"* Banks 0/1, 7: optional external VCCIO")
        title(lx,gy+202*u,"No edge connection · gray")
        for i,(kind,label) in enumerate(BOARD_LEGEND_NC):
            item(lx,gy+(231+27*i)*u,kind,label,s.board_gray,22*u)
        title(lx,gy+427*u,"Edge + onboard connection")
        for i,(kind,label) in enumerate(BOARD_LEGEND_EDGE):
            item(lx,gy+(456+27*i)*u,kind,label,shared_fill,22*u)
        title(lx,gy+594*u,"Non-I/O balls")
        for i,(kind,label) in enumerate([("POWER","Power"),("GND","GND"),("EXTR","EXTR")]):
            item(lx+i*98*u,gy+624*u,kind,label,p[kind],22*u,12*u,False)
        small(lx,gy+656*u,"EXTR: 10 kΩ to VSS")
    elif s.legend == "Below":
        lx,ly=gx,base_h-9*u
        title(lx,ly,"Edge I/O · bank colors")
        bw=grid/4
        for i,bank in enumerate(BANKS):
            bank_item(lx+(i%4)*bw,ly+(27+28*(i//4))*u,bank)
        small(lx,ly+79*u,"No function mark: edge only. * Banks 0/1, 7: optional external VCCIO.")
        title(lx,ly+102*u,"No edge connection · gray")
        for i,(kind,label) in enumerate(BOARD_LEGEND_NC):
            item(lx+(i%4)*bw,ly+(130+28*(i//4))*u,kind,label,s.board_gray,21*u,12*u)
        title(lx,ly+186*u,"Edge + onboard connection")
        sw=grid/3
        for i,(kind,label) in enumerate(BOARD_LEGEND_EDGE):
            item(lx+(i%3)*sw,ly+(214+28*(i//3))*u,kind,label,shared_fill,21*u,12*u)
        title(lx,ly+270*u,"Non-I/O balls")
        for i,(kind,label) in enumerate([("POWER","Power"),("GND","Ground (VSS)"),("EXTR","EXTR · 10 kΩ to VSS")]):
            item(lx+i*sw,ly+298*u,kind,label,p[kind],21*u,12*u,False)


def ball_fill(pin, settings):
    if settings.view == BOARD_VIEW and pin.ball in BOARD and BOARD[pin.ball].edge_pin is None:
        return settings.board_gray
    return settings.colors[pin.category]


def display_title(settings):
    if settings.view == BOARD_VIEW and settings.title == Settings().title:
        return "Tang Primer 20K · GW2A-18 PG256"
    return settings.title.strip()


def build_scene(settings):
    s = settings.validate()
    p = s.colors
    board_view = s.view == BOARD_VIEW
    c = s.cell_size
    u = c / 44
    pad, axis = 25*u, 29*u
    far = axis if s.show_far_axes else 0
    header = 58*u if s.show_title else 0
    gx, gy = pad+axis, pad+header+axis
    grid = 16*c
    gx_end, gy_end = gx+grid, gy+grid
    base_w, base_h = gx_end+far+pad, gy_end+far+pad
    gap, legend_w = 26*u, (314 if board_view else 226)*u
    extras = ["POWER", "GND", "EXTR"]
    if s.include_unused_nc or PIN_COUNTS["NC"]:
        extras.append("NC")
    if s.legend == "Right":
        width, height = base_w+gap+legend_w, base_h
    elif s.legend == "Below":
        width, height = base_w, base_h+(329 if board_view else 145)*u
    else:
        width, height = base_w, base_h
    if s.show_source:
        height += 23*u
    scene = Scene(width, height, gx, gy, c)
    scene.rect(0, 0, width, height, p["background"])
    if s.show_title:
        title = display_title(s)
        font = min(28*u, (width-2*pad)/(max(1,len(title))*.66))
        scene.text(pad, pad+15*u, title, p["text"], font, "bold", "start")
        subtitle = (f"{EDGE_COUNT} edge I/O · {SHARED_COUNT} shared · {BOARD_COUNTS['TERM']} optional terminations (NC)"
                    if board_view else "256-ball pin map")
        scene.text(pad, pad+40*u, subtitle, p["text"], 14*u,
                   anchor="start")
    # Column/row coordinate labels, arranged exactly as in the reference.
    for j, col in enumerate(COLS):
        x = gx+(j+.5)*c
        scene.text(x, gy-axis*.48, str(col), p["text"], 15*u, "bold")
        if s.show_far_axes:
            scene.text(x, gy_end+axis*.48, str(col), p["text"], 15*u, "bold")
    for i, row in enumerate(ROWS):
        y = gy+(i+.5)*c
        scene.text(gx-axis*.48, y, row, p["text"], 15*u, "bold")
        if s.show_far_axes:
            scene.text(gx_end+axis*.48, y, row, p["text"], 15*u, "bold")
    # A grid-color backing also defines the gaps, if any.
    scene.rect(gx, gy, grid, grid, p["grid"])
    for i, row in enumerate(ROWS):
        for j, col in enumerate(COLS):
            ball = f"{row}{col}"
            pin = PINS[ball]
            group = f"pin-{ball}"
            x, y = gx+j*c, gy+i*c
            g = s.cell_gap
            w = c-g
            fill = ball_fill(pin, s)
            stroke = p["grid"] if s.grid_width else "none"
            scene.rect(x+g/2, y+g/2, w, w, fill, stroke, s.grid_width,
                       min(s.corner_radius, w/2), group)
            if board_view and ball in BOARD:
                connection = BOARD[ball]
                if s.show_edge_numbers and connection.edge_pin is not None:
                    if connection.kind == "EDGE":
                        scene.text(x+c/2,y+c/2,str(connection.edge_pin),
                                   contrast_ink(fill),w*.33,"bold",group=group)
                    else:
                        board_marker(scene,x+c/2,y+c/2-w*.13,w*.78,connection.kind,fill,group)
                        scene.text(x+c/2,y+c/2+w*.27,str(connection.edge_pin),
                                   contrast_ink(fill),w*.24,"normal",group=group)
                else:
                    board_marker(scene,x+c/2,y+c/2,w,connection.kind,fill,group)
            elif pin.category in BANKS:
                label = {"None": "", "Bank number": pin.category,
                         "Ball": ball, "Pin name": pin.name}[s.bank_labels]
                if label:
                    ink = contrast_ink(fill)
                    if s.bank_labels == "Pin name" and "/" in label:
                        # Keep the physical I/O name on the first line and
                        # alternate functions on the second. The PG256 pin
                        # list includes a few names with two slashes; retain
                        # both functions without requiring a third line.
                        primary, *functions = label.split("/")
                        secondary = " · ".join(functions)
                        top_font = min(.33*w, 1.40*w/max(len(primary),1))
                        bottom_font = min(.29*w, 1.38*w/max(len(secondary),1))
                        # Independently size each line and center the block.
                        scene.text(x+c/2, y+c/2-.60*bottom_font, primary,
                                   ink, top_font, "normal", group=group)
                        scene.text(x+c/2, y+c/2+.60*top_font, secondary,
                                   ink, bottom_font, "normal", group=group)
                    else:
                        font = min(.36*w, 1.55*w/max(len(label),1))
                        scene.text(x+c/2, y+c/2, label, ink,
                                   font, "normal", group=group)
            else:
                marker(scene, x+c/2, y+c/2, w, pin.category, fill,
                       s.special_marks, group, pin.name.replace("[2]", ""))
    # Outline remains crisp with or without internal cell borders.
    scene.rect(gx, gy, grid, grid, "none", p["grid"], max(s.grid_width, .65*u))
    # Legend uses the exact same color and glyph logic as the actual balls.
    labels = {"POWER": "Power (VCC*)", "GND": "Ground (VSS)",
              "EXTR": "EXTR", "NC": "NC (unused)" if not PIN_COUNTS["NC"] else "NC"}

    def swatch(x, y, cat, name, size=27*u):
        scene.rect(x, y-size/2, size, size, p[cat], p["grid"],
                   min(s.grid_width, .65*u), min(s.corner_radius, size/4))
        if cat not in BANKS:
            # A legend for named rails keeps one representative rail (VCC).
            marker(scene, x+size/2, y, size, cat, p[cat], s.special_marks,
                   name={"POWER": "VCC", "GND": "VSS", "EXTR": "EXTR", "NC": "NC"}[cat])
        scene.text(x+size+11*u, y, name, p["text"], 15*u, anchor="start")

    if board_view and s.legend != "Hidden":
        board_legend(scene,s,gx,gy,grid,base_w,base_h,gap,pad,u)
    elif s.legend == "Right":
        lx = base_w+gap-pad
        scene.text(lx, gy+9*u, "I/O banks", p["text"], 19*u, "bold", "start")
        for idx, bank in enumerate(BANKS):
            swatch(lx, gy+(46+37*idx)*u, bank, "Bank "+bank)
        sy = gy+365*u
        scene.text(lx, sy, "Other pins", p["text"], 19*u, "bold", "start")
        for idx, cat in enumerate(extras):
            yy = sy+(36+45*idx)*u
            swatch(lx, yy, cat, labels[cat])
        scene.text(lx+38*u, sy+(36+45*2+22)*u, "10 kΩ to VSS", p["text"],
                   12*u, anchor="start")
        # For NC, leave room below the EXTR note (the next row begins 45u later).
    elif s.legend == "Below":
        lx, ly = gx, base_h-9*u
        scene.text(lx, ly, "I/O banks", p["text"], 16*u, "bold", "start")
        bw = grid/4
        for idx, bank in enumerate(BANKS):
            swatch(lx+(idx%4)*bw, ly+(31+31*(idx//4))*u,
                   bank, "Bank "+bank, 22*u)
        scene.text(lx, ly+97*u, "Other pins", p["text"], 16*u, "bold", "start")
        for idx, cat in enumerate(extras):
            swatch(lx+idx*bw, ly+126*u, cat, labels[cat], 22*u)
    if s.show_source:
        scene.text(pad, height-pad*.65, BOARD_SOURCE if board_view else SOURCE, p["text"], 12*u, anchor="start")
    return scene


def fnum(n):
    return f"{n:.3f}".rstrip("0").rstrip(".") or "0"


def svg_string(scene, settings):
    root = ET.Element("svg", {
        "xmlns": "http://www.w3.org/2000/svg",
        "width": fnum(scene.width), "height": fnum(scene.height),
        "viewBox": f"0 0 {fnum(scene.width)} {fnum(scene.height)}",
        "role": "img", "aria-labelledby": "map-title map-description",
        "font-family": "Arial, Helvetica, sans-serif"
    })
    ET.SubElement(root, "title", id="map-title").text = display_title(settings) or "GW2A-18 PG256"
    ET.SubElement(root, "desc", id="map-description").text = (
        "PG256 16 by 16 ball map; row and column order as supplied. " +
        SOURCE + ". 207 I/O, 24 power, 24 VSS, 1 EXTR. "
        "Each ball group carries its precise pin name and category.")
    board_view = settings.view == BOARD_VIEW
    if board_view:
        root.find("desc").text = (
            f"Tang Primer 20K SOM: {EDGE_COUNT} edge-routed I/O, "
            f"{SHARED_COUNT} shared with populated onboard circuitry, "
            f"{BOARD_COUNTS['TERM']} with optional termination footprints marked NC. "
            + BOARD_SOURCE + ". Bank colors signify edge-routed I/O; gray I/O is not at the edge. "
            + VOLTAGE_NOTE)
    groups = {}
    for shape in scene.shapes:
        a = shape.args
        parent = root
        if shape.group:
            if shape.group not in groups:
                ball = shape.group[4:]
                pin = PINS[ball]
                description = pin_description(pin, board_view)
                attrs = {
                    "id": shape.group, "data-ball": ball,
                    "data-pin-name": pin.name, "data-category": pin.category,
                    "aria-label": description
                }
                if board_view and ball in BOARD:
                    connection = BOARD[ball]
                    attrs.update({"data-board-net": readable_net(connection.net),
                                  "data-edge-pin": str(connection.edge_pin or ""),
                                  "data-edge-net": readable_net(connection.edge_net),
                                  "data-board-kind": connection.kind,
                                  "data-edge-status": connection.status,
                                  "data-vccio": BANK_VOLTAGES[int(pin.category)]})
                parent = ET.SubElement(root, "g", attrs)
                ET.SubElement(parent, "title").text = description
                groups[shape.group] = parent
            else:
                parent = groups[shape.group]
        if shape.kind == "rect":
            attrs = {k:fnum(a[k]) for k in ("x","y","width","height")}
            attrs.update(fill=a["fill"], stroke=a["stroke"],
                         **{"stroke-width": fnum(a["sw"])})
            if a["radius"]:
                attrs["rx"] = fnum(a["radius"])
            ET.SubElement(parent, "rect", attrs)
        elif shape.kind == "line":
            attrs = {
                "points": " ".join(f"{fnum(x)},{fnum(y)}" for x,y in a["points"]),
                "fill": "none", "stroke": a["stroke"], "stroke-width": fnum(a["sw"]),
                "stroke-linecap": "round", "stroke-linejoin": "round"
            }
            if a["dash"]:
                attrs["stroke-dasharray"] = " ".join(fnum(v) for v in a["dash"])
            ET.SubElement(parent, "polyline", attrs)
        elif shape.kind == "circle":
            ET.SubElement(parent, "circle", {"cx":fnum(a["x"]), "cy":fnum(a["y"]),
                          "r":fnum(a["radius"]), "fill":a["fill"]})
        elif shape.kind == "text":
            ET.SubElement(parent, "text", {
                "x":fnum(a["x"]), "y":fnum(a["y"]), "fill":a["fill"],
                "font-size":fnum(a["size"]), "font-weight":a["weight"],
                "text-anchor":a["anchor"], "dominant-baseline":"central"
            }).text = a["value"]
    ET.indent(root, space="  ")
    return '<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="unicode") + "\n"


def export_svg(path, settings):
    scene = build_scene(settings)
    Path(path).write_text(svg_string(scene, settings), encoding="utf-8")
    return scene


def ball_at(scene, x, y):
    j = int((x-scene.grid_x)//scene.cell)
    i = int((y-scene.grid_y)//scene.cell)
    return PINS[f"{ROWS[i]}{j+1}"] if 0 <= i < 16 and 0 <= j < 16 else None


def self_test():
    assert PIN_COUNTS == Counter({"0":29,"1":20,"2":20,"3":32,
                                  "4":36,"5":36,"6":18,"7":16,
                                  "POWER":24,"GND":24,"EXTR":1})
    assert PINS["L7"].category == "EXTR" and PINS["A1"].name == "VCC"
    assert PINS["H8"].name == "VSS" and PINS["D5"].name == "VCCIO6"
    assert BOARD_COUNTS == Counter({"EDGE":74,"TERM":20,"DDR":48,"NC":34,
                                   "SD":7,"LCD":6,"FLASH":4,"MODE":3,
                                   "JTAG":4,"UART":2,"RST":1,"CFG":3,"OSC":1})
    assert EDGE_COUNT == 104 and SHARED_COUNT == 10
    contact_sets=(set(EDGE_CONNECTIONS),set(EDGE_GROUND),set(EDGE_RAILS),set(EDGE_NC))
    assert set.union(*contact_sets)==set(range(1,205))
    assert sum(map(len,contact_sets))==204
    assert BOARD["T13"].edge_pin==1 and BOARD["M11"].edge_pin==11
    assert BOARD["D15"].kind=="SD" and BOARD["P12"].kind=="LCD"
    assert BOARD["F7"].net=="DDR3_A0" and BOARD["H11"].kind=="OSC"
    assert BOARD["C7"].edge_pin==157 and BOARD["T2"].edge_pin==163
    ns = {"s":"http://www.w3.org/2000/svg"}
    for theme in THEMES:
        for legend in LEGEND_CHOICES:
            for bank_mode in BANK_LABEL_CHOICES:
                for mark_mode in MARK_CHOICES:
                    settings = replace(theme_settings(theme), legend=legend,
                                       bank_labels=bank_mode, special_marks=mark_mode)
                    scene = build_scene(settings)
                    root = ET.fromstring(svg_string(scene, settings))
                    groups = root.findall("s:g", ns)
                    assert len(groups) == 256
                    for g in groups:
                        pin = PINS[g.attrib["data-ball"]]
                        assert g.attrib["data-pin-name"] == pin.name
                        rect = g.find("s:rect", ns)
                        assert rect.attrib["fill"] == settings.colors[pin.category]
                        if pin.category in BANKS and bank_mode == "None":
                            assert len(g) == 2  # title + plain filled rectangle
                        if pin.category in BANKS and bank_mode == "Pin name":
                            visible = [t.text for t in g.findall("s:text", ns)]
                            if "/" in pin.name:
                                first, *rest = pin.name.split("/")
                                assert visible == [first, " · ".join(rest)]
                            else:
                                assert visible == [pin.name]
                    for i,r in enumerate(ROWS):
                        for j,c in enumerate(COLS):
                            assert ball_at(scene, scene.grid_x+(j+.5)*scene.cell,
                                          scene.grid_y+(i+.5)*scene.cell).ball == f"{r}{c}"
        for legend in LEGEND_CHOICES:
            for numbered in (False,True):
                for mark_mode in MARK_CHOICES:
                    settings=replace(theme_settings(theme),view=BOARD_VIEW,legend=legend,
                                     bank_labels="Pin name",show_edge_numbers=numbered,
                                     special_marks=mark_mode)
                    scene=build_scene(settings)
                    root=ET.fromstring(svg_string(scene,settings))
                    groups=root.findall("s:g",ns)
                    assert len(groups)==256
                    for g in groups:
                        ball=g.attrib["data-ball"]
                        pin=PINS[ball]
                        rect=g.find("s:rect",ns)
                        assert rect.attrib["fill"]==ball_fill(pin,settings)
                        if ball not in BOARD: continue
                        b=BOARD[ball]
                        assert g.attrib["data-edge-pin"]==str(b.edge_pin or "")
                        assert g.attrib["data-board-kind"]==b.kind
                        assert g.attrib["data-board-net"]==readable_net(b.net)
                        visible=[t.text for t in g.findall("s:text",ns)]
                        assert pin.name not in visible  # package labels never leak into Tang view
                        if numbered and b.edge_pin:
                            assert str(b.edge_pin) in visible
                        elif b.kind == "EDGE":
                            assert len(g)==2  # plain colored square
                        if b.kind == "NC":
                            cross = g.findall("s:polyline",ns)
                            assert len(cross)==2
                            assert all(p.attrib.get("stroke-dasharray") for p in cross)
                        if b.kind == "TERM":
                            assert len(g.findall("s:circle",ns))==1
                            assert "R*" not in visible
    print("Self-test passed: 256 unique balls, 204 edge contacts, all themes, legends and label modes in both views.")


def launch_gui(initial):
    # Import Tk lazily, allowing headless export on systems without a GUI.
    import tkinter as tk
    from tkinter import ttk, filedialog, colorchooser, messagebox
    import tkinter.font as tkfont

    class Studio:
        def __init__(self, root):
            self.root = root
            self.settings = initial
            self.pending = None
            self.scene = None
            self.transform = (1, 0, 0)
            self._loading = False
            self.font_cache = {}
            root.title("GW2A-18 PG256 · Ball map studio")
            root.geometry("1240x860")
            root.minsize(860, 600)
            root.columnconfigure(1, weight=1)
            root.rowconfigure(1, weight=1)
            root.configure(background="#EDF0F3")
            style = ttk.Style(root)
            # Use a native-compatible theme, with simple typography.
            style.configure("Header.TLabel", font=("TkDefaultFont", 17, "bold"))
            style.configure("Section.TLabel", font=("TkDefaultFont", 11, "bold"))
            style.configure("Hint.TLabel", foreground="#536171")
            style.configure("Primary.TButton", padding=(12, 8))
            top = ttk.Frame(root, padding=(14,10))
            top.grid(row=0, column=0, columnspan=2, sticky="ew")
            top.columnconfigure(0, weight=1)
            ttk.Label(top, text="PG256 Ball Map Studio", style="Header.TLabel").grid(row=0,column=0,sticky="w")
            ttk.Button(top, text="Load preset…", command=self.load).grid(row=0,column=1,padx=4)
            ttk.Button(top, text="Save preset…", command=self.save).grid(row=0,column=2,padx=4)
            csv_button=ttk.Menubutton(top,text="Board CSV…")
            csv_menu=tk.Menu(csv_button,tearoff=False)
            csv_menu.add_command(label="FPGA ball table (256)",command=self.export_csv)
            csv_menu.add_command(label="SO-DIMM contact table (204)",command=self.export_edge_table)
            csv_button.configure(menu=csv_menu)
            csv_button.grid(row=0,column=3,padx=4)
            ttk.Button(top, text="Save SVG…", command=self.export, style="Primary.TButton").grid(row=0,column=4,padx=(8,0))
            self.vars={}
            self._make_vars()
            left = ttk.Frame(root, padding=(13,8,10,13), width=315)
            left.grid(row=1,column=0,sticky="nsw")
            left.columnconfigure(0,weight=1)
            ttk.Label(left,text="View",style="Section.TLabel").grid(row=0,column=0,sticky="w")
            ttk.Combobox(left,textvariable=self.vars["view"],values=VIEW_CHOICES,
                         state="readonly",width=25).grid(row=1,column=0,sticky="ew",pady=(6,12))
            ttk.Label(left,text="Color theme",style="Section.TLabel").grid(row=2,column=0,sticky="w")
            self.theme_var = tk.StringVar(value=initial.theme)
            combo=ttk.Combobox(left,textvariable=self.theme_var,values=tuple(THEMES),state="readonly",width=25)
            combo.grid(row=3,column=0,sticky="ew",pady=(7,4))
            combo.bind("<<ComboboxSelected>>", self.choose_theme)
            self.theme_status = ttk.Label(left, text="", style="Hint.TLabel", wraplength=275)
            self.theme_status.grid(row=4,column=0,sticky="w",pady=(0,6))
            notebook=ttk.Notebook(left)
            notebook.grid(row=5,column=0,sticky="nsew",pady=(4,0))
            left.rowconfigure(5,weight=1)
            palette=ttk.Frame(notebook,padding=10)
            options=ttk.Frame(notebook,padding=10)
            notebook.add(palette,text="Colors")
            notebook.add(options,text="Layout")
            ttk.Label(palette,text="Click a swatch to edit its color.",style="Hint.TLabel",wraplength=250).grid(row=0,column=0,columnspan=3,sticky="w",pady=(0,11))
            self.swatches={}
            for idx,key in enumerate(PALETTE_KEYS+("board_gray",)):
                b=tk.Label(palette,width=10,height=2,relief="flat",bd=0,cursor="hand2",takefocus=True,
                           font=("TkDefaultFont",9,"bold"),highlightthickness=1,highlightbackground="#AEB7C1")
                b.grid(row=1+idx//3,column=idx%3,padx=3,pady=4,sticky="ew")
                b.bind("<Button-1>",lambda e,k=key:self.pick(k))
                b.bind("<Return>",lambda e,k=key:self.pick(k))
                b.bind("<space>",lambda e,k=key:self.pick(k))
                self.swatches[key]=b
            for i in range(3): palette.columnconfigure(i,weight=1)
            ttk.Label(palette,text="No edge: Tang Primer unavailable I/O",style="Hint.TLabel",
                      wraplength=150).grid(row=6,column=1,columnspan=2,sticky="w",padx=4)
            ttk.Button(palette,text="Reset theme colors",command=self.reset_palette).grid(row=7,column=0,columnspan=3,sticky="ew",pady=(11,3))
            ttk.Label(palette,text="Marks use automatic contrasting ink.",style="Hint.TLabel",wraplength=250).grid(row=8,column=0,columnspan=3,sticky="w",pady=(8,0))
            options.columnconfigure(1,weight=1)
            row=0
            def check(label,attr):
                nonlocal row
                widget=ttk.Checkbutton(options,text=label,variable=self.vars[attr])
                widget.grid(row=row,column=0,columnspan=2,sticky="w",pady=2)
                row+=1
                return widget
            def choose(label,attr,choices):
                nonlocal row
                ttk.Label(options,text=label).grid(row=row,column=0,sticky="w",pady=5)
                widget=ttk.Combobox(options,textvariable=self.vars[attr],values=choices,state="readonly",width=12)
                widget.grid(row=row,column=1,sticky="ew",pady=5)
                row+=1
                return widget
            def slider(label,attr,low,high,increment):
                nonlocal row
                ttk.Label(options,text=label).grid(row=row,column=0,sticky="w")
                # Read-only spinboxes preserve valid numeric values and allow fine adjustment.
                ttk.Spinbox(options,from_=low,to=high,increment=increment,textvariable=self.vars[attr],
                            width=8,state="readonly").grid(row=row,column=1,sticky="ew",pady=3)
                row+=1

            check("Show title", "show_title")
            ttk.Entry(options,textvariable=self.vars["title"],width=27).grid(row=row,column=0,columnspan=2,sticky="ew",pady=(0,6))
            row+=1
            choose("Legend","legend",LEGEND_CHOICES)
            self.bank_label_widget=choose("I/O labels","bank_labels",BANK_LABEL_CHOICES)
            choose("Other marks","special_marks",MARK_CHOICES)
            self.edge_number_widget=check("Show SO-DIMM contact numbers","show_edge_numbers")
            check("Label all four sides","show_far_axes")
            check("Show source","show_source")
            self.nc_widget=check("Include unused NC key","include_unused_nc")
            ttk.Separator(options).grid(row=row,column=0,columnspan=2,sticky="ew",pady=8)
            row+=1
            slider("Cell size (px)","cell_size",24,96,4)
            slider("Cell gap (px)","cell_gap",0,8,.5)
            slider("Grid width (px)","grid_width",0,3,.1)
            slider("Corner radius (px)","corner_radius",0,8,.5)
            ttk.Button(options,text="Reset layout",command=self.reset_layout).grid(row=row,column=0,columnspan=2,sticky="ew",pady=(12,2))
            for v in self.vars.values(): v.trace_add("write",self.on_setting)
            self.update_swatches()
            self.update_view_controls()

            right=ttk.Frame(root,padding=(4,8,13,13))
            right.grid(row=1,column=1,sticky="nsew")
            right.columnconfigure(0,weight=1)
            right.rowconfigure(1,weight=1)
            toolbar=ttk.Frame(right)
            toolbar.grid(row=0,column=0,sticky="ew",pady=(0,7))
            toolbar.columnconfigure(0,weight=1)
            self.size_label=ttk.Label(toolbar,text="",style="Hint.TLabel")
            self.size_label.grid(row=0,column=0,sticky="w")
            ttk.Label(toolbar,text="Zoom").grid(row=0,column=1,padx=(0,6))
            self.zoom=tk.StringVar(value="Fit")
            zz=ttk.Combobox(toolbar,textvariable=self.zoom,values=("Fit","50%","75%","100%","125%","150%","200%"),width=7,state="readonly")
            zz.grid(row=0,column=2,sticky="e")
            zz.bind("<<ComboboxSelected>>",lambda e:self.schedule())
            viewport=ttk.Frame(right)
            viewport.grid(row=1,column=0,sticky="nsew")
            viewport.columnconfigure(0,weight=1); viewport.rowconfigure(0,weight=1)
            self.canvas=tk.Canvas(viewport,background="#DCE1E7",highlightthickness=0)
            self.canvas.grid(row=0,column=0,sticky="nsew")
            v=ttk.Scrollbar(viewport,orient="vertical",command=self.canvas.yview)
            h=ttk.Scrollbar(viewport,orient="horizontal",command=self.canvas.xview)
            self.canvas.configure(xscrollcommand=h.set,yscrollcommand=v.set)
            v.grid(row=0,column=1,sticky="ns"); h.grid(row=1,column=0,sticky="ew")
            self.canvas.bind("<Configure>", lambda e:self.schedule())
            self.canvas.bind("<Motion>",self.inspect)
            self.canvas.bind("<Leave>",lambda e:self.clear_inspector())
            self.canvas.bind("<MouseWheel>",lambda e:self.canvas.yview_scroll(-1 if e.delta>0 else 1,"units"))
            self.canvas.bind("<Shift-MouseWheel>",lambda e:self.canvas.xview_scroll(-1 if e.delta>0 else 1,"units"))
            self.canvas.bind("<Button-4>",lambda e:self.canvas.yview_scroll(-1,"units"))
            self.canvas.bind("<Button-5>",lambda e:self.canvas.yview_scroll(1,"units"))
            self.canvas.bind("<ButtonPress-2>",lambda e:self.canvas.scan_mark(e.x,e.y))
            self.canvas.bind("<B2-Motion>",lambda e:self.canvas.scan_dragto(e.x,e.y,gain=1))
            self.inspector=ttk.Label(right,text="Hover over a ball to inspect its pin assignment.",style="Hint.TLabel",wraplength=760,justify="left")
            self.inspector.grid(row=2,column=0,sticky="ew",pady=(9,0))
            right.bind("<Configure>",lambda e:self.inspector.configure(wraplength=max(250,e.width-25)))
            root.bind("<Control-s>",lambda e:self.export())
            if sys.platform == "darwin":
                root.bind("<Command-s>",lambda e:self.export())
            self.schedule()

        def _make_vars(self):
            for key,value in asdict(self.settings).items():
                if key in ("colors","theme"): continue
                cls = (tk.BooleanVar if type(value) is bool else tk.StringVar
                       if type(value) is str else tk.IntVar if key == "cell_size"
                       else tk.DoubleVar)
                self.vars[key]=cls(value=value)

        def update_swatches(self):
            p=self.settings.colors
            for k,b in self.swatches.items():
                color=self.settings.board_gray if k=="board_gray" else p[k]
                label="No edge" if k=="board_gray" else COLOR_LABELS[k]
                b.configure(bg=color,fg=contrast_ink(color),text=label+"\n"+color.upper())
            custom=p != THEMES[self.settings.theme]
            self.theme_status.configure(text="Custom colors · "+self.settings.theme if custom else "Preset colors")

        def update_view_controls(self):
            board=self.settings.view==BOARD_VIEW
            self.bank_label_widget.configure(state="disabled" if board else "readonly")
            self.edge_number_widget.configure(state="normal" if board else "disabled")
            self.nc_widget.configure(state="disabled" if board else "normal")

        def choose_theme(self,event=None):
            self.settings.theme=self.theme_var.get()
            self.reset_palette()

        def reset_palette(self):
            self.settings.colors=dict(THEMES[self.settings.theme])
            self._loading=True
            self.settings.board_gray=BOARD_GRAY
            self.vars["board_gray"].set(BOARD_GRAY)
            self._loading=False
            self.update_swatches()
            self.schedule()

        def pick(self,key):
            color=self.settings.board_gray if key=="board_gray" else self.settings.colors[key]
            label="No edge" if key=="board_gray" else COLOR_LABELS[key]
            _,hex_color=colorchooser.askcolor(color=color,
                                               title=f"Choose {label} color",parent=self.root)
            if hex_color:
                if key=="board_gray":
                    self.vars["board_gray"].set(hex_color.upper())
                else:
                    self.settings.colors[key]=hex_color.upper()
                self.update_swatches()
                self.schedule()

        def on_setting(self,*args):
            if self._loading: return
            try:
                data = {key:v.get() for key,v in self.vars.items()}
                data["title"]=data["title"][:100]
                candidate=replace(self.settings,**data).validate()
            except (ValueError,tk.TclError):
                return
            self.settings=candidate
            self.update_view_controls()
            self.schedule()

        def reset_layout(self):
            default=Settings()
            self._loading=True
            for key,v in self.vars.items():
                if key in ("view","board_gray"):
                    continue
                v.set(getattr(default,key))
            self._loading=False
            self.on_setting()

        def schedule(self):
            if self.pending is not None:
                self.root.after_cancel(self.pending)
            self.pending=self.root.after(45,self.redraw)

        def _font(self,size,weight):
            key=(max(1,round(size)),weight)
            if key not in self.font_cache:
                self.font_cache[key]=tkfont.Font(root=self.root,family="Arial",size=-key[0],weight=weight)
            return self.font_cache[key]

        def redraw(self):
            self.pending=None
            scene=build_scene(self.settings)
            self.scene=scene
            canvas=self.canvas
            cw,ch=max(1,canvas.winfo_width()),max(1,canvas.winfo_height())
            scale=min((cw-24)/scene.width,(ch-24)/scene.height) if self.zoom.get()=="Fit" else float(self.zoom.get().rstrip("%"))/100
            scale=max(.05,scale)
            pw,ph=scene.width*scale,scene.height*scale
            ox,oy=max(12,(cw-pw)/2),max(12,(ch-ph)/2)
            self.transform=(scale,ox,oy)
            canvas.delete("all")
            canvas.configure(scrollregion=(0,0,max(cw,pw+24),max(ch,ph+24)))
            if self.zoom.get()=="Fit": canvas.xview_moveto(0); canvas.yview_moveto(0)
            def point(x,y): return ox+x*scale,oy+y*scale
            canvas.create_rectangle(ox+3,oy+4,ox+pw+3,oy+ph+4,fill="#BBC3CE",outline="")
            for shape in scene.shapes:
                a=shape.args
                if shape.kind=="rect":
                    x1,y1=point(a["x"],a["y"])
                    x2,y2=point(a["x"]+a["width"],a["y"]+a["height"])
                    fill="" if a["fill"]=="none" else a["fill"]
                    stroke="" if a["stroke"]=="none" or not a["sw"] else a["stroke"]
                    r=a["radius"]*scale
                    width=a["sw"]*scale
                    if r>.5:
                        # Smooth polygon with repeated corners approximates SVG rx.
                        pts=[x1+r,y1,x2-r,y1,x2,y1,x2,y1+r,x2,y2-r,x2,y2,
                             x2-r,y2,x1+r,y2,x1,y2,x1,y2-r,x1,y1+r,x1,y1]
                        canvas.create_polygon(*pts,smooth=True,splinesteps=16,fill=fill,outline=stroke,width=width)
                    else:
                        canvas.create_rectangle(x1,y1,x2,y2,fill=fill,outline=stroke,width=width)
                elif shape.kind=="line":
                    pts=[v for p in a["points"] for v in point(*p)]
                    dash=tuple(max(1,round(v*scale)) for v in a["dash"]) if a["dash"] else ()
                    canvas.create_line(*pts,fill=a["stroke"],width=max(.5,a["sw"]*scale),capstyle="round",joinstyle="round",dash=dash)
                elif shape.kind=="circle":
                    r=a["radius"]
                    x1,y1=point(a["x"]-r,a["y"]-r)
                    x2,y2=point(a["x"]+r,a["y"]+r)
                    canvas.create_oval(x1,y1,x2,y2,fill=a["fill"],outline="")
                elif shape.kind=="text":
                    x,y=point(a["x"],a["y"])
                    canvas.create_text(x,y,text=a["value"],fill=a["fill"],
                                       font=self._font(a["size"]*scale,a["weight"]),
                                       anchor="w" if a["anchor"]=="start" else "center")
            summary=f"{EDGE_COUNT} edge I/O" if self.settings.view==BOARD_VIEW else "256 balls"
            self.size_label.configure(text=f"SVG: {scene.width:.0f} × {scene.height:.0f} px   ·   {summary}   ·   {scale:.0%} preview")

        def inspect(self,event):
            if not self.scene: return
            scale,ox,oy=self.transform
            x=(self.canvas.canvasx(event.x)-ox)/scale
            y=(self.canvas.canvasy(event.y)-oy)/scale
            pin=ball_at(self.scene,x,y)
            if pin:
                self.inspector.configure(text=pin_description(pin,self.settings.view==BOARD_VIEW))
            else: self.clear_inspector()

        def clear_inspector(self):
            self.inspector.configure(text="Hover over a ball to inspect its pin assignment.")

        def export(self):
            filename="Tang_Primer_20K_Pinmap.svg" if self.settings.view==BOARD_VIEW else "GW2A-18_PG256.svg"
            path=filedialog.asksaveasfilename(parent=self.root,title="Save SVG illustration",
                        defaultextension=".svg",initialfile=filename,filetypes=[("SVG vector image","*.svg")])
            if not path: return
            try:
                export_svg(path,self.settings)
                messagebox.showinfo("SVG saved",f"Saved the current illustration to:\n{path}",parent=self.root)
            except (OSError,ValueError) as exc: messagebox.showerror("Export failed",str(exc),parent=self.root)

        def export_csv(self):
            path=filedialog.asksaveasfilename(parent=self.root,title="Save Tang Primer ball-to-edge table",
                        defaultextension=".csv",initialfile="Tang_Primer_20K_Pinmap.csv",
                        filetypes=[("CSV table","*.csv")])
            if not path: return
            try:
                export_board_csv(path)
                messagebox.showinfo("CSV saved",f"Saved the 256-ball mapping to:\n{path}",parent=self.root)
            except OSError as exc:
                messagebox.showerror("CSV export failed",str(exc),parent=self.root)

        def export_edge_table(self):
            path=filedialog.asksaveasfilename(parent=self.root,title="Save 204-contact SO-DIMM table",
                        defaultextension=".csv",initialfile="Tang_Primer_20K_Edge_Contacts.csv",
                        filetypes=[("CSV table","*.csv")])
            if not path: return
            try:
                export_edge_csv(path)
                messagebox.showinfo("CSV saved",f"Saved the 204-contact mapping to:\n{path}",parent=self.root)
            except (OSError,ValueError) as exc:
                messagebox.showerror("CSV export failed",str(exc),parent=self.root)

        def save(self):
            path=filedialog.asksaveasfilename(parent=self.root,title="Save theme and layout preset",
                     defaultextension=".json",initialfile="PG256-preset.json",filetypes=[("JSON preset","*.json")])
            if not path: return
            try: save_preset(path,self.settings)
            except (OSError,ValueError) as exc: messagebox.showerror("Preset not saved",str(exc),parent=self.root)

        def load(self):
            path=filedialog.askopenfilename(parent=self.root,title="Load theme and layout preset",filetypes=[("JSON preset","*.json"),("All files","*")])
            if not path: return
            try: new=read_preset(path)
            except (OSError,TypeError,ValueError) as exc:
                messagebox.showerror("Preset not loaded",str(exc),parent=self.root)
                return
            self.settings=new
            self._loading=True
            self.theme_var.set(new.theme)
            for key,var in self.vars.items(): var.set(getattr(new,key))
            self._loading=False
            self.update_swatches(); self.update_view_controls(); self.schedule()

    root=tk.Tk()
    Studio(root)
    root.mainloop()


def main():
    parser=argparse.ArgumentParser(description=__doc__,formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--theme",choices=tuple(THEMES),help="Initial theme (overrides preset theme colors)")
    parser.add_argument("--preset",type=Path,help="Load a previously saved JSON preset")
    parser.add_argument("--view",choices=("package","tang"),help="Initial map view")
    parser.add_argument("--edge-numbers",action="store_true",help="Show SO-DIMM contact numbers in Tang view")
    parser.add_argument("--export-board-csv",type=Path,help="Export full Tang Primer ball mapping as CSV")
    parser.add_argument("--export-edge-csv",type=Path,help="Export all 204 SO-DIMM contacts as CSV")
    parser.add_argument("--export",type=Path,help="Export SVG directly without launching GUI")
    parser.add_argument("--list-themes",action="store_true",help="List the built-in theme names")
    parser.add_argument("--self-test",action="store_true",help="Validate embedded pin mapping and all render modes")
    args=parser.parse_args()
    if args.list_themes:
        print("\n".join(THEMES)); return 0
    if args.self_test:
        self_test(); return 0
    try:
        settings=read_preset(args.preset) if args.preset else theme_settings()
        if args.theme:
            settings=replace(settings,theme=args.theme,colors=dict(THEMES[args.theme]))
        if args.view:
            settings=replace(settings,view=BOARD_VIEW if args.view=="tang" else PACKAGE_VIEW)
        if args.edge_numbers:
            settings=replace(settings,show_edge_numbers=True)
        if args.export_board_csv:
            export_board_csv(args.export_board_csv)
            print(f"Saved {args.export_board_csv} ({len(PINS)} balls)")
        if args.export_edge_csv:
            export_edge_csv(args.export_edge_csv)
            print(f"Saved {args.export_edge_csv} (204 contacts)")
        if (args.export_board_csv or args.export_edge_csv) and not args.export:
            return 0
        if args.export:
            scene=export_svg(args.export,settings)
            print(f"Saved {args.export} ({scene.width:.0f} × {scene.height:.0f})")
        else:
            launch_gui(settings)
    except (OSError,TypeError,ValueError,ImportError) as exc:
        print(f"Error: {exc}",file=sys.stderr)
        return 1
    except Exception as exc:
        # Give a focused hint when Tk is unavailable or no display is configured.
        if exc.__class__.__name__ == "TclError":
            print(f"GUI could not start: {exc}. Install Tkinter and run on a desktop, "
                  "or use --export to generate SVG without a display.",file=sys.stderr)
            return 1
        raise
    return 0


if __name__ == "__main__":
    sys.exit(main())
