#!/usr/bin/env python3
"""
PUA ↔ HTML ENTITY PRETVORNIK
=================================================

Ta skripta omogoča:

1) ENCODE
   Pretvori samo znake iz Private Use Area (PUA)
   v HTML hex entity obliko (npr. &#xE000;)

2) DECODE
   Pretvori HTML numeric entity nazaj v Unicode znak

-------------------------------------------------
PRIMERI UPORABE (CLI način)
-------------------------------------------------

# Encode PUA znake
python3 pua_converter.py --encode "Tâ dvâ gradộva stojíta na brgu."

# Decode vse HTML entity
python3 pua_converter.py --decode "Tâ dvâ gradộva stojíta na br&#xE407;gu."

# Decode samo PUA entity (ostale pusti)
python3 pua_converter.py --decode --pua-only "Tâ dvâ gradộva stojíta na br&#xE407;gu."

# Uporaba z datoteko (pipe)
cat input.html | python3 pua_converter.py --encode
python3 pua_converter.py --decode < input.html

-------------------------------------------------
INTERAKTIVNI NAČIN
-------------------------------------------------

Če skripto zaženeš brez argumentov:

python3 pua_converter.py

bo prešla v interaktivni način.

-------------------------------------------------
UPORABNO ZA:
- ZRCola / custom font pipeline
- HTML generiranje
- JSON export/import
=================================================
"""

import argparse
import re
import sys


# -------------------------------------------------
# Funkcija preveri, ali znak spada v PUA območje
# Unicode Private Use Area:
#   U+E000–U+F8FF
#   U+F0000–U+FFFFD
#   U+100000–U+10FFFD
# -------------------------------------------------
def is_pua(codepoint):
    return (
        0xE000 <= codepoint <= 0xF8FF
        or 0xF0000 <= codepoint <= 0xFFFFD
        or 0x100000 <= codepoint <= 0x10FFFD
    )


# -------------------------------------------------
# ENCODE: PUA znak → HTML hex entity
# Pretvori samo znake v Private Use Area.
# Ostale znake pusti nespremenjene.
#
# Primer:
#   "Test " → "Test &#xE00F;"
# -------------------------------------------------
def encode_pua(text):
    result = ""
    for char in text:
        cp = ord(char)
        if is_pua(cp):
            result += f"&#x{cp:X};"
        else:
            result += char
    return result


# -------------------------------------------------
# DECODE: HTML numeric entity → Unicode znak
#
# Podpira:
#   &#269;
#   &#x010D;
#
# Če je vklopljen --pua-only,
# pretvori samo entitete, ki so dejansko v PUA.
# -------------------------------------------------
def decode_entities(text, pua_only=False):

    pattern = r"&#(x?[0-9A-Fa-f]+);"

    def replace(match):
        value = match.group(1)

        if value.lower().startswith("x"):
            cp = int(value[1:], 16)
        else:
            cp = int(value, 10)

        if pua_only and not is_pua(cp):
            return match.group(0)

        return chr(cp)

    return re.sub(pattern, replace, text)


# -------------------------------------------------
# INTERAKTIVNI NAČIN
# Omogoča več zaporednih pretvorb.
# Izhod z ukazom: exit
# -------------------------------------------------
def interactive_mode():
    print("PUA ↔ HTML entity pretvornik (interaktivno)")
    print("Vpiši 'exit' za izhod.\n")

    # Izbira načina samo enkrat na začetku
    while True:
        mode = input("Izberi način (encode/decode): ").strip().lower()

        if mode == "exit":
            return

        if mode in ["encode", "decode"]:
            break

        print("Neveljavna izbira. Poskusi znova.\n")

    print(f"\nIzbran način: {mode}")
    print("Sedaj lahko vnašaš besedilo. Za izhod vpiši 'exit'.\n")

    # Zanka za več zaporednih pretvorb
    while True:
        text = input("Vnesi besedilo: ")

        if text.lower() == "exit":
            break

        if mode == "encode":
            result = encode_pua(text)
        else:
            result = decode_entities(text)

        print("\nRezultat:")
        print(result)
        print("-" * 40)


# -------------------------------------------------
# GLAVNI DEL (CLI logika)
# -------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="PUA ↔ HTML entity pretvornik")

    parser.add_argument("text", nargs="?")
    parser.add_argument("--encode", action="store_true")
    parser.add_argument("--decode", action="store_true")
    parser.add_argument("--pua-only", action="store_true")

    args = parser.parse_args()

    # Če ni podanih argumentov → interaktivni način
    if not args.encode and not args.decode:
        interactive_mode()
        return

    # Preberi tekst (argument ali stdin)
    if args.text:
        text = args.text
    else:
        text = sys.stdin.read()

    # Izvedi operacijo
    if args.encode:
        result = encode_pua(text)
    else:
        result = decode_entities(text, pua_only=args.pua_only)

    print(result)


if __name__ == "__main__":
    main()
