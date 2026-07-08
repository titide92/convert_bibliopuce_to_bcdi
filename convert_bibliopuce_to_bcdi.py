#!/usr/bin/env python3
"""Convertit un export CSV Bibliopuce vers un format texte BCDI."""

from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET


INTITULE_LIBRE = "                             Intitulé libre "


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


# Note: The csv format extract by bibliopuce doesn't manage the case where "Résumé" contains a ";" (the column separator in the csv file). So we need to use the excel format instead of the csv format.
def read_excel_rows(path: Path) -> list[dict[str, str]]:
    if path.suffix.lower() == ".csv":
        raise ValueError("Ce script attend maintenant un fichier Excel .xlsx.")
    
    if not path.exists():
        raise FileNotFoundError(f"Fichier introuvable : {path}")
    ns = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    with zipfile.ZipFile(path) as archive:
        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))

        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
        sheet = workbook_root.find("main:sheets/main:sheet", ns)
        if sheet is None:
            raise ValueError("Aucune feuille n'a été trouvée dans le classeur Excel.")

        rel_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if not rel_id:
            raise ValueError("Impossible d'identifier la feuille de calcul.")

        target = rel_map.get(rel_id, "")
        if not target:
            raise ValueError("Relation de feuille introuvable dans le classeur Excel.")

        sheet_path = target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
        sheet_root = ET.fromstring(archive.read(sheet_path))

        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            shared_root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in shared_root.findall("main:si", ns):
                parts = [text.text or "" for text in item.findall(".//main:t", ns)]
                shared_strings.append("".join(parts))

        sheet_data = sheet_root.find("main:sheetData", ns)
        rows_data: list[list[str]] = []
        if sheet_data is not None:
            for row in sheet_data.findall("main:row", ns):
                values: list[str] = []
                for cell in row.findall("main:c", ns):
                    cell_type = cell.attrib.get("t")
                    value = ""
                    if cell_type == "s":
                        index_text = cell.findtext("main:v", default="", namespaces=ns)
                        try:
                            index = int(index_text)
                        except ValueError:
                            index = -1
                        if 0 <= index < len(shared_strings):
                            value = shared_strings[index]
                    elif cell_type == "inlineStr":
                        value = "".join(text.text or "" for text in cell.findall(".//main:t", ns))
                    else:
                        value = cell.findtext("main:v", default="", namespaces=ns)
                    values.append(normalize_text(value))
                rows_data.append(values)
    if not rows_data:
        return []
    headers = [normalize_text(value) for value in rows_data[0]]
    return [{headers[index]: normalize_text(value) for index, value in enumerate(row) if index < len(headers)} for row in rows_data[1:]]


# Doesn't work with the excel file exported by bibliopuce (format libreoffice) :
def read_excel_rows_openpyxl(path: Path) -> list[dict[str, str]]:
    try:
        import pandas as pd
    except ImportError:  # pragma: no cover
        pd = None

    try:
        import openpyxl  # type: ignore
    except ImportError:  # pragma: no cover
        openpyxl = None
    
    if path.suffix.lower() == ".csv":
        raise ValueError("Ce script attend maintenant un fichier Excel .xlsx.")

    if pd is not None:
        dataframe = pd.read_excel(path)
        return [{key: normalize_text(value) for key, value in row.items()} for row in dataframe.to_dict(orient="records")]

    if openpyxl is not None:
        workbook = openpyxl.load_workbook(path, data_only=True)
        sheet = workbook.active
        headers = [normalize_text(cell.value) for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
        rows: list[dict[str, str]] = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            rows.append({headers[index]: normalize_text(value) for index, value in enumerate(row) if index < len(headers)})
        return rows

    raise ImportError("Pandas ou openpyxl est requis pour lire le fichier Excel.")


def split_title_from_marker(text: str) -> tuple[str, str] :
    hyphen_positions = [index for index, char in enumerate(text) if char == "-"]
    if not hyphen_positions:
        return "", text
    if re.search(r"-(\d+)$", text) :
        if len(hyphen_positions) >= 2:
            marker_index = hyphen_positions[-2]
            return text[:marker_index].strip(), text[marker_index + 1 :].strip()
    marker_index = hyphen_positions[-1]
    return text[:marker_index].strip(), text[marker_index + 1 :].strip()


# remplacer une liste de chaines par une autre dans un texte
def replace_strings(text: str, replacements: dict[str, str]) -> str:
    pattern = re.compile("|".join(re.escape(key) for key in replacements.keys()))
    return pattern.sub(lambda match: replacements[match.group(0)], text)

list_to_replace_livre_perdu = {"knight-Tome":  "<knight Tome>",
                    "-CD-ROM": "< CD ROM>",
                    "lire-Aout 2006": "<lire Aout 2006>",
                    "outre-espace": "<outre espace>",
                    "sous-marin": "<sous marin>",
                    "lire-Aout": "<lire Aout>",
                    "chat-lune": "<chat lune>",
                    "nana-Méga-farces et mini-gaffes": "<nana Méga farces et mini gaffes>",
                    "Adèle-Choubidoulove": "<Adèle Choubidoulove>",
                    "Ariol-Tome 4-": "<Ariol Tome 4 >",
                    "Ariol 8-": "<Ariol 8 >",
                    "Beyblade 3-Le": "<Beyblade 3 Le>",
                    "114-Embarque": "<114 Embarque>",
                    "Fury Roman 4-": "<Fury Roman 4 >",
                    " (+don) ": " (+don) -",
                    "Mobiclic 136-": "<Mobiclic 136 >",
                    "Mobiclic 114-": "<Mobiclic 114 >",
                    "_Wakfu Tome 3": "-Wakfu Tome 3",
                    "Wakou-Hors série-": "<Wakou Hors série >" }

def extract_titre(row: dict[str, str]) -> tuple[str, str, str]:
    title = get_col(row, "Titre")
    subtitle = get_col(row, "SousTitre")
    if "%80" in title:
        title = title.replace("%80", "Beyblade Burst Tome 4 - Valtryek contre Doomscizor")
    if title.startswith("0-"):
        status = "Perdu"
        trimmed = title[2:].strip()
        trimmed = replace_strings(trimmed, list_to_replace_livre_perdu)
        perdu_txt, title_extrait = split_title_from_marker(trimmed)
        # inverser clés et valeurs de list_to_replace_livre_perdu pour faire le remplacement inverse :
        list_to_replace_livre_perdu_inverse = {v: k for k, v in list_to_replace_livre_perdu.items()}
        title_extrait = replace_strings(title_extrait, list_to_replace_livre_perdu_inverse)
    else:
        status = "En-service"
        title_extrait = title
        perdu_txt = ""
    if title_extrait:
        if subtitle:
            title_extrait = f"{title_extrait}---{subtitle}"
    elif subtitle:
        title_extrait = subtitle
    return title_extrait, status, perdu_txt or ""


def extract_nature(row: dict[str, str]) -> str:
    cote = get_col(row, "Cote")
    if len(cote) >= 3 and cote[0:3] != "800":
        return "Documentaire"
    return "Fiction"


def extract_genre(row: dict[str, str]) -> str:
    cote = get_col(row, "Cote")
    support = get_col(row, "Support").lower()
    genre = get_col(row, "Genre").lower()
    if "périodique" in support:
        return "Fiction, Périodique"
    if len(cote) >= 3 and cote[0:3] != "800":
        return "Documentaire"
    if "bandes dessinées" in genre:
        return "Fiction, BD"
    if "contes" in genre:
        return "Fiction, Conte"
    if "théâtre" in genre:
        return "Fiction, Théâtre"
    if "poèmes" in genre:
        return "Fiction, Poésie"
    if "album" in genre:
        return "Fiction, Album"
    if "romans" in genre:
        return "Fiction, Roman"
    return "Fiction"


def extract_cote(row: dict[str, str]) -> str:
    cote = get_col(row, "Cote")
    #mots_clefs = get_col(row, "Mots-clefs").lower()
    rubrique = get_col(row, "Rubrique").lower()
    support = get_col(row, "Support").lower()
    genre = get_col(row, "Genre").lower()
    if "périodique" in support:
        return "presse"  # Périodique
    if len(cote) >= 5 and cote[0:3] != "800":
        return f"{cote[0:5]}"
    if len(cote) >= 3 and cote[0:3] != "800":
        return f"{cote[0:3]}.0"
    if "bandes dessinées" in genre:
        return "800-BD"
    if "contes" in genre:
        return "800-C"
    if "théâtre" in genre:
        return "800-T"
    if "poèmes" in genre:
        return "800-P"
    if "album" in genre:
        return "800-A"
    if "romans" in genre:
        return "800-R"
    if "lire des histoires" in rubrique:
        return "800-R"
    return "-"


def extract_support(row: dict[str, str]) -> str:
    support = get_col(row, "Support").lower()
    collection = get_col(row, "Collection").lower()
    if support == "cd-rom" :
        return "Multisupport"
    if support == "livre cd-rom" :
        return "Multisupport"
    if collection == "toboclic" or collection == "mobiclic":
        return "Multisupport"
    if "périodique" in support:
        return "Périodique"
    # Audio / Jeu / Livre / Multisupport / Périodique / Vidéo / Web / Autre
    return "Livre"


def extract_descripteurs(row):
    descripteurs = []
    rubrique = get_col(row, "Rubrique")
    mots_clefs = get_col(row, "Mots-clefs")
    if rubrique and rubrique.lower() != "lire des histoires":
        if rubrique.lower() not in mots_clefs.lower():
            descripteurs.append(rubrique)
    if mots_clefs :
        if mots_clefs.lower() == rubrique.lower() or mots_clefs.lower() not in rubrique.lower():
            descripteurs.append(mots_clefs)
    result = ", ".join(descripteurs)
    result = normalize_text(result)
    result = re.sub(" - ", ", ", result)
    result = re.sub(" : ", ", ", result)
    return result


def extract_divers(row, perdu_txt, collection) -> str:
    di_parts: list[str] = []
    if perdu_txt:
        di_parts.append(f"Perdu:{perdu_txt.strip('- ')}")
    if collection:
        di_parts.append(f"Collection:{collection}")
    support = get_col(row, "Support").lower()
    if support == "cd-rom" :
        di_parts.append("(CD-ROM)")
    if support == "livre cd-rom" :
        di_parts.append("(Livre CD-ROM)")
    """rubrique = get_col(row, "Rubrique")
    mots_clefs = get_col(row, "Mots-clefs")
    if rubrique and rubrique.lower() != "lire des histoires":
        di_parts.append(f"Rubrique:{rubrique}")
    if mots_clefs.lower() not in rubrique.lower():
        di_parts.append(f"Mots clefs:{mots_clefs}")"""
    return " -- ".join(di_parts)


def wrap_text(text: str, width: int, initial_indent: str = "", continuation_indent: str = "    ") -> list[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    if not cleaned:
        return []
    words = cleaned.split(" ")
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip()
        allowed_width = width - len(initial_indent) if not lines else width - len(continuation_indent)
        if not current:
            if len(word) <= allowed_width:
                current = word
            else:
                lines.append(word)
                current = ""
        elif len(candidate) <= allowed_width:
            current = candidate
        else:
            lines.append(current)
            current = word
    if current:
        lines.append(current)
    if not lines:
        return [""]
    wrapped = [lines[0]]
    wrapped.extend(lines[1:])
    return [f"{initial_indent}{wrapped[0]}", *[f"{continuation_indent}{line}" for line in wrapped[1:]]]


def add_field(lines, code, value):
    #lines.extend(f"    ##{code}}} {value}")
    lines.extend(format_field(f"    ##{code}}}}} ", value))


def get_col(row, col_name):
    return normalize_text(row.get(col_name, ""))


def format_field(prefix: str, value: str, width: int = 133) -> list[str]:
    if value is None:
        return [prefix.rstrip()]
    normalized = normalize_text(value)
    if not normalized:
        return [prefix.rstrip()]
    lines = wrap_text(normalized, width=width - len(prefix), initial_indent=prefix)
    return lines if lines else [prefix.rstrip()]


def format_multiline_field(prefix: str, value: str, width: int = 133) -> list[str]:
    if not value:
        return [prefix.rstrip()]
    first_line = prefix.rstrip()
    content = normalize_text(value)
    wrapped = wrap_text(content, width=width - 4, initial_indent="    ", continuation_indent="    ")
    return [first_line, *wrapped]


def build_record(row: dict[str, str]) -> str:
    title, status, perdu_txt = extract_titre(row)
    author = get_col(row, "Auteur")
    illustrator = get_col(row, "Illustrateur")
    if author and illustrator:
        author_value = f"{author} / {illustrator}"
    else:
        author_value = author or illustrator
    author_value = author_value.replace(" (", ", ").replace(")", "")

    editeur = get_col(row, "Editeur")
    description = get_col(row, "Description")
    collection = get_col(row, "Collection")
    inventaire = get_col(row, "Inventaire")
    date_achat = get_col(row, "Date achat")
    niveau = get_col(row, "Niveau")
    taille = get_col(row, "Taille")
    cote = extract_cote(row)
    genre = extract_genre(row)
    nature = extract_nature(row)
    support = extract_support(row)

    lines: list[str] = [INTITULE_LIBRE]
    add_field(lines, "TD", title)
    add_field(lines, "CE", f".{inventaire}")
    add_field(lines, "IS", get_col(row, "ISBN"))
    editeur = get_col(row, "Editeur")
    if editeur:
        add_field(lines, "ED", f"\r\n    {editeur}")
    else:
        add_field(lines, "ED", "")
    add_field(lines, "SU", support)
    add_field(lines, "EA", "")
    add_field(lines, "AU", author_value)
    add_field(lines, "AP", get_col(row, "Annee"))
    add_field(lines, "DE", extract_descripteurs(row))
    add_field(lines, "EX", f".{inventaire}")
    add_field(lines, "CL", "")
    add_field(lines, "GE", genre)
    add_field(lines, "NA", nature)
    add_field(lines, "CO", cote)
    add_field(lines, "ID", f"JJaures{inventaire}")
    add_field(lines, "EM", "BCD")
    if description:
        lines.extend(format_multiline_field("    ##RE}} ", f"\r\n    {description}"))
    else:
        add_field(lines, "RE", "")
    add_field(lines, "DI", extract_divers(row, perdu_txt, collection))
    add_field(lines, "ST", status)
    add_field(lines, "DA", date_achat)
    add_field(lines, "NI", niveau)
    add_field(lines, "PA", taille)
    add_field(lines, "FN", "")
    return "\r\n".join(lines)


def write_output(rows: Iterable[dict[str, str]], output_path: Path) -> None:
    records = [build_record(row) for row in rows]
    content = "\r\n".join(records) + "\r\n"
    output_path.write_text(content, encoding="utf-8", newline="")


def main() -> None:
    parser = argparse.ArgumentParser(description="Convertit un fichier Excel Bibliopuce vers un format texte BCDI")
    parser.add_argument("--input", type=Path, default="Notices_et_exemplaire.xlsx", help="Chemin vers le fichier Excel source")
    parser.add_argument("--output", type=Path, default="base_bcdi_jean_jaures_clichy.txt", help="Chemin vers le fichier texte de sortie")
    args = parser.parse_args()

    base_dir = Path(__file__).resolve().parent
    input_path = args.input if Path(args.input).is_absolute() else (base_dir / args.input)
    output_path = args.output if Path(args.output).is_absolute() else (base_dir / args.output)

    rows = read_excel_rows(input_path)
    write_output(rows, output_path)
    print(f"Fichier créé : {output_path}")


if __name__ == "__main__":
    main()
