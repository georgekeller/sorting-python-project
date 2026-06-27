# ============================================================
# IMPORTURI - acestea sunt biblioteci (seturi de unelte) care ne
# ofera functionalitati suplimentare pentru acest script
# ============================================================
import os          # Ne permite sa lucram cu fisiere si foldere (redenumire, verificare existenta, construire cai)
import re          # Expresii Regulate - ne permite sa cautam tipare de text in stringuri
import sys         # Functii de sistem - ne permite sa oprim scriptul devreme daca ceva nu merge bine
from datetime import datetime  # Obtine data de azi ca sa o folosim in numele fisierelor redenumite
import openpyxl    # Biblioteca externa pentru citire fisiere Excel (.xlsx) (instalata cu pip)
import pdfplumber  # Biblioteca externa pentru deschidere PDF-uri si extragere text (instalata cu pip)

# ============================================================
# CONFIGURARE - aceste variabile ii spun scriptului UNDE sa
# gaseasca fisierele si CE data sa foloseasca la redenumire
# ============================================================
# __file__ este o variabila speciala Python care contine numele ACESTUI script
# os.path.abspath() il converteste intr-o cale completa gen "C:\Users\Cipi\Documents\..."
# os.path.dirname() ia doar partea cu folderul, eliminand numele fisierului
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# Gaseste automat fisierul Excel din acelasi folder cu scriptul
# Cauta orice fisier care se termina cu .xlsx sau .xls
# Asta inseamna ca oricine poate folosi scriptul - doar il pune in folder cu fisierul Excel
EXCEL_FILES = [f for f in os.listdir(SCRIPT_DIR) if f.lower().endswith((".xlsx", ".xls"))]

# Verificam ca am gasit exact un singur fisier Excel
if len(EXCEL_FILES) == 0:
    print("EROARE: Niciun fisier Excel (.xlsx sau .xls) gasit in folderul scriptului.")
    print(f"  Folder: {SCRIPT_DIR}")
    sys.exit(1)
elif len(EXCEL_FILES) > 1:
    print("EROARE: Mai multe fisiere Excel gasite in folder. Te rog pastreaza doar unul.")
    for f in EXCEL_FILES:
        print(f"  - {f}")
    sys.exit(1)

# Construieste calea completa catre singurul fisier Excel gasit
EXCEL_FILE = os.path.join(SCRIPT_DIR, EXCEL_FILES[0])

# PDF-urile se afla in acelasi folder cu scriptul
PDF_DIR = SCRIPT_DIR

# strftime formateaza data de azi ca DDMMYYYY (ex: "20062026" pentru 20 Iunie 2026)
# Va fi folosit la redenumirea fisierelor: ST_AssetCode_Status_DDMMYYYY.pdf
DATE_STR = datetime.now().strftime("%d%m%Y")

# ============================================================
# TIPARE "UNABLE TO TEST" (NU S-A PUTUT TESTA)
# Acestea sunt tipare regex (expresii regulate) care prind diverse
# fraze din PDF-uri care inseamna ca activul nu a putut fi testat.
# r"..." inseamna string brut (backslash-urile sunt literale, nu caractere de escape)
# \s+ inseamna "unul sau mai multe spatii sau tab-uri"
# (be\s+)? inseamna ca "be " este optional - potriveste atat "could not test" cat si "could not be tested"
# ============================================================
UNABLE_TO_TEST_PATTERNS = [
    r"unable\s+to\s+test",       # potriveste "unable to test"
    r"could\s+not\s+(be\s+)?test", # potriveste "could not test" sau "could not be tested"
    r"not\s+tested",              # potriveste "not tested"
    r"unable\s+to\s+access",     # potriveste "unable to access"
    r"no\s+access",              # potriveste "no access"
    r"test\s+not\s+possible",    # potriveste "test not possible"
    r"cannot\s+test",            # potriveste "cannot test"
    r"inaccessible",             # potriveste "inaccessible"
]


# ============================================================
# FUNCTIA 1: Citeste toate codurile de activ din foaia Excel
# O functie este un bloc de cod reutilizabil - o apelezi pe nume
# "excel_path" este un parametru - calea fisierului pe care o dai cand o apelezi
# Returneaza o lista de coduri de activ gen ["43060-05", "24500-245", ...]
# ============================================================
def read_asset_codes(excel_path):
    # Deschide workbook-ul Excel in modul doar-citire (mai rapid, foloseste mai putina memorie)
    wb = openpyxl.load_workbook(excel_path, read_only=True)

    # Ia foaia activa (prima) din workbook
    ws = wb.active

    # Creeaza o lista goala pentru a stoca toate codurile de activ
    codes = []

    # Parcurge fiecare rand incepand de la randul 2 (randul 1 este antetul)
    # range(2, max_row+1) genereaza numere: 2, 3, 4, ... pana la ultimul rand
    for row in range(2, ws.max_row + 1):
        # Citeste valoarea din coloana 1 (coloana Asset Code) din randul curent
        val = ws.cell(row=row, column=1).value

        # Adauga doar daca celula nu este goala
        if val:
            # str() converteste in text, .strip() elimina spatiile in plus
            codes.append(str(val).strip())

    # Inchide workbook-ul pentru a elibera memoria
    wb.close()

    # Returneaza lista de coduri de activ celui care a apelat aceasta functie
    return codes


# ============================================================
# FUNCTIA 2: Deschide un PDF si extrage 4 lucruri din el:
#   1. Codul de Activ (ex: "03740-C12")
#   2. Statusul (Green, Amber sau Red)
#   3. Orice avertizari "unable to test" (nu s-a putut testa)
#   4. Textul "Issues Type" din sectiunea Structural Complete
# Returneaza toate 4 valorile plus un mesaj de eroare (None daca nu e eroare)
# ============================================================
def extract_pdf_info(pdf_path):
    # Acest string va contine TOT textul din TOATE paginile PDF-ului
    full_text = ""

    # try/except este gestionare de erori - daca ceva nu merge la deschiderea PDF-ului,
    # in loc sa se blocheze, prindem eroarea si o returnam ca mesaj
    try:
        # "with" deschide PDF-ul si il inchide automat cand termina
        with pdfplumber.open(pdf_path) as pdf:
            # Parcurge fiecare pagina din PDF
            for page in pdf.pages:
                # Extrage continutul text din aceasta pagina
                text = page.extract_text()
                # Daca pagina avea text (nu doar imagini), il adaugam la full_text
                if text:
                    full_text += text + "\n"
    except Exception as e:
        # Daca nu am putut citi PDF-ul, returnam None pentru tot si mesajul de eroare
        return None, None, None, None, str(e)

    # --- PASUL 1: Gaseste Codul de Activ ---
    asset_code = None
    # re.search() cauta un tipar in text
    # r"Asset\s+Code\s+(\S+)" inseamna: gaseste "Asset Code" urmat de caractere non-spatiu
    # Parantezele (\S+) "captureaza" doar partea cu codul (ex: "03740-C12")
    match = re.search(r"Asset\s+Code\s+(\S+)", full_text)
    if match:
        # .group(1) ia ce era in primul set de paranteze
        asset_code = match.group(1).strip()

    # --- PASUL 2: Gaseste Statusul Overall Structural Assessment ---
    status = None
    # Cauta "Overall Structural Assessment" urmat de Green, Amber sau Red
    # re.IGNORECASE inseamna ca nu conteaza daca e "GREEN", "green" sau "Green"
    match = re.search(r"Overall\s+Structural\s+Assessment\s+(Green|Amber|Red)", full_text, re.IGNORECASE)
    if match:
        # .capitalize() il face "Green" nu "GREEN" sau "green"
        status = match.group(1).capitalize()

    # --- PASUL 3: Gaseste "Issues Type" din sectiunea Structural Complete ---
    # In PDF, structura arata asa:
    #   Structural Complete
    #   Complete Status Issues        <-- daca aici scrie "Issues" (nu "Complete")
    #   Issues Type Rusty base, 40%loss recommend removal   <-- luam acest text
    # Daca Complete Status este "Complete", nu exista linie Issues Type.
    issues_type = None
    # Intai verificam daca sectiunea Structural Complete are "Issues" ca status
    # re.search cauta "Complete Status" urmat de orice text
    complete_match = re.search(r"Complete\s+Status\s+(\w+)", full_text, re.IGNORECASE)
    if complete_match:
        complete_status = complete_match.group(1).strip()
        # Daca statusul este "Issues" (nu "Complete"), cautam linia Issues Type
        if complete_status.lower() == "issues":
            # (.+?) captureaza tot dupa "Issues Type" pana la "Electric Testing"
            # Asta prinde toata descrierea problemei, chiar daca are mai multe cuvinte
            issues_match = re.search(r"Issues\s+Type\s+(.+?)(?:\n|Electric\s+Testing)", full_text, re.IGNORECASE)
            if issues_match:
                issues_type = issues_match.group(1).strip()

    # --- PASUL 4: Verifica fraze "Unable to Test" (nu s-a putut testa) ---
    unable_flags = []  # Lista pentru a stoca fragmentele de avertizare gasite

    # Parcurge fiecare tipar de avertizare
    for pattern in UNABLE_TO_TEST_PATTERNS:
        # re.findall() gaseste TOATE aparitiile tiparului in text
        found = re.findall(pattern, full_text, re.IGNORECASE)
        if found:
            for f in found:
                # Gaseste UNDE in text apare aceasta fraza
                start = full_text.lower().find(f.lower() if isinstance(f, str) else f)
                # Ia putin text din jur pentru context (40 caractere inainte, 60 dupa)
                # max(0, ...) se asigura ca nu mergem inainte de inceputul textului
                snippet_start = max(0, start - 40)
                snippet_end = min(len(full_text), start + 60)
                # Adauga fragmentul, inlocuind newline-urile cu spatii pentru afisare curata
                unable_flags.append(full_text[snippet_start:snippet_end].replace("\n", " ").strip())

    # A doua trecere folosind re.finditer() pentru a prinde orice am fi ratat
    # finditer ne da pozitia exacta a fiecarei potriviri
    for pattern in UNABLE_TO_TEST_PATTERNS:
        matches = list(re.finditer(pattern, full_text, re.IGNORECASE))
        for m in matches:
            snippet_start = max(0, m.start() - 40)
            snippet_end = min(len(full_text), m.end() + 60)
            snippet = full_text[snippet_start:snippet_end].replace("\n", " ").strip()
            # Adauga doar daca nu avem deja exact acest fragment
            if snippet not in unable_flags:
                unable_flags.append(snippet)

    # Returneaza toate 5 valorile: asset_code, status, lista unable_flags, issues_type, si None pentru fara eroare
    return asset_code, status, unable_flags, issues_type, None


# ============================================================
# FUNCTIA PRINCIPALA - Aceasta este "creierul" scriptului.
# Apeleaza celelalte functii si orchestreaza totul:
# 1. Citeste codurile de activ din Excel
# 2. Scaneaza toate PDF-urile
# 3. Le potriveste impreuna
# 4. Printeaza rapoarte
# 5. Redenumeste fisierele potrivite
# 6. Scrie coloana "Issues Type" in Excel
# ============================================================
def main():
    # Printeaza un banner frumos de antet
    # "=" * 70 creeaza o linie de 70 de semne egal
    print("=" * 70)
    print("CERTIFICATE SORTING SCRIPT")
    # f"..." este un f-string - iti permite sa pui variabile in acolade {}
    print(f"Date: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print("=" * 70)

    # --- PASUL 1: Citeste toate codurile de activ din foaia de calcul ---
    # os.path.basename() ia doar numele fisierului dintr-o cale completa
    print(f"\nReading asset codes from: {os.path.basename(EXCEL_FILE)}")
    # Apeleaza functia noastra si stocheaza lista returnata in 'asset_codes'
    asset_codes = read_asset_codes(EXCEL_FILE)
    # len() numara cate elemente sunt intr-o lista
    print(f"Found {len(asset_codes)} asset codes in spreadsheet")

    # --- PASUL 2: Gaseste toate fisierele PDF din folder ---
    # Aceasta este o "list comprehension" - un mod scurt de a construi o lista cu filtru
    # Spune: pentru fiecare fisier f din director, pastreaza-l daca se termina cu ".pdf"
    pdf_files = [f for f in os.listdir(PDF_DIR) if f.lower().endswith(".pdf")]
    print(f"Found {len(pdf_files)} PDF files in directory")

    # --- PASUL 3: Extrage date din fiecare PDF ---
    # Un dictionar {} stocheaza date ca perechi cheie:valoare (ca un tabel de cautare)
    # Aici cheia este numele fisierului si valoarea este toata informatia extrasa
    pdf_data = {}
    print("\nExtracting data from PDFs...")

    for pdf_file in pdf_files:
        # Construieste calea completa catre acest PDF
        pdf_path = os.path.join(PDF_DIR, pdf_file)

        # Apeleaza functia de extragere - returneaza 5 valori deodata
        # Python iti permite sa "despachetezi" mai multe valori returnate asa
        asset_code, status, unable_flags, issues_type, error = extract_pdf_info(pdf_path)

        # Stocheaza toata informatia in dictionarul nostru sub numele fisierului
        pdf_data[pdf_file] = {
            "path": pdf_path,
            "asset_code": asset_code,
            "status": status,
            "unable_flags": unable_flags,
            "issues_type": issues_type,
            "error": error,
        }

        # Printeaza ce am gasit (sau un avertisment daca a fost eroare)
        if error:
            print(f"  WARNING: Error reading {pdf_file}: {error}")
        else:
            issues_info = f", Issues: {issues_type}" if issues_type else ""
            print(f"  {pdf_file} -> Asset: {asset_code}, Status: {status}{issues_info}"
                  + (f", UNABLE TO TEST FLAGS: {len(unable_flags)}" if unable_flags else ""))

    # --- PASUL 4: Potriveste codurile de activ din Excel cu cele gasite in PDF-uri ---
    matched = []         # Lista de potriviri reusite
    not_found_in_pdf = [] # Lista de coduri de activ care nu au avut PDF corespondent

    # Construieste un set cu toate codurile de activ gasite in toate PDF-urile (seturile sunt rapide la cautare)
    pdf_codes_found = {v["asset_code"] for v in pdf_data.values() if v["asset_code"]}

    print("\n" + "=" * 70)
    print("MATCHING RESULTS")
    print("=" * 70)

    # Pentru fiecare cod de activ din foaia de calcul, verifica daca vreun PDF il contine
    for code in asset_codes:
        # List comprehension: gaseste toate PDF-urile al caror asset_code se potriveste cu acest cod
        matching_pdfs = [
            (fname, data) for fname, data in pdf_data.items()
            if data["asset_code"] and data["asset_code"] == code
        ]

        if matching_pdfs:
            # Am gasit o potrivire! O adaugam la lista de potriviri
            for fname, data in matching_pdfs:
                matched.append((code, fname, data))
                flag_info = ""
                if data["unable_flags"]:
                    flag_info = f" | *** UNABLE TO TEST FLAGGED ***"
                print(f"  MATCH: {code} -> {fname} | Status: {data['status']}{flag_info}")
        else:
            # Niciun PDF gasit pentru acest cod de activ
            not_found_in_pdf.append(code)

    # Verificam si invers: exista PDF-uri cu coduri de activ care NU sunt in foaia de calcul?
    unmatched_pdfs = [
        (fname, data) for fname, data in pdf_data.items()
        if data["asset_code"] and data["asset_code"] not in asset_codes
    ]

    # --- PASUL 5: Printeaza raportul sumar ---
    print(f"\n--- SUMAR ---")
    print(f"Total coduri activ in foaia de calcul: {len(asset_codes)}")
    print(f"Total PDF-uri scanate:                 {len(pdf_files)}")
    print(f"Potrivite:                             {len(matched)}")
    print(f"Coduri activ fara PDF:                 {len(not_found_in_pdf)}")
    print(f"PDF-uri fara potrivire in foaie:       {len(unmatched_pdfs)}")

    # Printeaza codurile de activ care nu au un PDF corespondent
    # Arata doar primele 20 ca sa ramana outputul lizibil cand sunt sute
    if not_found_in_pdf:
        print(f"\n--- CODURI ACTIV NEGASITE IN NICIUN PDF ({len(not_found_in_pdf)}) ---")
        for code in not_found_in_pdf[:20]:
            print(f"  NEGASIT: {code}")
        if len(not_found_in_pdf) > 20:
            print(f"  ... si inca {len(not_found_in_pdf) - 20} (vezi numarul din sumar)")

    # Printeaza PDF-urile care au coduri de activ ce nu sunt in foaia de calcul
    if unmatched_pdfs:
        print(f"\n--- PDF-URI CU CODURI DE ACTIV CARE NU SUNT IN FOAIA DE CALCUL ---")
        for fname, data in unmatched_pdfs:
            print(f"  PDF: {fname} | Cod Activ in PDF: {data['asset_code']}")

    # Printeaza activele marcate ca "unable to test" (nu s-a putut testa)
    unable_to_test = [(code, fname, data) for code, fname, data in matched if data["unable_flags"]]
    if unable_to_test:
        print(f"\n--- MARCAJE NU S-A PUTUT TESTA ({len(unable_to_test)}) ---")
        for code, fname, data in unable_to_test:
            print(f"  MARCAT: {code} ({fname})")
            for snippet in data["unable_flags"]:
                print(f"    Context: \"{snippet}\"")

    # --- PASUL 6: Redenumeste fisierele PDF potrivite ---
    # Conventie de denumire: ST_AssetCode_Status_DDMMYYYY.pdf
    print("\n" + "=" * 70)
    print("REDENUMIRE PDF-URI POTRIVITE")
    print("=" * 70)

    renamed_count = 0

    # Parcurge fiecare potrivire (cod activ, nume vechi fisier, si datele sale)
    for code, old_fname, data in matched:
        # Construieste noul nume de fisier folosind conventia de denumire
        # f"..." insereaza variabilele: ex. "ST_03740-C12_Green_20062026.pdf"
        new_name = f"ST_{code}_{data['status']}_{DATE_STR}.pdf"
        old_path = os.path.join(PDF_DIR, old_fname)
        new_path = os.path.join(PDF_DIR, new_name)

        # Verificare de siguranta: daca fisierul are deja numele corect, il sarim
        if old_fname == new_name:
            print(f"  SARIT (deja denumit corect): {old_fname}")
            continue  # "continue" sare la urmatorul element din bucla

        # Verificare de siguranta: daca un fisier cu noul nume exista deja, nu il suprascriem
        if os.path.exists(new_path):
            print(f"  SARIT (exista deja): {old_fname} -> {new_name}")
            continue

        # Incearca sa redenumeasca fisierul (cu gestionare erori in caz ca ceva nu merge)
        try:
            os.rename(old_path, new_path)  # Asta este ce redenumeste efectiv fisierul
            print(f"  REDENUMIT: {old_fname} -> {new_name}")
            renamed_count += 1
        except Exception as e:
            print(f"  EROARE la redenumire {old_fname}: {e}")

    print(f"\nTotal fisiere redenumite: {renamed_count}")

    # --- PASUL 7: Scrie coloana "Issues Type" in foaia de calcul Excel ---
    # Construim un dictionar de cautare: cod_activ -> text_issues_type
    # Apoi deschidem fisierul Excel (NU in modul doar-citire de data asta, pentru ca trebuie sa scriem)
    # Inseram o coloana noua B numita "Issues Type" si completam problemele pentru fiecare activ
    print("\n" + "=" * 70)
    print("ACTUALIZARE FOAIE DE CALCUL CU ISSUES TYPE")
    print("=" * 70)

    # Construieste un dictionar care mapeaza cod activ -> text issues type din datele PDF
    # Exemplu: {"05080-C10": "Rusty base, 40%loss recommend removal", "03740-C12": None}
    issues_lookup = {}
    for fname, data in pdf_data.items():
        if data["asset_code"]:
            issues_lookup[data["asset_code"]] = data.get("issues_type")

    # Deschide workbook-ul din nou, de data asta in modul SCRIERE (read_only=False este implicit)
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    # Verifica daca coloana "Issues Type" exista deja (in caz ca rulam scriptul de doua ori)
    # Ne uitam la randul 1 (randul antet) sa vedem daca coloana B deja zice "Issues Type"
    already_exists = ws.cell(row=1, column=2).value == "Issues Type"

    if not already_exists:
        # insert_cols(2) muta toate coloanele existente de la B incolo cu o pozitie la dreapta
        # Asta face loc pentru noua noastra coloana la pozitia B (coloana 2)
        ws.insert_cols(2)

        # Scrie antetul "Issues Type" in celula B1
        ws.cell(row=1, column=2, value="Issues Type")
        print("  Coloana noua B inserata: 'Issues Type'")
    else:
        print("  Coloana 'Issues Type' exista deja - se actualizeaza valorile")

    # Acum parcurgem fiecare rand de date si completam Issues Type pentru activele potrivite
    updated_count = 0
    for row in range(2, ws.max_row + 1):
        # Citeste codul de activ din coloana A a acestui rand
        asset_code = ws.cell(row=row, column=1).value
        if asset_code:
            asset_code = str(asset_code).strip()
            # Verifica daca acest cod de activ are un issues type in dictionarul nostru de cautare
            if asset_code in issues_lookup:
                issue = issues_lookup[asset_code]
                # Scrie issues type in coloana B (sau "No Issues" daca nu sunt probleme)
                if issue:
                    ws.cell(row=row, column=2, value=issue)
                    updated_count += 1
                    print(f"  {asset_code} -> Probleme: {issue}")
                else:
                    # Activul a fost gasit intr-un PDF dar nu avea probleme (status Complete)
                    ws.cell(row=row, column=2, value="No Issues")

    # Salveaza workbook-ul modificat inapoi in acelasi fisier
    wb.save(EXCEL_FILE)
    wb.close()
    print(f"\n  Total active cu probleme scrise in foaia de calcul: {updated_count}")
    print(f"  Foaia de calcul salvata: {os.path.basename(EXCEL_FILE)}")
    print("Gata.")


# ============================================================
# Acesta este punctul de intrare al scriptului.
# __name__ == "__main__" inseamna "ruleaza asta doar daca scriptul este
# executat direct (ex: python certificate_checker.py)"
# Daca cineva importa acest fisier din alt script, main() nu va
# rula automat - pot apela functiile individual.
# ============================================================
if __name__ == "__main__":
    main()
