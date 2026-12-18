import os
import re
import sys
import logging
import traceback
import unicodedata
from datetime import datetime
from logging.handlers import RotatingFileHandler
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd


APP_NAME = "Convertisseur de Salaires"
APP_VERSION = "v1.1"

EXPECTED_COLUMNS = [
    "N",
    "Nom et Prenom Bénéficiaire",
    "Banque Bénéficiaire",
    "Code_bnk_bénéf",
    "code_guichet_bénéf",
    "Num_Compte_bénéf",
    "Clé bénéf",
    "Montant",
    "MOTIF",
]


def get_app_dir():
    """Retourne le dossier de l'application (fonctionne en .py et en .exe PyInstaller)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def setup_logger():
    """Configure un fichier de log rotatif dans <dossier_app>/logs/convert_salary.log."""
    log_dir = os.path.join(get_app_dir(), "logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, "convert_salary.log")

    logger = logging.getLogger("SalaryConverter")
    logger.setLevel(logging.INFO)

    if not logger.handlers:
        handler = RotatingFileHandler(
            log_path, maxBytes=1_000_000, backupCount=5, encoding="utf-8"
        )
        formatter = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        handler.setFormatter(formatter)
        logger.addHandler(handler)

    return logger, log_path


logger, LOG_FILE_PATH = setup_logger()


class UserFriendlyError(Exception):
    """Erreur métier destinée à être affichée clairement à l'utilisateur."""


def clean_text(val, max_len=None):
    """Supprime les accents et caractères spéciaux, passe en MAJUSCULE et tronque."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    s = unicodedata.normalize("NFKD", s).encode("ASCII", "ignore").decode("utf-8")
    s = re.sub(r"[^A-Za-z0-9 ]", "", s)
    s = re.sub(r"\s+", " ", s).strip().upper()
    if max_len is not None:
        s = s[:max_len]
    return s


def clean_int_str(val, width):
    """Nettoie un nombre Excel (évite les .0) et complète avec des zéros à gauche."""
    if pd.isna(val):
        return "0" * width
    s = str(val).strip()
    try:
        s = str(int(float(s)))
    except ValueError:
        s = "".join(ch for ch in s if ch.isdigit())
    return s.zfill(width)[:width]


def parse_transfer_date(date_str):
    """Valide jj/mm/aaaa (jour 01-31, mois 01-12) et retourne JJMMX (dernier chiffre de l'année)."""
    date_str = date_str.strip()
    match = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", date_str)
    if not match:
        raise UserFriendlyError(
            "La date de virement doit être au format jj/mm/aaaa (ex: 18/12/2026)."
        )
    jour, mois, annee = match.groups()
    try:
        datetime(int(annee), int(mois), int(jour))
    except ValueError:
        raise UserFriendlyError(
            f"La date saisie ({date_str}) n'est pas valide.\n"
            "Vérifiez le jour (01–31), le mois (01–12) et l'année."
        )
    return f"{jour}{mois}{annee[-1]}"


def validate_excel_columns(df):
    """Vérifie en amont que les 9 colonnes attendues existent dans l'ordre exact."""
    actual = [str(col).strip() for col in df.columns]
    if actual != EXPECTED_COLUMNS:
        raise UserFriendlyError(
            "Les colonnes du fichier Excel ne respectent pas l'ordre ou les noms attendus.\n\n"
            f"Attendu ({len(EXPECTED_COLUMNS)}) :\n" + " | ".join(EXPECTED_COLUMNS) + "\n\n"
            f"Trouvé ({len(actual)}) :\n" + " | ".join(actual)
        )


def validate_parameters(code_emetteur, nom_entreprise, banque_entreprise,
                        code_bnk_entreprise, compte_entreprise,
                        code_debut, code_detail, code_fin):
    if not code_emetteur:
        raise UserFriendlyError("Le champ « Code émetteur » ne peut pas être vide.")
    if not nom_entreprise:
        raise UserFriendlyError("Le champ « Nom entreprise » ne peut pas être vide.")
    if not banque_entreprise:
        raise UserFriendlyError("Le champ « Nom banque émettrice » ne peut pas être vide.")
    if not re.fullmatch(r"\d{5}", code_bnk_entreprise):
        raise UserFriendlyError("Le « Code banque émettrice » doit contenir exactement 5 chiffres.")
    if not compte_entreprise:
        raise UserFriendlyError("Le champ « Compte émetteur » ne peut pas être vide.")
    for label, code in [("Code début", code_debut), ("Code ligne", code_detail), ("Code fin", code_fin)]:
        if not re.fullmatch(r"\d{4}", code):
            raise UserFriendlyError(f"Le « {label} » doit contenir exactement 4 chiffres (ex: 0302).")


def format_line(code_enr, code_emetteur, matricule_ou_date, nom, banque, compte,
                montant, motif, code_bnk, is_header_or_footer=False):
    # Zone fixe avant le montant : positions 1 à 102 (102 caractères)
    part1 = f"{code_enr:<4}" + " " * 8 + f"{code_emetteur:>6}" + " " * 6
    if is_header_or_footer:
        part2 = f"{str(matricule_ou_date):<5}" + f"{clean_text(nom, max_len=25):<25}"
    else:
        nom_10 = clean_text(nom, max_len=10)
        part2 = f"{str(matricule_ou_date).strip().zfill(6)[:6]}" + f"{nom_10:<24}"
    part3 = f"{clean_text(banque)[:32]:<32}"
    part4 = f"{str(compte).strip()[:16]:<16}"

    # Montant sur 15 caractères (jusqu'à 999 999 999 999 999)
    montant_str = str(montant)
    if len(montant_str) > 15:
        raise UserFriendlyError(f"Montant trop élevé pour le format (max 15 chiffres) : {montant_str}")
    part5 = f"{montant_str:>15}"

    # 1 espace obligatoire entre le montant et le motif + motif sur 26 car. max
    motif_clean = clean_text(motif, max_len=26)
    part6 = " " + f"{motif_clean:>26}"

    # Zone fixe de fin de ligne :
    # - 145–150 : 5 espaces entre le motif et le code banque
    # - 150–155 : Code banque (5 caractères)
    # - 155–161 : 6 espaces de fin de ligne
    part7 = " " * 5 + f"{str(code_bnk).strip()[:5]:<5}" + " " * 6

    line = part1 + part2 + part3 + part4 + part5 + part6 + part7
    if len(line) != 160:
        raise RuntimeError(f"Erreur interne de formatage : longueur de ligne = {len(line)} au lieu de 160.")
    return line


def generate_salary_txt(excel_path, output_txt_path,
                        date_virement_str,
                        code_emetteur="002865",
                        nom_entreprise="ASECNA CONGO",
                        banque_entreprise="CDC",
                        code_bnk_entreprise="30011",
                        compte_entreprise="0002020125363000",
                        code_debut="0302",
                        code_detail="0602",
                        code_fin="0802",
                        description_override=""):
    logger.info(f"Début conversion | Entrée={excel_path} | Sortie={output_txt_path}")

    # 1. Validation des paramètres
    date_code = parse_transfer_date(date_virement_str)
    validate_parameters(
        code_emetteur, nom_entreprise, banque_entreprise,
        code_bnk_entreprise, compte_entreprise,
        code_debut, code_detail, code_fin
    )

    # 2. Lecture du fichier Excel
    try:
        df = pd.read_excel(excel_path, header=3)
    except PermissionError:
        raise UserFriendlyError(
            "Impossible de lire le fichier Excel car il est actuellement ouvert.\n"
            "Fermez-le dans Excel puis réessayez."
        )
    except FileNotFoundError:
        raise UserFriendlyError("Le fichier Excel sélectionné est introuvable.")
    except Exception as e:
        logger.error(f"Erreur lecture Excel : {e}\n{traceback.format_exc()}")
        raise UserFriendlyError(
            "Le fichier Excel n'a pas pu être lu.\n"
            "Vérifiez qu'il s'agit bien d'un fichier .xlsx/.xls valide et non corrompu."
        )

    # 3. Validation stricte des colonnes
    validate_excel_columns(df)

    # 4. Nettoyage des lignes vides et de la ligne Total
    df = df.dropna(subset=[df.columns[0]])
    df = df[df[df.columns[1]].astype(str).str.strip().str.upper() != "TOTAL"]

    if df.empty:
        raise UserFriendlyError("Aucun bénéficiaire valide n'a été trouvé dans le fichier Excel.")

    # 5. Motif d'entête et de pied
    if description_override.strip():
        motif_entete_pied = clean_text(description_override, max_len=26)
    elif pd.notna(df.iloc[0, 8]):
        motif_entete_pied = clean_text(df.iloc[0, 8], max_len=26)
    else:
        motif_entete_pied = ""

    lines = []
    total_montant = 0

    # Entête (0302)
    lines.append(format_line(
        code_debut, code_emetteur, date_code, nom_entreprise, banque_entreprise,
        compte_entreprise, "0000000", motif_entete_pied, code_bnk_entreprise, True
    ))

    # Lignes bénéficiaires (0602)
    for idx, (row_index, row) in enumerate(df.iterrows(), start=1):
        excel_line_num = row_index + 5  # 1-based Excel row (header=3 -> données à partir de la ligne 5)
        numero_seq = f"{idx:06d}"
        nom = clean_text(row.iloc[1], max_len=10)
        banque = clean_text(row.iloc[2])
        code_bnk = clean_int_str(row.iloc[3], 5)
        code_guichet = clean_int_str(row.iloc[4], 5)
        num_compte = clean_int_str(row.iloc[5], 11)

        # Validation du montant
        raw_montant = row.iloc[7]
        if pd.isna(raw_montant):
            raise UserFriendlyError(f"Ligne Excel {excel_line_num} : le montant est vide.")
        try:
            montant = int(round(float(raw_montant)))
        except (ValueError, TypeError):
            raise UserFriendlyError(
                f"Ligne Excel {excel_line_num} : le montant « {raw_montant} » n'est pas un nombre valide."
            )
        if montant < 0:
            raise UserFriendlyError(
                f"Ligne Excel {excel_line_num} : le montant ({montant}) ne peut pas être négatif."
            )

        if description_override.strip():
            motif = clean_text(description_override, max_len=26)
        else:
            motif = clean_text(row.iloc[8], max_len=26) if pd.notna(row.iloc[8]) else motif_entete_pied

        compte_complet = code_guichet + num_compte
        total_montant += montant

        lines.append(format_line(
            code_detail, code_emetteur, numero_seq, nom, banque,
            compte_complet, str(montant), motif, code_bnk, False
        ))

    # Pied de fichier (0802)
    lines.append(format_line(
        code_fin, code_emetteur, date_code, nom_entreprise,
        banque_entreprise, compte_entreprise,
        str(total_montant), motif_entete_pied, code_bnk_entreprise, True
    ))

    # 6. Écriture sans aucune ligne vide finale (CRLF uniquement entre les lignes)
    try:
        with open(output_txt_path, "w", encoding="utf-8", newline="") as f:
            f.write("\r\n".join(lines))
    except PermissionError:
        raise UserFriendlyError(
            "Impossible d'enregistrer le fichier TXT (accès refusé ou fichier ouvert dans un autre programme)."
        )
    except OSError as e:
        logger.error(f"Erreur écriture TXT : {e}\n{traceback.format_exc()}")
        raise UserFriendlyError(f"Erreur lors de la sauvegarde du fichier TXT : {e}")

    logger.info(
        f"Conversion réussie | Date={date_code} | Bénéficiaires={len(df)} | Total={total_montant}"
    )
    return len(df), total_montant, date_code


class SalaryApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} ({APP_VERSION})")
        self.root.geometry("520x480")
        self.root.resizable(False, False)

        tk.Label(
            root,
            text=f"{APP_NAME} — {APP_VERSION}",
            font=("Arial", 12, "bold")
        ).pack(pady=10)

        frame = tk.Frame(root)
        frame.pack(pady=5, padx=20, fill="x")

        self.locked_labels = [
            "Code émetteur :",
            "Nom entreprise :",
            "Nom banque émettrice :",
            "Code banque émettrice :",
            "Compte émetteur :",
            "Code début (entête) :",
            "Code ligne (détail) :",
            "Code fin (total) :",
        ]

        today_str = datetime.now().strftime("%d/%m/%Y")

        fields = [
            ("Date de virement (jj/mm/aaaa) * :", today_str),
            ("Description / Motif (max 26 car.) :", ""),
            ("Code émetteur :", "002865"),
            ("Nom entreprise :", "ASECNA CONGO"),
            ("Nom banque émettrice :", "CDC"),
            ("Code banque émettrice :", "30011"),
            ("Compte émetteur :", "0002020125363000"),
            ("Code début (entête) :", "0302"),
            ("Code ligne (détail) :", "0602"),
            ("Code fin (total) :", "0802"),
        ]

        vcmd_26 = (root.register(self._limit_26_chars), "%P")

        self.entries = {}
        for i, (label, default) in enumerate(fields):
            tk.Label(frame, text=label).grid(row=i, column=0, sticky="w", pady=3)
            ent = tk.Entry(frame, width=28)
            ent.insert(0, default)

            if label == "Description / Motif (max 26 car.) :":
                ent.config(validate="key", validatecommand=vcmd_26)

            if label in self.locked_labels:
                ent.config(state="disabled")

            ent.grid(row=i, column=1, pady=3, padx=(10, 0))
            self.entries[label] = ent

        self.unlock_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            root,
            text="Modifier les paramètres fixes",
            variable=self.unlock_var,
            command=self._toggle_locked_fields
        ).pack(pady=(6, 0))

        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=15)

        tk.Button(
            btn_frame,
            text="Sélectionner un Excel et générer le TXT",
            command=self.run_conversion,
            bg="#1a73e8", fg="white",
            font=("Arial", 10, "bold"),
            padx=12, pady=8
        ).pack(side="left", padx=5)

        tk.Button(
            btn_frame,
            text="Ouvrir les logs",
            command=self.open_logs,
            padx=10, pady=8
        ).pack(side="left", padx=5)

    def _limit_26_chars(self, new_value):
        return len(new_value) <= 26

    def _toggle_locked_fields(self):
        new_state = "normal" if self.unlock_var.get() else "disabled"
        for label in self.locked_labels:
            self.entries[label].config(state=new_state)

    def open_logs(self):
        try:
            if os.name == "nt":
                os.startfile(LOG_FILE_PATH)
            else:
                messagebox.showinfo("Emplacement des logs", f"Fichier de log :\n{LOG_FILE_PATH}")
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible d'ouvrir le fichier de log :\n{e}")

    def run_conversion(self):
        excel_path = filedialog.askopenfilename(
            title="Choisir le fichier Excel",
            filetypes=[("Fichiers Excel", "*.xlsx *.xls")]
        )
        if not excel_path:
            return

        output_path = filedialog.asksaveasfilename(
            title="Enregistrer le fichier TXT sous...",
            defaultextension=".txt",
            initialfile="SALARY FILE.txt",
            filetypes=[("Fichiers texte", "*.txt")]
        )
        if not output_path:
            return

        try:
            nb, total, date_code = generate_salary_txt(
                excel_path=excel_path,
                output_txt_path=output_path,
                date_virement_str=self.entries["Date de virement (jj/mm/aaaa) * :"].get(),
                description_override=self.entries["Description / Motif (max 26 car.) :"].get(),
                code_emetteur=self.entries["Code émetteur :"].get().strip(),
                nom_entreprise=self.entries["Nom entreprise :"].get().strip(),
                banque_entreprise=self.entries["Nom banque émettrice :"].get().strip(),
                code_bnk_entreprise=self.entries["Code banque émettrice :"].get().strip(),
                compte_entreprise=self.entries["Compte émetteur :"].get().strip(),
                code_debut=self.entries["Code début (entête) :"].get().strip(),
                code_detail=self.entries["Code ligne (détail) :"].get().strip(),
                code_fin=self.entries["Code fin (total) :"].get().strip(),
            )
            self.entries["Description / Motif (max 26 car.) :"].delete(0, tk.END)

            messagebox.showinfo(
                "Succès",
                f"Fichier généré avec succès !\n\n"
                f"Code date appliqué : {date_code}\n"
                f"Bénéficiaires : {nb}\n"
                f"Montant total : {total:,}".replace(",", " ")
            )
        except UserFriendlyError as e:
            logger.warning(f"Erreur métier : {e}")
            messagebox.showwarning("Vérification requise", str(e))
        except Exception as e:
            logger.error(f"Erreur technique inattendue : {e}\n{traceback.format_exc()}")
            messagebox.showerror(
                "Erreur technique",
                "Une erreur inattendue s'est produite.\n"
                f"Consultez le journal pour les détails techniques :\n{LOG_FILE_PATH}"
            )


if __name__ == "__main__":
    logger.info(f"=== Démarrage de {APP_NAME} {APP_VERSION} ===")
    root = tk.Tk()
    app = SalaryApp(root)
    root.mainloop()
    logger.info(f"=== Fermeture de {APP_NAME} {APP_VERSION} ===")