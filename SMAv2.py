import re
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import platform
import subprocess
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
import unicodedata

def remove_accents(text):
    return ''.join(c for c in unicodedata.normalize('NFD', text) if unicodedata.category(c) != 'Mn')

def agent_function(secteur):
    if pd.isna(secteur):
        return None

    secteur_without_accents = remove_accents(secteur.lower())

    type_mapping = {
        'voie' : 'voie',
        'creq' : 'creq',
        'cat' : 'cat',
        'dir fonc' : 'dir fonc',
        'dir ope' : 'dir ope',
        'rr' : 'rr',
        'se' : 'se',
        'sm' : 'sm',
        'oaot' : 'oa/ot',
        'oa/ot' : 'oa/ot',
        'chasseur' : 'chasseur',
        'chasseurs' : 'chasseur',
        'handicape' : 'handicape',
        'sup1' : 'sup1',
        'sup2' : 'sup2',
        'sup3' : 'sup3',
        'sup4' : 'sup4'
    }

    results =  []
    for type, mapped_value in type_mapping.items():
        pattern = rf'\b{re.escape(type)}\b'
        if re.search(pattern, secteur_without_accents, flags=re.IGNORECASE):
            results.append(mapped_value.lower())
    return list(set(results)) if results else None  # <- delete double (example if CONDUCTEUR ENGINS is detected, there will be 2 lines in the DataFrame for the same agent with the same type "creq" beacuase of the CONDUCTEUR and the ENGINS)

def file_merge(df_agents, df_sir, agents_secteur_column, agents_nom_column, agents_prenom_column, sir_codeHelios_column, sir_libelle_sir_column):
    df_agents['NomComplet'] = df_agents[agents_nom_column].str.strip().str.upper() + " " + df_agents[agents_prenom_column].str.strip().str.upper()
    df_agents = df_agents[['NomComplet',agents_secteur_column]].copy()
    df_agents['agent_type'] = df_agents[agents_secteur_column].apply(agent_function)
    df_exploded = df_agents.explode('agent_type').reset_index(drop=True)

    df_sir = df_sir.melt(id_vars=[sir_codeHelios_column, sir_libelle_sir_column], var_name='agent_type', value_name='Obligation')
    df_sir = df_sir[df_sir['Obligation'] != 'NC']
    df_sir['agent_type'] = df_sir['agent_type'].str.lower()
    df_sir['agent_type'] = df_sir['agent_type'].apply(remove_accents)


    df_merged = pd.merge(df_exploded, df_sir, on='agent_type', how='left')
    df_merged = df_merged[['NomComplet', sir_codeHelios_column, sir_libelle_sir_column,'agent_type', 'Obligation']].copy()
    df_merged.rename(columns={sir_codeHelios_column : 'Code SIR'}, inplace=True)
    df_merged.rename(columns={sir_libelle_sir_column : "Libellé SIR"}, inplace=True)

    df_merged['source'] = 'theorical'

    return df_merged

def file_edit(df_rhExtract, rhExtract_nom_column, rhExtract_prenom_column, rhExtract_codeHelios_column, rhExtract_libelle_sir_column, rhExtract_endDate_column, rhExtract_isDisabled_column):
    df_rhExtract['NomComplet'] = df_rhExtract[rhExtract_nom_column].str.strip().str.upper() + " " + df_rhExtract[rhExtract_prenom_column].str.strip().str.upper()
    df_rhExtract = df_rhExtract[['NomComplet', rhExtract_codeHelios_column, rhExtract_libelle_sir_column, rhExtract_endDate_column, rhExtract_isDisabled_column]].copy()
    df_rhExtract.rename(columns={rhExtract_codeHelios_column : 'Code SIR'}, inplace=True)
    df_rhExtract.rename(columns={rhExtract_libelle_sir_column : 'Libellé SIR'}, inplace=True)

    df_rhExtract[rhExtract_endDate_column] = pd.to_datetime(df_rhExtract[rhExtract_endDate_column], errors='coerce')
    today = pd.Timestamp.today().normalize()
    df_rhExtract = df_rhExtract[(df_rhExtract[rhExtract_endDate_column].isna()) | (df_rhExtract[rhExtract_endDate_column] >= today)]

    df_rhExtract['source'] = 'actual'

    return df_rhExtract

def compare(mergedFile, cleanRhExtract):

    df_concatAll = pd.concat([mergedFile, cleanRhExtract], ignore_index=True)
    df_group = df_concatAll.groupby(['NomComplet', 'Code SIR', 'source']).size().unstack(fill_value=0).reset_index()

    return df_group

def merge_infos(df_compared, mergedFile, cleanRhExtract, rhExtract_isDisabled_column):
    # The moment where all can go crazy with illogical things that can't be easy checked
    df_mergeAll = pd.merge(mergedFile, df_compared, on=['NomComplet', "Code SIR"], how='outer')
    df_mergeAll = pd.merge(cleanRhExtract, df_mergeAll, on=['NomComplet', "Code SIR"], how='outer')

    def table_of_truth(row, rhExtract_isDisabled_column):
        # if row.get(rhExtract_isDisabled_column, 0) == '1':
        #     if row.get('Code SIR', 580) == '580' and row.get('theorical', 0) > 0 and row.get('actual', 0) > 0:
        #         return 'handicape ok'
        #     elif row.get('Code SIR', 580) == '580' and row.get('theorical', 0) > 0:
        #         return 'handicape manquant'
        #     # not optimized, part in double
        #     elif row.get('theorical', 0) > 0 and row.get('Obligation', 'X') != 'X':
        #         return 'cas particulier'
        #     elif row.get('theorical', 0) > 0 and row.get('actual', 0) > 0:
        #         return 'ok'
        #     elif row.get('theorical', 0) > 0:
        #         return 'manquant'
        #     elif row.get('actual', 0) > 0:
        #         return 'en trop'
        #     else:
        #         return 'situation inconnue'
        # else:
        #     if row.get('Code SIR', 580) == '580':
        #         if row.get('actual', 0) > 0:
        #             return 'handicape en trop'
        #         else:
        #             return 'handicape manquant'
        #     # not optimized, part in double
        #     elif row.get('theorical', 0) > 0 and row.get('Obligation', 'X') != 'X':
        #         return 'cas particulier'
        #     elif row.get('theorical', 0) > 0 and row.get('actual', 0) > 0:
        #         return 'ok'
        #     elif row.get('theorical', 0) > 0:
        #         return 'manquant'
        #     elif row.get('actual', 0) > 0:
        #         return 'en trop'
        #     else:
        #         return 'situation inconnue (poste ou SIR non rensigné?)'
        if row.get('theorical', 0) > 0 and row.get('Obligation', 'X') != 'X':
            return 'cas particulier'
        elif row.get('theorical', 0) > 0 and row.get('actual', 0) > 0:
            return 'ok'
        elif row.get('theorical', 0) > 0:
            return 'manquant'
        elif row.get('actual', 0) > 0:
            return 'en trop'
        else:
            return 'situation inconnue (poste ou SIR non rensigné?)'

    df_mergeAll = df_mergeAll.drop_duplicates(subset=['NomComplet', 'Code SIR'], keep='first')

    df_mergeAll['statut'] = df_mergeAll.apply(lambda row: table_of_truth(row, rhExtract_isDisabled_column), axis=1)
    
    for col in df_mergeAll.columns:
        if col.endswith('_x'):
            base_col = col[:-2]
            col_y = base_col + '_y'
            if col_y in df_mergeAll.columns:
                df_mergeAll[base_col] = df_mergeAll[col].combine_first(df_mergeAll[col_y])
                df_mergeAll.drop(columns=[col, col_y], inplace=True)
    df_mergeAll.drop(columns=['source', 'actual', 'theorical'], inplace=True) 

    # Keep only interesting columns
    df_mergeAll = df_mergeAll[['NomComplet', 'Code SIR', 'Libellé SIR', 'agent_type', 'statut']].copy()
    
    return df_mergeAll

def create_excel(df, path, table_name='Status_Suivis_SIR'):
    try:
        df.to_excel(path, index=False)
        wb = load_workbook(path)
        ws = wb.active
        
        for col in ws.columns:
            max_length = max((len(str(cell.value)) if cell.value else 0) for cell in col)
            adjusted_width = max_length + 4
            ws.column_dimensions[col[0].column_letter].width = adjusted_width
        
        max_row = ws.max_row
        max_col = ws.max_column
        ref = f"A1:{chr(64 + max_col)}{max_row}"
        
        table = Table(displayName=table_name, ref=ref)
        style = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False, 
                               showRowStripes=True, showColumnStripes=False)
        table.tableStyleInfo = style
        ws.add_table(table)
        wb.save(path)
    
    except PermissionError:
        print(f"Erreur : Impossible d'écrire dans '{path}'. Le fichier est peut-être ouvert dans une autre application.")
    except Exception as e:
        print(f"Erreur inattendue lors de la création du fichier Excel : {e}")

def open_folder(path):
    try:
        folder = os.path.dirname(path)
        if not os.path.exists(folder):
            raise FileNotFoundError(f"Le dossier '{folder}' n'existe pas.")
        
        systeme = platform.system()
        if systeme == "Windows":
            os.startfile(folder)
        elif systeme == "Darwin":
            subprocess.run(["open", folder], check=True)
        else:
            subprocess.run(["xdg-open", folder], check=True)
    except FileNotFoundError as e:
        print(f"Erreur : {e}")
    except subprocess.CalledProcessError:
        print("Erreur : Impossible d'ouvrir le dossier avec la commande système.")
    except Exception as e:
        print(f"Erreur inattendue : {e}")

def app():

    # ...
    def update_columns_agents(path, sheet):
        try:
            df = pd.read_excel(path, sheet_name=sheet, nrows=0)
            cols = list(df.columns)
            combo_agents_nom['values'] = cols
            combo_agents_prenom['values'] = cols
            combo_agents_secteur['values'] = cols
            # Définir des valeurs par défaut
            for combo, target in zip(
                [combo_agents_nom, combo_agents_prenom, combo_agents_secteur],
                ['Nom', 'Prénom', 'classification par groupe']
            ):
                if target in cols:
                    combo.current(cols.index(target))
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur chargement colonnes Agents :\n{e} de la feuille {sheet} du fichier {path}")

    def update_columns_sir(path, sheet):
        try:
            df = pd.read_excel(path, sheet_name=sheet, nrows=0)
            cols = list(df.columns)
            combo_sir_codeHelios['values'] = cols
            combo_sir_libelle_sir['values'] = cols
            for combo, target in zip(
                [combo_sir_codeHelios, combo_sir_libelle_sir],
                ['Code Helios', 'Libellé du suivi Helios']
            ):
                if target in cols:
                    combo.current(cols.index(target))
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur chargement colonnes Révisions :\n{e} de la feuille {sheet} du fichier {path}")

    def update_columns_rhExtract(path, sheet):
        try:
            df = pd.read_excel(path, sheet_name=sheet, nrows=0)
            cols = list(df.columns)
            combo_rhExtract_nom['values'] = cols
            combo_rhExtract_prenom['values'] = cols
            combo_rhExtract_codeHelios['values'] = cols
            combo_rhExtract_libelle_sir["values"] = cols
            combo_rhExtract_endDate['values'] = cols
            combo_rhExtract_isDisabled['values'] = cols
            for combo, target in zip(
                [combo_rhExtract_nom, combo_rhExtract_prenom, combo_rhExtract_libelle_sir, combo_rhExtract_codeHelios, combo_rhExtract_endDate, combo_rhExtract_isDisabled],
                ['Nom', 'Prénom', 'Libellé SMR', 'Code SMR', 'Date de fin SMR', 'Travailleur handicapé']
            ):
                if target in cols:
                    combo.current(cols.index(target))
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur chargement colonnes RH :\n{e} de la feuille {sheet} du fichier {path}")
    
    def choose_file(entry, combo_box, add_columns_function):
        try:
            file = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xlsm")])
            if not file:
                return  

            entry.delete(0, tk.END)
            entry.insert(0, file)

            try:
                feuilles = pd.ExcelFile(file).sheet_names
            except Exception as e:
                messagebox.showerror("Erreur", f"Impossible de lire les feuilles Excel :\n{e} du fichier {file}")
                return

            combo_box['values'] = feuilles
            if feuilles:
                combo_box.current(0)
                try:
                    add_columns_function(file, feuilles[0])
                except Exception as e:
                    messagebox.showerror("Erreur", f"Une erreur est survenue lors de l'ajout des colonnes :\n{e} du fichier {file}")

        except Exception as e:
            messagebox.showerror("Erreur", f"Une erreur inattendue s'est produite :\n{e}")

    def choose_folder():
        try:
            folder = filedialog.askdirectory()
            if folder:
                download_entry.delete(0, tk.END)
                download_entry.insert(0, folder)
        except Exception as e:
            messagebox.showerror("Erreur", f"Une erreur est survenue lors de la sélection du dossier :\n{e}")

    def process():
        # getter zone
        file_agents, file_sir, file_rhExtract = entry_agents.get(), entry_sir.get(), entry_rhExtract.get()
        sheet_agents, sheet_sir, sheet_rhExtract = combo_sheets_agents.get(), combo_sheets_sir.get(), combo_sheets_rhExtract.get()

        download_folder = download_entry.get()

        agents_secteur_column = combo_agents_secteur.get()
        agents_nom_column = combo_agents_nom.get()
        agents_prenom_column = combo_agents_prenom.get()

        sir_codeHelios_column = combo_sir_codeHelios.get()
        sir_libelle_sir_column = combo_sir_libelle_sir.get()

        rhExtract_nom_column = combo_rhExtract_nom.get()
        rhExtract_prenom_column = combo_rhExtract_prenom.get()
        rhExtract_codeHelios_column = combo_rhExtract_codeHelios.get()
        rhExtract_libelle_sir_column = combo_rhExtract_libelle_sir.get()
        rhExtract_endDate_column = combo_rhExtract_endDate.get()
        rhExtract_isDisabled_column = combo_rhExtract_isDisabled.get()
        # -----

        # LES DEUX ERREUR NE MARCHE PAS (piste : la colonne est recu mais considéré comme vide ???)
        if not all([file_agents, file_sir, file_rhExtract]):
            messagebox.showerror("Erreur", "Merci de sélectionner les 3 fichiers.")
            return
        if not all([sheet_agents, sheet_sir, sheet_rhExtract]):
            messagebox.showerror("Erreur", "Merci de sélectionner les feuilles.")
            return
        
        df_agents = pd.read_excel(file_agents, sheet_name=sheet_agents, dtype={agents_secteur_column: str, agents_nom_column: str, agents_prenom_column: str})
        df_sir = pd.read_excel(file_sir, sheet_name=sheet_sir, dtype={sir_codeHelios_column: str, sir_libelle_sir_column:str})
        df_rhExtract = pd.read_excel(file_rhExtract, sheet_name=sheet_rhExtract, dtype={rhExtract_nom_column: str, rhExtract_prenom_column:str, rhExtract_codeHelios_column:str, rhExtract_libelle_sir_column:str, rhExtract_endDate_column:str, rhExtract_isDisabled_column:str})

        try:
            theorical = file_merge(df_agents, df_sir, agents_secteur_column, agents_nom_column, agents_prenom_column, sir_codeHelios_column, sir_libelle_sir_column) 
            actual = file_edit(df_rhExtract, rhExtract_nom_column, rhExtract_prenom_column, rhExtract_codeHelios_column, rhExtract_libelle_sir_column, rhExtract_endDate_column, rhExtract_isDisabled_column)
            compared = compare(theorical, actual)
            result = merge_infos(compared, theorical, actual, rhExtract_isDisabled_column)

            output = os.path.join(download_folder, "Analyse_RDV.xlsx")
            create_excel(result, output, table_name='Status_Suivis_SIR')
            open_folder(output)
        except Exception as e:
            messagebox.showerror("Erreur", f"Une erreur est survenue lors du processus :\n{e}")
        
        return

    # Interface
    root = tk.Tk()
    root.title("Suivis des SIR")
    root.configure(bg="#f4f4f4")
    root.resizable(False, False)

    style = ttk.Style()
    style.configure("TButton", padding=6)
    style.configure("TLabel", background="#f4f4f4", font=("Segoe UI", 10))
    style.configure("TEntry", padding=4)

    # Frame fichiers -----------------
    frame_files = ttk.LabelFrame(root, text="1. Sélection des fichiers", padding=10)
    frame_files.grid(row=0, column=0, columnspan=4, padx=10, pady=10, sticky="ew")

    ttk.Label(frame_files, text="Fichier Agents").grid(row=0, column=0, sticky="w")
    ttk.Label(frame_files, text="Fichier SIR").grid(row=1, column=0, sticky="w")
    ttk.Label(frame_files, text="Fichier extrait RH").grid(row=2, column=0, sticky="w")

    entry_agents = ttk.Entry(frame_files, width=50)
    entry_agents.grid(row=0, column=1, padx=5, pady=5)
    entry_sir = ttk.Entry(frame_files, width=50)
    entry_sir.grid(row=1, column=1, padx=5, pady=5)
    entry_rhExtract = ttk.Entry(frame_files, width=50)
    entry_rhExtract.grid(row=2, column=1, padx=5, pady=5)

    ttk.Button(frame_files, text="Parcourir",
        command=lambda: choose_file(entry_agents, combo_sheets_agents, update_columns_agents)).grid(row=0, column=2, padx=5)
    ttk.Button(frame_files, text="Parcourir",
        command=lambda: choose_file(entry_sir, combo_sheets_sir, update_columns_sir)).grid(row=1, column=2, padx=5)
    ttk.Button(frame_files, text="Parcourir",
        command=lambda: choose_file(entry_rhExtract, combo_sheets_rhExtract, update_columns_rhExtract)).grid(row=2, column=2, padx=5)

    # Frame feuilles ----------------
    frame_sheets = ttk.LabelFrame(root, text="2. Sélection des feuilles Excel", padding=10)
    frame_sheets.grid(row=1, column=0, columnspan=4, padx=10, pady=10, sticky="ew")

    ttk.Label(frame_sheets, text="Feuille Agents").grid(row=0, column=0, sticky="w")
    ttk.Label(frame_sheets, text="Feuille SIR").grid(row=1, column=0, sticky="w")
    ttk.Label(frame_sheets, text="Feuille extrait RH").grid(row=2, column=0, sticky="w")    

    combo_sheets_agents = ttk.Combobox(frame_sheets, width=30)
    combo_sheets_sir = ttk.Combobox(frame_sheets, width=30)
    combo_sheets_rhExtract = ttk.Combobox(frame_sheets, width=30)
    combo_sheets_agents.grid(row=0, column=1, padx=5, pady=5)
    combo_sheets_sir.grid(row=1, column=1, padx=5, pady=5)
    combo_sheets_rhExtract.grid(row=2, column=1, padx=5, pady=5)

    # Update columns when changing of sheet
    combo_sheets_agents.bind("<<ComboboxSelected>>", lambda e: update_columns_agents(entry_agents.get(), combo_sheets_agents.get()))
    combo_sheets_sir.bind("<<ComboboxSelected>>", lambda e: update_columns_sir(entry_sir.get(), combo_sheets_sir.get()))
    combo_sheets_rhExtract.bind("<<ComboboxSelected>>", lambda e: update_columns_rhExtract(entry_rhExtract.get(), combo_sheets_rhExtract.get()))

    # Frame colonnes ----------------------
    frame_columns = ttk.LabelFrame(root, text="3. Sélection des colonnes", padding=10)
    frame_columns.grid(row=2, column=0, columnspan=4, padx=10, pady=10, sticky="w")

    frame_columns_agents = ttk.LabelFrame(frame_columns, text="Liste Agents", padding=10)
    frame_columns_sir = ttk.LabelFrame(frame_columns, text="Liste SIR", padding=10)
    frame_columns_rhExtract = ttk.LabelFrame(frame_columns, text="Export RH", padding=10)
    frame_columns_agents.grid(row=0, column=0, padx=10, pady=10, sticky="nw")
    frame_columns_sir.grid(row=0, column=1, padx=10, pady=10, sticky="nw")
    frame_columns_rhExtract.grid(row=0, column=2, padx=10, pady=10, sticky="nw")

    ttk.Label(frame_columns_agents, text="Nom").grid(row=0, column=0)
    ttk.Label(frame_columns_agents, text="Prénom").grid(row=1, column=0)
    ttk.Label(frame_columns_agents, text="Secteur").grid(row=2, column=0)
    combo_agents_nom = ttk.Combobox(frame_columns_agents)
    combo_agents_nom.grid(row=0, column=1, padx=5, pady=5)
    combo_agents_prenom = ttk.Combobox(frame_columns_agents)
    combo_agents_prenom.grid(row=1, column=1, padx=5, pady=5)
    combo_agents_secteur = ttk.Combobox(frame_columns_agents)
    combo_agents_secteur.grid(row=2, column=1, padx=5, pady=5)

    ttk.Label(frame_columns_sir, text="Code Helios").grid(row=0, column=0)
    ttk.Label(frame_columns_sir, text="Libellé SIR").grid(row=1, column=0)
    combo_sir_codeHelios = ttk.Combobox(frame_columns_sir)
    combo_sir_codeHelios.grid(row=0, column=1, padx=5, pady=5)
    combo_sir_libelle_sir = ttk.Combobox(frame_columns_sir)
    combo_sir_libelle_sir.grid(row=1, column=1, padx=5, pady=5)

    ttk.Label(frame_columns_rhExtract, text="Nom").grid(row=0, column=0)
    ttk.Label(frame_columns_rhExtract, text="Prénom").grid(row=1, column=0)
    ttk.Label(frame_columns_rhExtract, text="Libellé SIR").grid(row=2, column=0)
    ttk.Label(frame_columns_rhExtract, text="Code Helios").grid(row=3, column=0)
    ttk.Label(frame_columns_rhExtract, text="Date de fin SMR").grid(row=4, column=0)
    ttk.Label(frame_columns_rhExtract, text="Travailleur handicapé").grid(row=5, column=0)
    combo_rhExtract_nom = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_nom.grid(row=0, column=1, padx=5, pady=5)
    combo_rhExtract_prenom = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_prenom.grid(row=1, column=1, padx=5, pady=5)
    combo_rhExtract_libelle_sir = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_libelle_sir.grid(row=2, column=1, padx=5, pady=5)
    combo_rhExtract_codeHelios = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_codeHelios.grid(row=3, column=1, padx=5, pady=5)
    combo_rhExtract_endDate = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_endDate.grid(row=4, column=1, padx=5, pady=5)
    combo_rhExtract_isDisabled = ttk.Combobox(frame_columns_rhExtract)
    combo_rhExtract_isDisabled.grid(row=5, column=1, padx=5, pady=5)

    # Frame actions  ------------------
    frame_actions = ttk.LabelFrame(root, text="5. Paramètres & Lancement", padding=10)
    frame_actions.grid(row=3, column=0, columnspan=4, padx=10, pady=10, sticky="ew")

    download_entry = ttk.Entry(frame_actions, width=50)
    download_entry.insert(0, os.path.join(os.path.expanduser("~"), "Downloads"))

    ttk.Label(frame_actions, text="Dossier de téléchargement").grid(row=0, column=0, sticky="w")
    
    download_entry.grid(row=0, column=1, padx=5, pady=5)
    ttk.Button(frame_actions, text="Parcourir", command=choose_folder).grid(row=0, column=2, padx=5)

    ttk.Button(frame_actions, text="Lancer l’analyse", command=process).grid(row=1, column=1, pady=20, sticky='e')
    ttk.Button(frame_actions, text="Quitter", command=root.quit).grid(row=1, column=2, pady=20, sticky="w")

    
    # process()

    # Ajustment
    root.update()
    root.minsize(root.winfo_width(), root.winfo_height())

    def center_app():
        root.update_idletasks()
        width, height = root.winfo_width(), root.winfo_height()
        screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
        x, y = (screen_w-width)//2, (screen_h-height)//2
        root.geometry(f"{width}x{height}+{x}+{y}")

    center_app()
    root.mainloop()

if __name__ == "__main__":
    app()