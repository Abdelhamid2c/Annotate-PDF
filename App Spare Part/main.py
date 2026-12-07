import os
import re
import fitz  # PyMuPDF
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image
import threading
import numpy as np
import itertools
import concurrent.futures


#add messagebox to show some rules we need SN1 and SN2
messagebox.showinfo("Règles", "Nous avons besoin de SN1 et SN2 pour annoter le PDF. Si vous n'avez pas ces informations, veuillez les entrer manuellement.")


# def find_matching_combinations(df_data, target_row, pn_columns):
#     """
#     Trouve les combinaisons de lignes dans df_data dont la somme pour les colonnes pn_columns 
#     est égale aux valeurs dans target_row
    
#     Args:
#         df_data: DataFrame contenant les données à combiner
#         target_row: Série ou ligne de DataFrame contenant les valeurs cibles à égaler
#         pn_columns: Liste des colonnes à considérer pour la comparaison
        
#     Returns:
#         Liste des combinaisons d'indices dont la somme correspond à la cible
#     """
#     matching_combinations = []
#     target_values = target_row[pn_columns].values.flatten()
    
#     # Tester toutes les combinaisons possibles de 1 à n lignes
#     for r in range(1, len(df_data) + 1):
        
#         for indices in itertools.combinations(df_data.index, r):
#             # Sélectionner les lignes de la combinaison actuelle
#             selected_rows = df_data.loc[list(indices), pn_columns]
            
#             # Calculer la somme des valeurs pour ces lignes
#             sum_values = selected_rows.sum().values
            
#             # Vérifier si la somme correspond à la cible
#             if np.array_equal(sum_values, target_values):
#                 matching_combinations.append(indices)
    
#     return matching_combinations

def find_matching_combinations(df_data, target_row, pn_columns):
    """
    Version optimisée pour trouver les combinaisons de lignes dans df_data dont la somme
    pour les colonnes pn_columns est égale aux valeurs dans target_row.
    
    Args:
        df_data: DataFrame contenant les données à combiner
        target_row: Série ou ligne de DataFrame contenant les valeurs cibles à égaler
        pn_columns: Liste des colonnes à considérer pour la comparaison
        
    Returns:
        Liste des combinaisons d'indices dont la somme correspond à la cible
    """
    matching_combinations = []
    target_values = target_row[pn_columns].values.flatten()
    
    # Optimisation 1: Vérifier s'il y a des valeurs dans la cible
    if np.sum(target_values) == 0:
        return matching_combinations
    
    # Convertir les données en un format plus efficace pour les calculs
    data_matrix = df_data[pn_columns].values
    
    # Optimisation 2: Early termination si la somme de toutes les lignes ne peut pas atteindre la cible
    sum_all_rows = np.sum(data_matrix, axis=0)
    if np.any(sum_all_rows < target_values):  # Si certaines colonnes ne peuvent pas atteindre la cible
        return matching_combinations
        
    # Optimisation 3: Filtrage préliminaire - éliminer les lignes qui ne peuvent pas contribuer à la solution
    useful_rows = []
    useful_indices = []
    
    for idx, row in enumerate(data_matrix):
        # Si la ligne a des valeurs positives là où target a des valeurs positives, elle peut être utile
        if not np.any((row > 0) & (target_values == 0)):  # Pas de 1 là où target a 0
            useful_rows.append(row)
            useful_indices.append(df_data.index[idx])
    
    # Si aucune ligne utile trouvée, retourner vide
    if not useful_rows:
        return matching_combinations
        
    # Convertir en array numpy pour des calculs plus rapides
    useful_rows = np.array(useful_rows)
    n = len(useful_rows)
    
    # Optimisation 4: Limiter la taille maximale des combinaisons en fonction de la somme cible
    max_elements_needed = min(n, sum(target_values) + 1)
    
    # Optimisation 5: Vérifier d'abord les solutions simples (une seule ligne correspondante)
    for i in range(n):
        if np.array_equal(useful_rows[i], target_values):
            matching_combinations.append((useful_indices[i],))
            return matching_combinations  # Solution la plus simple trouvée, on peut s'arrêter ici
    
    # Si nous avons de nombreuses lignes à combiner, utiliser une approche plus efficace
    if n > 20:  # Seuil arbitraire, à ajuster selon vos données
        return find_matching_combinations_large_dataset(useful_rows, useful_indices, target_values, max_elements_needed)
    
    # Pour des ensembles plus petits, utiliser l'approche par masque binaire (plus lisible)
    # Optimisation 6: Utiliser la représentation binaire pour générer efficacement toutes les combinaisons
    for r in range(2, max_elements_needed + 1):  # On a déjà vérifié r=1 plus haut
        # Générer toutes les combinaisons de r éléments parmi n
        for combo in itertools.combinations(range(n), r):
            # Sélectionner les lignes et calculer la somme
            sum_values = np.sum(useful_rows[list(combo)], axis=0)
            
            # Vérifier si la somme correspond à la cible
            if np.array_equal(sum_values, target_values):
                # Récupérer les indices originaux correspondant à cette combinaison
                selected_indices = tuple(useful_indices[i] for i in combo)
                matching_combinations.append(selected_indices)
                return matching_combinations  # Retourner dès la première correspondance
    
    return matching_combinations

def find_matching_combinations_large_dataset(useful_rows, useful_indices, target_values, max_elements_needed):
    """
    Version optimisée pour les grands ensembles de données, utilisant une approche heuristique.
    """
    matching_combinations = []
    n = len(useful_rows)
    
    # Approche par programmation dynamique simplifiée pour les grands ensembles
    # On commence par les lignes les plus proches de la cible
    rows_importance = np.sum(useful_rows * target_values, axis=1)
    sorted_indices = np.argsort(-rows_importance)  # Tri par importance décroissante
    
    # Réorganiser les données selon l'importance
    sorted_rows = useful_rows[sorted_indices]
    sorted_original_indices = [useful_indices[i] for i in sorted_indices]
    
    # Approche gloutonne: essayer d'abord les lignes les plus importantes
    remaining_target = target_values.copy()
    current_selection = []
    
    # Première passe: essayer d'ajouter des lignes de manière gloutonne
    for i in range(n):
        row = sorted_rows[i]
        # Si cette ligne peut contribuer à la solution sans dépasser la cible
        if np.all((remaining_target - row) >= 0):
            remaining_target -= row
            current_selection.append(i)
            
            # Si nous avons atteint la cible
            if np.sum(remaining_target) == 0:
                selected_indices = tuple(sorted_original_indices[j] for j in current_selection)
                matching_combinations.append(selected_indices)
                return matching_combinations
    
    # Si l'approche gloutonne n'a pas fonctionné, essayer avec des combinaisons plus petites
    for r in range(2, min(10, max_elements_needed) + 1):  # Limiter à 10 éléments pour performance
        for combo in itertools.combinations(range(min(20, n)), r):  # Limiter aux 20 premières lignes
            sum_values = np.sum(sorted_rows[list(combo)], axis=0)
            if np.array_equal(sum_values, target_values):
                selected_indices = tuple(sorted_original_indices[i] for i in combo)
                matching_combinations.append(selected_indices)
                return matching_combinations
    
    # Si aucune solution trouvée avec l'heuristique, revenir à une recherche plus exhaustive
    # mais avec un ensemble réduit aux lignes les plus importantes
    max_rows_to_check = min(15, n)  # Limiter à 15 lignes pour performance
    for r in range(2, min(5, max_elements_needed) + 1):
        for combo in itertools.combinations(range(max_rows_to_check), r):
            sum_values = np.sum(sorted_rows[list(combo)], axis=0)
            if np.array_equal(sum_values, target_values):
                selected_indices = tuple(sorted_original_indices[i] for i in combo)
                matching_combinations.append(selected_indices)
                return matching_combinations
    
    return matching_combinations


def get_idx(df_data,df2, PN_columns):
    indices_valides = []
    for idx in df2.index:
        target = df2.loc[idx, PN_columns].values
        for r in range(1, len(df_data) + 1):  
            for indices in itertools.combinations(df_data.index, r):
                pene = df_data.loc[list(indices)][PN_columns].values
                sum_pene = np.sum(pene, axis = 0)
                if np.array_equal(sum_pene, target):
                    
                    indices_valides.append((idx,indices))

    return indices_valides

sn_grp = "Sup Grp"
class YazakiPDFAnnotator(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        # Configuration de la fenêtre
        self.title("Process Drawing - Ahmed")
        self.geometry("800x600")
        self.minsize(600, 500)
        ctk.set_appearance_mode("System")  # Modes: "System" (default), "Dark", "Light"
        ctk.set_default_color_theme("green")  # Thèmes: "blue" (default), "green", "dark-blue"
        
        # Variables pour stocker les chemins des fichiers
        self.excel_path = None
        self.pdf_path = None
        self.sheet_name = None
        self.output_path = None
        
        # Variables pour les colonnes par défaut
        self.circuit_column = "Wire Internal Name"
        self.sn_column = "SN1"
        
        # Créer l'UI
        self.create_ui()
    
    def create_ui(self):
        # Frame principal
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Logo Yazaki
        try:
            logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "yazaki_logo.png")
            if os.path.exists(logo_path):
                logo_image = ctk.CTkImage(Image.open(logo_path), size=(200, 100))
                logo_label = ctk.CTkLabel(self.main_frame, image=logo_image, text="")
                logo_label.pack(pady=(0, 20))
            else:
                # Afficher un texte si l'image n'existe pas
                logo_text = ctk.CTkLabel(self.main_frame, text="YAZAKI", font=ctk.CTkFont(size=36, weight="bold"))
                logo_text.pack(pady=(0, 20))
        except Exception as e:
            print(f"Erreur lors du chargement du logo: {e}")
            logo_text = ctk.CTkLabel(self.main_frame, text="YAZAKI", font=ctk.CTkFont(size=36, weight="bold"))
            logo_text.pack(pady=(0, 20))
        
        # Titre
        title = ctk.CTkLabel(self.main_frame, text="", 
                            font=ctk.CTkFont(size=20, weight="bold"))
        title.pack(pady=(0, 20))
        
        # Section Excel
        excel_frame = ctk.CTkFrame(self.main_frame)
        excel_frame.pack(fill="x", padx=10, pady=(10, 5))
        
        excel_label = ctk.CTkLabel(excel_frame, text="1. Sélectionner le fichier Excel:")
        excel_label.pack(anchor="w", padx=10, pady=(10, 5))
        
        excel_path_frame = ctk.CTkFrame(excel_frame)
        excel_path_frame.pack(fill="x", padx=10, pady=5)
        
        self.excel_path_var = ctk.StringVar()
        excel_path_entry = ctk.CTkEntry(excel_path_frame, textvariable=self.excel_path_var, width=500)
        excel_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        excel_browse_btn = ctk.CTkButton(excel_path_frame, text="Parcourir", command=self.browse_excel)
        excel_browse_btn.pack(side="right")
        
        # Champ pour le nom de la feuille Excel
        sheet_frame = ctk.CTkFrame(excel_frame)
        sheet_frame.pack(fill="x", padx=10, pady=(5, 10))
        
        sheet_label = ctk.CTkLabel(sheet_frame, text="Nom de la feuille (laisser vide pour la première):")
        sheet_label.pack(side="left", padx=(0, 10))
        
        self.sheet_var = ctk.StringVar()
        sheet_entry = ctk.CTkEntry(sheet_frame, textvariable=self.sheet_var, width=200)
        sheet_entry.pack(side="left", fill="x", expand=True)
        
        #last letter of PN
        PN_let_label = ctk.CTkLabel(sheet_frame, text="La dérnière Lettre de PN :")
        PN_let_label.pack(side="left", padx=(0, 10))
        
        self.PN_let_var = ctk.StringVar()
        PN_let_entry = ctk.CTkEntry(sheet_frame, textvariable=self.PN_let_var, width=200)
        PN_let_entry.pack(side="left", fill="x", expand=True)
        
        # Section PDF
        pdf_frame = ctk.CTkFrame(self.main_frame)
        pdf_frame.pack(fill="x", padx=10, pady=(15, 5))
        
        pdf_label = ctk.CTkLabel(pdf_frame, text="2. Sélectionner le fichier PDF à annoter:")
        pdf_label.pack(anchor="w", padx=10, pady=(10, 5))
        
        pdf_path_frame = ctk.CTkFrame(pdf_frame)
        pdf_path_frame.pack(fill="x", padx=10, pady=5)
        
        self.pdf_path_var = ctk.StringVar()
        pdf_path_entry = ctk.CTkEntry(pdf_path_frame, textvariable=self.pdf_path_var, width=500)
        pdf_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        pdf_browse_btn = ctk.CTkButton(pdf_path_frame, text="Parcourir", command=self.browse_pdf)
        pdf_browse_btn.pack(side="right")
        
        # Bouton de traitement
        process_frame = ctk.CTkFrame(self.main_frame)
        process_frame.pack(fill="x", pady=20)
        
        self.process_btn = ctk.CTkButton(
            process_frame, 
            text="Traiter le fichier", 
            font=ctk.CTkFont(size=16, weight="bold"),
            height=50,
            command=self.process_file
        )
        self.process_btn.pack(pady=10)
        
        # Zone de log
        log_frame = ctk.CTkFrame(self.main_frame)
        log_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        log_label = ctk.CTkLabel(log_frame, text="Journal d'exécution:")
        log_label.pack(anchor="w", padx=10, pady=(10, 0))
        
        self.log_text = ctk.CTkTextbox(log_frame)
        self.log_text.pack(fill="both", expand=True, padx=10, pady=10)
    
    def log(self, message):
        """Ajouter un message au journal"""
        self.log_text.insert("end", f"{message}\n")
        self.log_text.see("end")  # Faire défiler pour voir la dernière ligne
        self.update_idletasks()  # Mettre à jour l'interface
    
    def browse_excel(self):
        """Ouvrir une boîte de dialogue pour sélectionner un fichier Excel"""
        filetypes = [("Fichiers Excel", "*.xlsx *.xls")]
        file_path = filedialog.askopenfilename(filetypes=filetypes)
        if file_path:
            self.excel_path = file_path
            self.excel_path_var.set(file_path)
            self.log(f"Fichier Excel sélectionné: {file_path}")
    
    def browse_pdf(self):
        """Ouvrir une boîte de dialogue pour sélectionner un fichier PDF"""
        filetypes = [("Fichiers PDF", "*.pdf")]
        file_path = filedialog.askopenfilename(filetypes=filetypes)
        if file_path:
            self.pdf_path = file_path
            self.pdf_path_var.set(file_path)
            # Créer également le chemin de sortie par défaut
            base_name = os.path.splitext(file_path)[0]
            self.output_path = f"{base_name}_avec_SN_FILS.pdf"
            self.log(f"Fichier PDF sélectionné: {file_path}")
            self.log(f"Fichier de sortie: {self.output_path}")
    
    def process_file(self):
        """Traiter le fichier PDF avec les données Excel"""
        # Vérifier si les fichiers ont été sélectionnés
        if not self.excel_path:
            messagebox.showerror("Erreur", "Veuillez sélectionner un fichier Excel.")
            return
        
        if not self.pdf_path:
            messagebox.showerror("Erreur", "Veuillez sélectionner un fichier PDF.")
            return
        
        # Récupérer le nom de la feuille
        self.sheet_name = self.sheet_var.get().strip() or None
        self.PN_let = self.PN_let_var.get().strip() or None
        
        # Désactiver le bouton pendant le traitement
        self.process_btn.configure(state="disabled", text="Traitement en cours...")
        
        # Lancer le traitement dans un thread séparé pour ne pas bloquer l'UI
        threading.Thread(target=self.run_processing).start()
    
    def run_processing(self):
        """Exécuter le traitement dans un thread séparé"""
        try:
            self.log("Démarrage du traitement...")
            self.log(f"Extraction des numéros de circuit du fichier {self.pdf_path}...")
            
            # Extraire les numéros de circuit
            circuit_info = extract_circuit_numbers(self.pdf_path, self.PN_let)
            self.log(f"{len(circuit_info)} numéros de circuit trouvés.")
            
            self.log(f"Recherche des correspondances dans {self.excel_path}...")
            
            # Correspondre avec Excel
            matched_info = match_with_excel(
                circuit_info, 
                self.excel_path, 
                self.circuit_column, 
                self.sn_column,
                sheet_name=self.sheet_name,
                PN_let=self.PN_let
            )
            
            self.log(f"Ajout des annotations au PDF...")
            
            # Ajouter les annotations
            add_annotations_to_pdf(self.pdf_path, self.output_path, matched_info)
            
            self.log("Traitement terminé avec succès!")
            self.log(f"Résultat enregistré dans: {self.output_path}")
            
            # Proposer d'ouvrir le fichier résultat
            if messagebox.askyesno("Traitement terminé", f"Le fichier a été enregistré dans:\n{self.output_path}\n\nVoulez-vous l'ouvrir maintenant?"):
                try:
                    os.startfile(self.output_path)  # Windows
                except:
                    try:
                        import subprocess
                        subprocess.Popen(['xdg-open', self.output_path])  # Linux
                    except:
                        try:
                            import subprocess
                            subprocess.Popen(['open', self.output_path])  # macOS
                        except:
                            messagebox.showinfo("Information", "Impossible d'ouvrir le fichier automatiquement. Veuillez l'ouvrir manuellement.")
            
        except Exception as e:
            self.log(f"Erreur lors du traitement: {str(e)}")
            messagebox.showerror("Erreur", f"Une erreur s'est produite: {str(e)}")
        
        finally:
            # Réactiver le bouton
            self.process_btn.configure(state="normal", text="Traiter le fichier")

# Fonctions de traitement (reprises du code original)
def extract_circuit_numbers(pdf_path, PN_let):
    """
    Extraire tous les numéros de circuit du PDF avec traitement parallèle des pages
    """
    first_keys = set()
    circuit_info = []
    
    # Ouvrir le PDF avec PyMuPDF
    doc = fitz.open(pdf_path)
    total_pages = len(doc)
    
    # Fonction pour traiter une page individuellement
    def process_page(page_num):
        page_circuits = []
        page = doc[page_num]
        text = page.get_text()
        rotation = page.rotation
        
        # Obtenir les dimensions de la page
        page_width = page.rect.width
        page_height = page.rect.height
        
        # Extraire tous les part numbers (numéros suivis d'une lettre majuscule)
        part_numbers = []
        # print(f"----------------------- {PN_let}")
        # return
        if PN_let:
            print(f"PN_let: {PN_let}")
            # pattern = rf"\b\d+{PN_let}\b"
            pattern = rf"\b\d+[A-Za-z]*\d+{PN_let.strip()}\b"
            print(f"Pattern ......... {pattern}")
        else:
            # pattern = r'\b\d+[A-Za-z]?\b'
            pattern = r'\b\d+[A-Za-z]*\d+[A-Za-z]\b'
        # print(text)
       
        for part_match in re.finditer(pattern, text):
            part_number = part_match.group(0)
            part_numbers.append(part_number)
        # print(f"part_numbers: {part_numbers}")
        # print(".....................")
        
        particular_Circuit = {}
        for match in re.finditer(r'/(W\d{4})', text):
            if match.group(1):
                circuit_num = match.group(1)
                match_text = match.group(0)
                particular_Circuit[match.group(1)] = match.group(0)

        # print(particular_Circuit)
        
        first_keys.add(list(particular_Circuit.keys())[0])
        # print(first_keys) (\d+)/W(\d+)'
        # print(text)
        # exit(0)
        for match in re.finditer(r"/(W\d{4})", text):
            if match.group(1) in particular_Circuit:
                circuit_num = int(match.group(1)[1:])
                print(f"Found circuit number: {circuit_num} on page {page_num + 1}")
                match_text = particular_Circuit[match.group(1)]
                # print(match_text)
                
                # Find ALL occurrences of this text, not just the first one
                text_instances = page.search_for(match_text)
                
                # Process each occurrence separately
                for position in text_instances:
                    x0, y0, x1, y1 = position
                    
                    # Déterminer si le circuit est sur la moitié gauche ou droite de la page
                    is_left_side = (x0 + x1) / 2 < page_width / 2
                    
                    page_circuits.append({
                        'page_num': page_num,
                        'circuit_number': circuit_num,
                        'match_text': match_text,
                        'rect': position,
                        'rotation': rotation,
                        'is_left_side': is_left_side,
                        'page_width': page_width,
                        'page_height': page_height,
                        'part_numbers': part_numbers,
                        'first_keys': first_keys
                    })
        # print(all_wires)
        return page_circuits
        # return exit(0)
    
    # Traiter les pages en parallèle
    with concurrent.futures.ThreadPoolExecutor(max_workers=None) as executor:
        # Soumettre toutes les pages au pool de threads
        futures = [executor.submit(process_page, page_num) for page_num in range(total_pages)]
        
        # Collecter les résultats
        for future in concurrent.futures.as_completed(futures):
            try:
                page_results = future.result()
                circuit_info.extend(page_results)
            except Exception as e:
                print(f"Erreur lors du traitement d'une page: {e}")
    
    doc.close()
    return circuit_info

def match_with_excel(circuit_info, excel_path, circuit_col='Wire Internal Name', sn_col='SN1', sheet_name=None, PN_let=None):
    """
    Correspondre les numéros de circuit avec le fichier Excel, en utilisant les part numbers si disponibles
    avec traitement en parallèle pour améliorer les performances
    """
    import itertools
    
    # Lire le fichier Excel
    try:
        # Si sheet_name est None, pandas retourne toutes les feuilles dans un dictionnaire
        # Dans ce cas, on prend la première feuille
        excel_data = pd.read_excel(excel_path)
        print(excel_data)
        print(f"Shape of  excel data: {excel_data.shape}")
        
        #add erreur if SN1 or SN2 or circuit_col  not in excel_data.columns
        if sn_col not in excel_data.columns or circuit_col not in excel_data.columns or "SN2" not in excel_data.columns:
            raise ValueError(f"SN1 ou SN2 ou Wire Customer Name non trouvé dans le fichier Excel")
        
        if circuit_col in excel_data.columns and sn_col in excel_data.columns:
            print(f"Circuit col: {circuit_col}")
        # Vérifier si le résultat est un dictionnaire (cas où sheet_name=None)
        if isinstance(excel_data, dict):
            if not excel_data:  # Vérifier si le dictionnaire est vide
                raise ValueError("Le fichier Excel ne contient aucune feuille")
            
            # Utiliser la première feuille si sheet_name est None
            sheet_name = list(excel_data.keys())[0]
            df = excel_data[sheet_name]
            print(f"Utilisation de la première feuille: '{sheet_name}'")
        else:
            # Si excel_data est déjà un DataFrame, l'utiliser directement
            df = excel_data
            
    except ValueError as e:
        # Si le nom de feuille spécifié n'existe pas
        if "No sheet named" in str(e):
            # Afficher les noms de feuilles disponibles
            xls = pd.ExcelFile(excel_path)
            available_sheets = xls.sheet_names
            raise ValueError(f"Feuille '{sheet_name}' non trouvée. Feuilles disponibles: {', '.join(available_sheets)}")
        else:
            raise e
    
    # Nettoyer les noms de colonnes (enlever tout ce qui suit ":")
    df.columns = [str(col).split(':')[0] for col in df.columns]
    
    # Convertir la colonne de numéro de circuit en type numérique si nécessaire
    if circuit_col in df.columns and df[circuit_col].dtype != 'int64':
        df[circuit_col] = pd.to_numeric(df[circuit_col], errors='coerce')
    all_pn_columns = []
    # Identifier les colonnes de part numbers
    if PN_let:
        # pattern = rf"\b\d+{PN_let}\b$"
        print(f"PN lettre : {PN_let}")
        pattern = rf"\b\d+[A-Za-z]*\d+{PN_let.strip()}\b"
        # print(pattern)
        all_pn_columns = df.columns[df.columns.str.contains(pattern)].tolist()
    else:
        # all_pn_columns = df.columns[df.columns.str.contains(r'\b^\d+[A-Za-z]?\b$')].tolist()
        
        all_pn_columns = df.columns[df.columns.str.contains(r'\b\d+[A-Za-z]*\d+[A-Za-z]\b')].tolist()
    df[all_pn_columns] = df[all_pn_columns].replace('X', 1)
    df[all_pn_columns] = df[all_pn_columns].apply(pd.to_numeric, errors='coerce').fillna(0).astype(int)
    print(f"all pn dans df : {all_pn_columns}")

    # Fonction pour traiter un circuit individuellement
    def process_circuit(entry):
        # print("process circuit")
        try:
            # print('..')
            circuit_num = int(entry['circuit_number'])
            part_numbers = entry.get('part_numbers', [])
            first_keys = entry.get('first_keys', [])
            
            # columns_to_keep = ['Wire Internal Name', 'SN1', 'SN2'] + part_numbers
            # print(f"Columns to keep : {columns_to_keep}")
            df_data = df[df['Wire Internal Name'] == circuit_num]
            # df_data = df_data[columns_to_keep]
            
            
            
            if df_data.empty:
                print(f"No data found for circuit number: {circuit_num}")
                entry['sn_fils_simple'] = "Circuit non trouvé"
                entry['sn_group'] = ""
                return entry
            
            print(f"all_pn_columns.......: {part_numbers}")
            exits = []
            for pn in all_pn_columns:
                if pn in part_numbers:
                    exits.append(1)
                else:
                    exits.append(0)
            df2 = pd.DataFrame(np.array([exits]), columns=all_pn_columns)
            target = df2.iloc[0]
            
            indices = find_matching_combinations(df_data, target, all_pn_columns)
            # print(f"indices: {indices} --- all_pn_columns: {all_pn_columns} --- pn_columns: {part_numbers}")
            # print(f"{part_numbers}")
            # if str(circuit_num) in first_keys:
            #     print(f"SN2 diyalo-- {circuit_num} --- {first_keys}")
            # print(f"{circuit_num} --- {first_keys}")
            if len(indices) == 0:
                entry['sn_group'] = ""
                entry['sn_fils_simple'] = str(df_data.iloc[0][sn_col])
            else:
                # if sn_grp in df.columns and pd.notna(df_data.loc[indices[0][0]][sn_grp]) and str(df_data.loc[indices[0][0]][sn_grp]).strip() and str(df_data.loc[indices[0][0]][sn_grp]).lower() != "nan":
                #     for idx_combo in indices:
                #         sg_values = []    
                #         if isinstance(idx_combo, tuple) and len(idx_combo) > 1:
                #             # For index combinations like (201, 262, 341, 364)
                #             for idx in idx_combo:
                #                 if isinstance(idx, (int, np.integer)):
                #                     sg_values.append(str(df_data.loc[idx][sn_grp]))
                #                     if str(circuit_num) in first_keys:
                #                         entry['sn_fils_simple'] = str(df_data.loc[idx]["SN2"])
                #                     else :
                #                         entry['sn_fils_simple'] = str(df_data.loc[idx][sn_col])
                #         else:
                #             # For single indices like (65)
                #             if isinstance(idx_combo, (int, np.integer)):
                #                 sg_values.append(str(df_data.loc[idx_combo][sn_grp]))
                                
                #                 if str(circuit_num) in first_keys:
                #                         entry['sn_fils_simple'] = str(df_data.loc[idx_combo]["SN2"])
                #                 else :
                #                         entry['sn_fils_simple'] = str(df_data.loc[idx_combo][sn_col])
                #             elif isinstance(idx_combo, tuple) and len(idx_combo) == 1:
                #                 sg_values.append(str(df_data.loc[idx_combo[0]][sn_grp]))
                #                 if str(circuit_num) in first_keys:
                #                     entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]]["SN2"])
                #                 else :
                #                     entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]][sn_col])
                        
                #         # Join all SN values with newlines
                #         entry['sn_group'] = "\n".join(sg_values)
                # if 'SN2' in df.columns and pd.notna(df_data.loc[indices[0][0]]['SN2']) and str(df_data.loc[indices[0][0]]["SN2"]).strip() and str(df_data.loc[indices[0][0]]["SN2"]).lower() != "nan":
                if 'SN2' in df.columns :
                    for idx_combo in indices:
                        sg_values = []    
                        if isinstance(idx_combo, tuple) and len(idx_combo) > 1:
                            # For index combinations like (201, 262, 341, 364)
                            for idx in idx_combo:
                                if isinstance(idx, (int, np.integer)):
                                    sg_values.append(str(df_data.loc[idx]['SN2']))
                                    entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]][sn_col])
                                    # if False :#str(circuit_num) in first_keys:
                                        
                                    #     entry['sn_fils_simple'] = str(df_data.loc[idx]["SN2"])
                                    # else :
                                    #     entry['sn_fils_simple'] = str(df_data.loc[idx][sn_col])
                        else:
                            # For single indices like (65)
                            if isinstance(idx_combo, (int, np.integer)):
                                sg_values.append(str(df_data.loc[idx_combo]['SN2']))
                                entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]][sn_col])
                                
                                # if False:#str(circuit_num) in first_keys:
                                #     entry['sn_fils_simple'] = str(df_data.loc[idx_combo]["SN2"])
                                # else :
                                #     entry['sn_fils_simple'] = str(df_data.loc[idx_combo][sn_col])
                            elif isinstance(idx_combo, tuple) and len(idx_combo) == 1:
                                sg_values.append(str(df_data.loc[idx_combo[0]]['SN2']))
                                entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]][sn_col])
                                # if str(circuit_num) :
                                #     entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]]["SN2"])
                                # else :
                                #     entry['sn_fils_simple'] = str(df_data.loc[idx_combo[0]][sn_col])
                        
                        # Join all SN values with newlines
                        entry['sn_group'] = "\n".join(sg_values)
                        print(f"entry['sn_group']: {sg_values}")
                else: 
                    entry['sn_fils_simple'] = "Non trouvé"
                
        except (ValueError, TypeError) as e:
            # Si le circuit_number n'est pas convertible en entier
            entry['sn_fils_simple'] = f"Erreur de format: {str(e)}"
            entry['sn_group'] = ""
        
        return entry
    
    # Traiter les circuits en parallèle avec un pool de threads
    # Utiliser max_workers=None pour laisser ThreadPoolExecutor décider du nombre optimal
    with concurrent.futures.ThreadPoolExecutor(max_workers=None) as executor:
        # Soumettre tous les circuits au pool de threads et attendre les résultats
        results = list(executor.map(process_circuit, circuit_info))
    
    return results

def add_annotations_to_pdf(pdf_path, output_path, annotations):
    """
    Ajouter des annotations au PDF existant avec positionnement adapté
    et traitement parallèle des pages pour améliorer les performances
    """
    # Ouvrir le PDF
    doc = fitz.open(pdf_path)
    
    # Grouper les annotations par page
    annotations_by_page = {}
    for ann in annotations:
        page_num = ann['page_num']
        if page_num not in annotations_by_page:
            annotations_by_page[page_num] = []
        annotations_by_page[page_num].append(ann)
    
    # Fonction pour traiter une page individuellement
    def process_page(page_num):
        # print(f"Numéro de page: {page_num}")
        
        
        if page_num not in annotations_by_page:
            return  # Skip pages without annotations
            
        page = doc[page_num]
        page_rotation = page.rotation
        
        # Dimensions de la page
        page_width = page.rect.width
        page_height = page.rect.height
        
        # Collecter tous les sn_group uniques pour cette page
        unique_sn_groups = set()
        for ann in annotations_by_page[page_num]:
            sn_group = ann.get('sn_group', '')
            sn_group2 = ann.get('sn_group2', '')
            
            if sn_group and sn_group.strip() and sn_group.lower() != "nan":
                unique_sn_groups.add(sn_group)
            
            if sn_group2 and sn_group2.strip() and sn_group2.lower() != "nan":
                unique_sn_groups.add(sn_group2)
        
        # Afficher les sn_group uniques en en-tête de la page
        if unique_sn_groups:
            # header_text = f"{'\n'.join(sorted(unique_sn_groups))}"
            header_text = "\n".join(sorted(unique_sn_groups))
            
            # Position de l'en-tête en fonction de la rotation de la page
            if page_rotation == 0:
                # Calcul de la largeur du texte pour le centrage
                text_width = len(header_text) * 7  # Estimation approximative
                header_point = fitz.Point(page_width / 2 - text_width / 2+30, 70)
            elif page_rotation == 90:
                text_width = len(header_text) * 7
                header_point = fitz.Point(70, page_height / 2 - text_width / 2+400)
            elif page_rotation == 180:
                text_width = len(header_text) * 7
                header_point = fitz.Point(page_width / 2 - text_width / 2, page_height - 70)
            elif page_rotation == 270:
                text_width = len(header_text) * 7
                header_point = fitz.Point(30, page_width / 2 - text_width / 2)
            
            # Ajouter l'en-tête
            page.insert_text(
                header_point,
                header_text,
                fontsize=12,
                color=(0, 0, 1),  # Bleu (R,G,B)
                rotate=page_rotation
            )
            
            
        
        # Continuer avec les annotations individuelles
        for ann in annotations_by_page[page_num]:
            circuit_num = ann['circuit_number']
            sn_fils = ann['sn_fils_simple']
            sn_group = ann.get('sn_group', '')
            sn_group2 = ann.get('sn_group2', '')
            
            rect = ann['rect']
            is_left_side = ann['is_left_side']
            
            # Calculer la position de l'annotation
            x0, y0, x1, y1 = rect
            
            # Déterminer la position en fonction de la position du circuit et de la rotation
            if page_rotation == 0:
                if is_left_side:
                    text_point_fils = fitz.Point(x0 - 70, y0 + (y1 - y0)/2)
                    text_point_group = fitz.Point(x0 - 70, y0 + (y1 - y0)/2 - 12)
                    text_point_fils2 = fitz.Point(x0 - 70, y0 + (y1 - y0)/2 + 12)
                    text_point_group2 = fitz.Point(x0 - 70, y0 + (y1 - y0)/2 + 24)
                else:
                    text_point_fils = fitz.Point(x1 + 50, y0 + (y1 - y0)/2 - 20)
                    text_point_group = fitz.Point(x1 + 50, y0 + (y1 - y0)/2 - 32)
                    text_point_fils2 = fitz.Point(x1 + 50, y0 + (y1 - y0)/2 - 8)
                    text_point_group2 = fitz.Point(x1 + 50, y0 + (y1 - y0)/2 + 4)
            elif page_rotation == 90:
                # Existing rotation handling for 90 degrees
                if is_left_side:
                    text_point_fils = fitz.Point(x0 + (x1 - x0)/2 + 50, y0 - 10)
                    text_point_group = fitz.Point(x0 + (x1 - x0)/2 + 62, y0 - 10)
                    text_point_fils2 = fitz.Point(x0 + (x1 - x0)/2 + 50, y0 - 22)
                    text_point_group2 = fitz.Point(x0 + (x1 - x0)/2 + 62, y0 - 22)
                else:
                    text_point_fils = fitz.Point(x0 + (x1 - x0)/2 + 50, y1 + 10)
                    text_point_group = fitz.Point(x0 + (x1 - x0)/2 + 62, y1 + 10)
                    text_point_fils2 = fitz.Point(x0 + (x1 - x0)/2 + 50, y1 + 22)
                    text_point_group2 = fitz.Point(x0 + (x1 - x0)/2 + 62, y1 + 22)
            elif page_rotation == 180:
                # Existing rotation handling for 180 degrees
                if is_left_side:
                    text_point_fils = fitz.Point(x1 + 110, y0 + (y1 - y0)/2)
                    text_point_group = fitz.Point(x1 + 110, y0 + (y1 - y0)/2 + 12)
                    text_point_fils2 = fitz.Point(x1 + 110, y0 + (y1 - y0)/2 - 12)
                    text_point_group2 = fitz.Point(x1 + 110, y0 + (y1 - y0)/2 - 24)
                else:
                    text_point_fils = fitz.Point(x0 - 110, y0 + (y1 - y0)/2)
                    text_point_group = fitz.Point(x0 - 110, y0 + (y1 - y0)/2 + 12)
                    text_point_fils2 = fitz.Point(x0 - 110, y0 + (y1 - y0)/2 - 12)
                    text_point_group2 = fitz.Point(x0 - 110, y0 + (y1 - y0)/2 - 24)
            elif page_rotation == 270:
                # Existing rotation handling for 270 degrees
                if is_left_side:
                    text_point_fils = fitz.Point(x0 + (x1 - x0)/2, y1 + 90)
                    text_point_group = fitz.Point(x0 + (x1 - x0)/2 - 12, y1 + 90)
                    text_point_fils2 = fitz.Point(x0 + (x1 - x0)/2, y1 + 102)
                    text_point_group2 = fitz.Point(x0 + (x1 - x0)/2 - 12, y1 + 102)
                else:
                    text_point_fils = fitz.Point(x0 + (x1 - x0)/2, y0 - 90)
                    text_point_group = fitz.Point(x0 + (x1 - x0)/2 - 12, y0 - 90)
                    text_point_fils2 = fitz.Point(x0 + (x1 - x0)/2, y0 - 102)
                    text_point_group2 = fitz.Point(x0 + (x1 - x0)/2 - 12, y0 - 102)
            
            # Ajouter l'annotation SN FILS (texte en rouge)
            page.insert_text(
                text_point_fils,
                f"{sn_fils}",
                fontsize=10,
                color=(1, 0, 0),  # Rouge (R,G,B)
                rotate=page_rotation
            )
            # page.insert_text(
            #             text_point_group,
            #             f"{sn_group}",
            #             fontsize=10,
            #             color=(1, 0, 0),  # Rouge (R,G,B)
            #             rotate=page_rotation
            #         )
            
    
    # Traiter les pages en parallèle
    with concurrent.futures.ThreadPoolExecutor(max_workers=None) as executor:
        # Process only pages that have annotations
        futures = {executor.submit(process_page, page_num): page_num 
                 for page_num in range(len(doc)) if page_num in annotations_by_page}
        
        # Wait for all futures to complete
        for future in concurrent.futures.as_completed(futures):
            try:
                future.result()
            except Exception as e:
                page_num = futures[future]
                print(f"Error processing page {page_num}: {e}")
    
    # Enregistrer le PDF modifié
    doc.save(output_path)
    doc.close()
    
    return True

if __name__ == "__main__":
    # Créer un dossier "assets" s'il n'existe pas
    assets_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
    os.makedirs(assets_dir, exist_ok=True)
    
    # Lancer l'application
    app = YazakiPDFAnnotator()
    app.mainloop()