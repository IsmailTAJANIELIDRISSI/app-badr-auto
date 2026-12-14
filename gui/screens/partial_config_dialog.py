#!/usr/bin/env python3
"""
Partial LTA Configuration Dialog
Allows users to configure partial LTA processing
"""

import tkinter as tk
from tkinter import ttk, messagebox
import os
import glob
import logging
import re
from openpyxl import load_workbook
from gui.utils.file_utils import get_lta_partial_info, save_lta_partial_config, get_lta_blocage_info
from gui.utils.validators import validate_ds_series, normalize_ds_series, validate_location

logger = logging.getLogger(__name__)

# Same predefined locations as preparation.py
def _looks_like_weight_ds_fields_swapped(weight_str, ds_str):
    """Detect common mistake: DS série (e.g. '3129 X') in Poids and weight in DS Série."""
    w = (weight_str or "").strip()
    d = (ds_str or "").strip()
    if not w or not d:
        return False
    return bool(re.match(r"^\d+\s+[A-Za-z]$", w) and re.match(r"^\d+(\.\d+)?$", d))


PARTIAL_LOCATIONS = [
    "RYAD K.KHALED",
    "ISTAMBOUL ATATUR",
    "JEDDAH K/ABDUL A",
    "BAHREIN MOHARRAQ",
    "DOHA INT",
    "ABOU DHABI INT",
    "SHANGHAI PU DONG"
]

# Poids en kg avec 2 décimales (ex: 10.22, 1318.88): toute la répartition est faite
# à cette précision — un arrondi au dixième faisait 48.9 au lieu de 48.88.
WEIGHT_DECIMALS = 2


def _apply_blocage_correction(dums, corrected_total):
    """
    Ramène le total P,BRUT des DUMs à `corrected_total` (poids LTA − poids bloqué).

    MÊME règle que correct_blocage_weights() de badr_login_test.py (appliquée en
    Phase 1 sur generated_excel): l'excédent est soustrait en partant du DERNIER
    DUM, en gardant P,BRUT > P,NET (marge 0.01 kg sur le dernier, 1 kg sur les
    autres); un déficit est ajouté au dernier DUM. Le dialogue répartit ainsi les
    poids que les DUMs auront réellement après cette correction. La Phase 1
    vérifie ensuite DUM par DUM que les deux calculs concordent.

    Returns:
        Nouvelle liste (copies) avec 'weight' corrigé.
    """
    dums = [dict(d) for d in dums]
    if not dums:
        return dums

    difference = round(round(sum(d['weight'] for d in dums), 3) - corrected_total, 3)
    if abs(difference) < 0.01:
        return dums

    if difference < 0:
        dums[-1]['weight'] = round(dums[-1]['weight'] + abs(difference), 3)
        return dums

    remaining = difference
    for i in range(len(dums) - 1, -1, -1):
        if remaining < 0.005:
            break
        dum = dums[i]
        pnet = dum.get('pnet', 0.0)
        is_last = (i == len(dums) - 1)

        if is_last and remaining <= 0.3:
            max_safe = round(dum['weight'] - pnet - 0.01, 3)
            new_weight = round(dum['weight'] - remaining, 3)
            if max_safe >= remaining and new_weight > pnet:
                dum['weight'] = new_weight
                remaining = 0.0
                continue

        available = round(dum['weight'] - pnet - (0.01 if is_last else 1.0), 3)
        if available > 0.01:
            taken = min(available, remaining)
            dum['weight'] = round(dum['weight'] - taken, 3)
            remaining = round(remaining - taken, 3)

    return dums


class PartialConfigDialog:
    """Dialog for configuring partial LTA processing"""
    
    def __init__(self, parent, lta_folder_path, folder_name, blocked_weight=None, blocage_total_weight=None):
        self.parent = parent
        self.lta_folder_path = lta_folder_path
        self.folder_name = folder_name
        self.config_saved = False

        # LTA blocage + partiel: poids bloqué (déduit du plus grand partiel) et poids
        # total LTA (pour la correction des DUMs). Valeurs live de la carte LTA si
        # fournies, sinon celles du fichier LTA (lignes 5/12/13).
        self.blocked_weight, self.blocage_lta_total = self._resolve_blocage(blocked_weight, blocage_total_weight)
        
        # Create dialog FIRST (before any operations that might fail)
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(f"Configuration Partielle - {folder_name}")
        self.dialog.geometry("800x600")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Load existing config if available
        self.existing_config = get_lta_partial_info(lta_folder_path, folder_name)
        
        # Load LTA data from generated_excel
        self.lta_data = self._load_lta_data()
        
        if not self.lta_data:
            # Show error but keep dialog open so user can see the error
            messagebox.showerror("Erreur", "Impossible de charger les données LTA.\nVeuillez exécuter le script de préparation d'abord.")
            # Don't return - let the dialog stay open so user can see what went wrong
            # But don't call _setup_ui() if data is invalid
            return

        self._apply_blocage_to_lta_data()
        self._setup_ui()

    def _resolve_blocage(self, blocked_weight, total_weight):
        """(poids bloqué, poids total LTA) en kg; (0.0, 0.0) si le LTA n'est pas un blocage."""
        if blocked_weight is None:
            info = get_lta_blocage_info(self.lta_folder_path, self.folder_name)
            if not info.get('is_blocage'):
                return 0.0, 0.0
            blocked_weight, total_weight = info.get('blocked_weight', ''), info.get('total_weight', '')
        try:
            blocked = max(0.0, float(str(blocked_weight).replace(',', '.')))
        except (ValueError, TypeError):
            logger.warning(f"Poids bloqué illisible pour {self.folder_name} — blocage ignoré pour la répartition")
            return 0.0, 0.0
        try:
            total = float(str(total_weight).replace(',', '.'))
        except (ValueError, TypeError):
            total = 0.0
        return blocked, total

    def _apply_blocage_to_lta_data(self):
        """
        LTA blocage: generated_excel peut encore contenir le poids bloqué dans ses DUMs
        (selon le LTA, son total vaut le poids LTA complet ou déjà LTA − bloqué).
        La Phase 1 corrige generated_excel (correct_blocage_weights) AVANT de créer les
        lots: on applique ici la même correction pour répartir les poids réels des DUMs
        (ex: dernier DUM 59.1 → 48.88) et ne laisser aucun poids de DUM non attribué.
        """
        if self.blocked_weight <= 0 or self.blocage_lta_total <= 0:
            return
        corrected_total = round(abs(self.blocage_lta_total - self.blocked_weight), 3)
        self.lta_data['excel_total_weight'] = self.lta_data['total_weight']
        self.lta_data['dums'] = _apply_blocage_correction(self.lta_data['dums'], corrected_total)
        self.lta_data['total_weight'] = round(sum(d['weight'] for d in self.lta_data['dums']), WEIGHT_DECIMALS)
        logger.info(f"Blocage: DUMs corrigés {self.lta_data['excel_total_weight']} → {self.lta_data['total_weight']} kg "
                    f"(LTA {self.blocage_lta_total} − bloqué {self.blocked_weight})")

    def _blocage_dum_targets(self, partial_weights):
        """
        Poids de DUMs à attribuer à chaque partiel.

        LTA blocage + partiel: le plus grand partiel est fusionné avec le blocage —
        son poids de vol inclut les waybills bloqués, donc ses DUMs ne doivent
        totaliser que (poids du vol − poids bloqué). Les autres partiels sont inchangés.

        Returns:
            (targets, blocage_idx): blocage_idx = index du partiel fusionné, ou None.
        """
        targets = list(partial_weights)
        if self.blocked_weight <= 0 or not partial_weights or max(partial_weights) <= 0:
            return targets, None
        blocage_idx = partial_weights.index(max(partial_weights))
        targets[blocage_idx] = round(max(0.0, partial_weights[blocage_idx] - self.blocked_weight), 2)
        return targets, blocage_idx

    def _load_lta_data(self):
        """Load LTA data from generated_excel file"""
        try:
            lta_subfolder = os.path.join(self.lta_folder_path, self.folder_name)
            excel_files = glob.glob(os.path.join(lta_subfolder, "generated_excel*.xlsx"))
            
            if not excel_files:
                logger.error(f"No generated_excel file found in {lta_subfolder}")
                messagebox.showwarning(
                    "Fichier introuvable",
                    f"Le fichier 'generated_excel' n'a pas été trouvé dans:\n{lta_subfolder}\n\n"
                    "Veuillez exécuter la détection LTA d'abord."
                )
                return None
            
            logger.info(f"Loading LTA data from: {excel_files[0]}")
            wb = load_workbook(excel_files[0], data_only=True)
            
            # Check if Summary sheet exists
            if 'Summary' not in wb.sheetnames:
                logger.error(f"Summary sheet not found. Available sheets: {wb.sheetnames}")
                wb.close()
                messagebox.showerror(
                    "Erreur",
                    f"La feuille 'Summary' n'existe pas dans le fichier Excel.\n\n"
                    f"Feuilles disponibles: {', '.join(wb.sheetnames)}"
                )
                return None
            
            ws = wb['Summary']
            
            # Get total weight and positions from Summary sheet
            # Data is in column A (labels) and column B (values)
            total_weight = None
            total_positions = None
            
            # Search for "P,BRUT" and "P" labels in column A (rows 1-10)
            for row in range(1, 15):
                cell_a = ws[f'A{row}'].value
                if cell_a:
                    cell_a_str = str(cell_a).strip().upper()
                    if 'P,BRUT' in cell_a_str or 'P.BRUT' in cell_a_str:
                        val = ws[f'B{row}'].value
                        if val and isinstance(val, (int, float)):
                            total_weight = val
                            logger.info(f"Found total weight at B{row}: {total_weight}")
                    elif cell_a_str == 'P' and not total_positions:  # P for positions (before P,BRUT in file)
                        val = ws[f'B{row}'].value
                        if val and isinstance(val, (int, float)):
                            total_positions = val
                            logger.info(f"Found total positions at B{row}: {total_positions}")
            
            logger.info(f"Total weight: {total_weight}, Total positions: {total_positions}")
            
            # Count DUMs by checking C11, C18, C25... (DUM labels in column C)
            # DUM data structure: 
            # Row N: "DUM X" in column C
            # Row N+1: P (positions) - label in A, value in B
            # Row N+2: V (value) - label in A, value in B  
            # Row N+3: P,NET - label in A, value in B
            # Row N+4: P,BRUT (weight) - label in A, value in B
            dums = []
            # Use dynamic detection: continue until no more DUMs found (up to 50 DUMs max)
            for dum_idx in range(1, 51):  # Increased from 10 to 50 to support more DUMs
                row_num = 11 + (dum_idx - 1) * 7
                
                # Safety check: don't go beyond reasonable row limit
                if row_num > 500:
                    break
                
                cell_value = ws[f'C{row_num}'].value
                
                if cell_value and 'DUM' in str(cell_value).upper():
                    # Get DUM positions and weight from column A (labels) and B (values)
                    # P is at row_num + 1, P,BRUT is at row_num + 4
                    dum_positions_row = row_num + 1  # P is 1 row below DUM label
                    dum_weight_row = row_num + 4     # P,BRUT is 4 rows below DUM label
                    
                    dum_positions = ws[f'B{dum_positions_row}'].value or 0
                    dum_weight = ws[f'B{dum_weight_row}'].value or 0
                    dum_pnet = ws[f'B{row_num + 3}'].value or 0  # P,NET (marge pour la correction blocage)

                    logger.info(f"DUM {dum_idx} (row {row_num}): weight={dum_weight}, positions={dum_positions}")

                    dums.append({
                        'number': dum_idx,
                        'weight': float(dum_weight) if dum_weight else 0,
                        'positions': int(dum_positions) if dum_positions else 0,
                        'pnet': float(dum_pnet) if dum_pnet else 0.0
                    })
                else:
                    # No DUM found at this position, stop searching
                    break
            
            wb.close()
            
            logger.info(f"Loaded {len(dums)} DUMs")
            
            return {
                'total_weight': float(total_weight) if total_weight else 0,
                'total_positions': int(total_positions) if total_positions else 0,
                'dums': dums
            }
            
        except Exception as e:
            logger.error(f"Error loading LTA data: {e}", exc_info=True)
            messagebox.showerror(
                "Erreur",
                f"Erreur lors du chargement des données LTA:\n{str(e)}\n\n"
                f"Vérifiez le fichier Excel 'generated_excel' dans:\n{lta_subfolder}"
            )
            return None
    
    def _setup_ui(self):
        """Setup the dialog UI"""
        # Main container with scrollbar
        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title = ttk.Label(
            main_frame,
            text=f"📦 Configuration LTA Partiel: {self.folder_name}",
            font=('Arial', 12, 'bold')
        )
        title.pack(pady=(0, 10))
        
        # LTA Totals
        totals_frame = ttk.LabelFrame(main_frame, text="Totaux LTA", padding="10")
        totals_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(totals_frame, text=f"Poids Total: {self.lta_data['total_weight']} kg").pack(anchor=tk.W)
        ttk.Label(totals_frame, text=f"Positions Totales: {self.lta_data['total_positions']}").pack(anchor=tk.W)
        ttk.Label(totals_frame, text=f"Nombre de DUMs: {len(self.lta_data['dums'])}").pack(anchor=tk.W)

        if self.blocked_weight > 0:
            excel_total = self.lta_data.get('excel_total_weight', self.lta_data['total_weight'])
            correction_note = ""
            if round(excel_total, WEIGHT_DECIMALS) != self.lta_data['total_weight']:
                correction_note = (f"\n   DUMs generated_excel: {excel_total} kg → corrigés blocage: "
                                   f"{self.lta_data['total_weight']:.2f} kg (même correction qu'en Phase 1).")
            ttk.Label(
                totals_frame,
                text=(f"🔒 LTA BLOCAGE: {self.blocked_weight} kg bloqués — fusionnés avec le plus grand partiel.\n"
                      f"   Ce partiel MODIFIE l'ED blocage existant (avec sa DS); ses DUMs = son poids − {self.blocked_weight} kg.\n"
                      f"   Les poids des partiels doivent totaliser le poids LTA: "
                      f"{round(self.lta_data['total_weight'] + self.blocked_weight, WEIGHT_DECIMALS)} kg."
                      f"{correction_note}"),
                foreground="#b35900",
                font=('Arial', 9, 'bold')
            ).pack(anchor=tk.W, pady=(5, 0))
        
        # Number of partials
        partials_frame = ttk.LabelFrame(main_frame, text="Nombre de Partiels", padding="10")
        partials_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(partials_frame, text="Nombre de vols partiels:").grid(row=0, column=0, padx=5)
        self.num_partials_var = tk.IntVar(value=2)
        num_partials_spinbox = ttk.Spinbox(
            partials_frame,
            from_=2,
            to=5,
            textvariable=self.num_partials_var,
            width=10
        )
        num_partials_spinbox.grid(row=0, column=1, padx=5)
        
        generate_btn = ttk.Button(
            partials_frame,
            text="Générer Formulaire",
            command=self._generate_partial_forms
        )
        generate_btn.grid(row=0, column=2, padx=10)
        
        # Exception case warning frame (initially hidden)
        self.exception_frame = ttk.LabelFrame(main_frame, text="⚠️ CAS D'EXCEPTION DÉTECTÉ", padding="10")
        self.exception_frame.pack(fill=tk.X, pady=5)
        self.exception_frame.pack_forget()  # Hide initially

        self.exception_info_label = ttk.Label(
            self.exception_frame,
            text="Certains partiels sont inférieurs au poids du plus grand DUM (cas de complément).\n"
                 "Seuls les grands partiels recevront un état de dépotage. Renseignez les infos "
                 "de chaque partiel exception ci-dessous:",
            foreground="red",
            font=('Arial', 9, 'bold')
        )
        self.exception_info_label.grid(row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 10))

        # Dynamic container — rebuilt by _update_exception_frame() each time weights change
        self.exception_inputs_frame = ttk.Frame(self.exception_frame)
        self.exception_inputs_frame.grid(row=1, column=0, columnspan=4, sticky=tk.EW)

        # Per-partial exception vars: {partial_num: {'ref': StringVar, 'pos': StringVar}}
        self.exception_partial_vars = {}

        # Backward-compat stubs (overwritten by _update_exception_frame once partials are known)
        self.airport_reference_var = tk.StringVar(value="")
        self.smallest_partial_positions_var = tk.StringVar(value="")
        
        # Buttons frame - Pack FIRST (before scrollable content) so it always reserves space at bottom
        buttons_frame = ttk.Frame(main_frame)
        buttons_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 5), padx=10)
        
        ttk.Button(
            buttons_frame,
            text="💾 Sauvegarder",
            command=self._save_config
        ).pack(side=tk.LEFT, padx=5)
        
        ttk.Button(
            buttons_frame,
            text="❌ Annuler",
            command=self.dialog.destroy
        ).pack(side=tk.LEFT, padx=5)
        
        # Partials container (scrollable) - Pack AFTER buttons so it fills remaining space
        self.partials_container = ttk.Frame(main_frame)
        self.partials_container.pack(fill=tk.BOTH, expand=True, pady=10)
        
        canvas = tk.Canvas(self.partials_container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.partials_container, orient=tk.VERTICAL, command=canvas.yview)
        self.scrollable_frame = ttk.Frame(canvas)
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=self.scrollable_frame, anchor=tk.NW)
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.canvas = canvas
        
        # Load existing config if available
        if self.existing_config:
            self.num_partials_var.set(len(self.existing_config['partials']))
            # Exception fields are restored after _update_exception_frame() is called
            # during _generate_partial_forms → _update_distribution_preview.
            self._generate_partial_forms(load_existing=True)

    # ------------------------------------------------------------------
    def _update_exception_frame(self, small_partial_nums):
        """Rebuild the per-partial exception input rows inside self.exception_inputs_frame."""
        # Clear previous rows
        for widget in self.exception_inputs_frame.winfo_children():
            widget.destroy()

        for row_idx, partial_num in enumerate(sorted(small_partial_nums)):
            if partial_num not in self.exception_partial_vars:
                ref_var = tk.StringVar(value="")
                pos_var = tk.StringVar(value="")
                pos_var.trace('w', lambda *args: self._update_distribution_preview())
                self.exception_partial_vars[partial_num] = {'ref': ref_var, 'pos': pos_var}

            vars_ = self.exception_partial_vars[partial_num]

            ttk.Label(
                self.exception_inputs_frame,
                text=f"Partiel {partial_num} — Référence aéroport:",
                font=('Arial', 9, 'bold')
            ).grid(row=row_idx * 2, column=0, sticky=tk.W, padx=5, pady=2)
            ttk.Entry(
                self.exception_inputs_frame,
                textvariable=vars_['ref'],
                width=25
            ).grid(row=row_idx * 2, column=1, sticky=tk.W, padx=5, pady=2)
            ttk.Label(
                self.exception_inputs_frame,
                text="(ex: 157-41680645)",
                font=('Arial', 8, 'italic')
            ).grid(row=row_idx * 2, column=2, sticky=tk.W, padx=5, pady=2)

            ttk.Label(
                self.exception_inputs_frame,
                text=f"Partiel {partial_num} — Positions:",
                font=('Arial', 9, 'bold')
            ).grid(row=row_idx * 2 + 1, column=0, sticky=tk.W, padx=5, pady=2)
            ttk.Entry(
                self.exception_inputs_frame,
                textvariable=vars_['pos'],
                width=10
            ).grid(row=row_idx * 2 + 1, column=1, sticky=tk.W, padx=5, pady=2)
            ttk.Label(
                self.exception_inputs_frame,
                text="(nombre de positions)",
                font=('Arial', 8, 'italic')
            ).grid(row=row_idx * 2 + 1, column=2, sticky=tk.W, padx=5, pady=2)

        # Restore saved values from existing config if available
        if self.existing_config and self.existing_config.get('partial_type') == 'exception':
            refs_dict = self.existing_config.get('smallest_partial_airport_references', {})
            pos_dict = self.existing_config.get('smallest_partial_positions_map', {})
            # Legacy single-value fallback
            if not refs_dict:
                legacy_ref = self.existing_config.get('smallest_partial_airport_reference', '')
                legacy_num = self.existing_config.get('smallest_partial_number')
                if legacy_ref and legacy_num:
                    refs_dict = {str(legacy_num): legacy_ref}
            if not pos_dict:
                legacy_pos = self.existing_config.get('smallest_partial_positions', '')
                legacy_num = self.existing_config.get('smallest_partial_number')
                if legacy_pos and legacy_num:
                    pos_dict = {str(legacy_num): str(legacy_pos)}
            for partial_num in sorted(small_partial_nums):
                if partial_num in self.exception_partial_vars:
                    saved_ref = refs_dict.get(str(partial_num), '')
                    saved_pos = pos_dict.get(str(partial_num), '')
                    self.exception_partial_vars[partial_num]['ref'].set(saved_ref)
                    self.exception_partial_vars[partial_num]['pos'].set(str(saved_pos))

        # Update backward-compat stubs to point at the first small partial's vars
        if small_partial_nums:
            first_pnum = sorted(small_partial_nums)[0]
            self.airport_reference_var = self.exception_partial_vars[first_pnum]['ref']
            self.smallest_partial_positions_var = self.exception_partial_vars[first_pnum]['pos']

    def _generate_partial_forms(self, load_existing=False):
        """Generate forms for each partial"""
        # Clear existing forms
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        
        self.partial_forms = []
        num_partials = self.num_partials_var.get()
        
        for i in range(num_partials):
            partial_num = i + 1
            
            # Load existing data if available
            existing_data = None
            if load_existing and self.existing_config:
                for p in self.existing_config['partials']:
                    if p['partial_number'] == partial_num:
                        existing_data = p
                        break
            
            frame = self._create_partial_form(partial_num, existing_data)
            frame.pack(fill=tk.X, pady=5, padx=10)
            
        # Bind mousewheel
        def on_mousewheel(event):
            if event.num == 5 or event.delta < 0:
                self.canvas.yview_scroll(1, "units")
            elif event.num == 4 or event.delta > 0:
                self.canvas.yview_scroll(-1, "units")
        
        self.canvas.bind("<MouseWheel>", on_mousewheel)
        self.canvas.bind("<Button-4>", on_mousewheel)
        self.canvas.bind("<Button-5>", on_mousewheel)
    
    def _create_partial_form(self, partial_num, existing_data=None):
        """Create form for a single partial"""
        frame = ttk.LabelFrame(
            self.scrollable_frame,
            text=f"Partiel {partial_num}",
            padding="10"
        )
        
        # Weight
        ttk.Label(frame, text="Poids (kg):").grid(row=0, column=0, sticky=tk.W, padx=5, pady=2)
        weight_var = tk.StringVar(value=existing_data['weight'] if existing_data else "")
        weight_entry = ttk.Entry(frame, textvariable=weight_var, width=15)
        weight_entry.grid(row=0, column=1, sticky=tk.W, padx=5, pady=2)
        
        # Calculated positions (read-only, will be auto-calculated)
        ttk.Label(frame, text="Positions (auto):").grid(row=0, column=2, sticky=tk.W, padx=5, pady=2)
        positions_var = tk.StringVar(value="")
        positions_label = ttk.Label(frame, textvariable=positions_var, foreground="blue")
        positions_label.grid(row=0, column=3, sticky=tk.W, padx=5, pady=2)
        
        # DS Série (one field, format "XXXX Y" like preparation - validated on save)
        _ser = (existing_data.get('ds_serie') or '').strip() if existing_data else ''
        _cle = (existing_data.get('ds_cle') or '').strip() if existing_data else ''
        _ds_initial = f"{_ser} {_cle}".strip() if (_ser or _cle) else ""
        ttk.Label(frame, text="DS Série:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=2)
        ds_serie_var = tk.StringVar(value=_ds_initial)
        ds_serie_entry = ttk.Entry(frame, textvariable=ds_serie_var, width=20, font=('Arial', 9))
        ds_serie_entry.grid(row=1, column=1, sticky=tk.W, padx=5, pady=2)
        ttk.Label(frame, text="(ex: 9913 G)", font=('Arial', 8, 'italic')).grid(row=1, column=2, sticky=tk.W, padx=5, pady=2)
        
        # Loading Location: list select + "Autre" (same as preparation)
        ttk.Label(frame, text="Lieu de Chargement:", font=('Arial', 9, 'bold')).grid(row=2, column=0, sticky=tk.W, padx=5, pady=2)
        loc_frame = ttk.Frame(frame)
        loc_frame.grid(row=2, column=1, columnspan=3, sticky=(tk.W, tk.E), pady=2, padx=5)
        
        location_var = tk.StringVar(value=(existing_data.get('loading_location') or '') if existing_data else '')
        loc_mode_var = tk.StringVar(value="select")
        
        loc_combo = ttk.Combobox(
            loc_frame,
            textvariable=location_var,
            values=PARTIAL_LOCATIONS,
            width=25,
            font=('Arial', 9),
            state="readonly"
        )
        loc_combo.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        if location_var.get() and location_var.get() in PARTIAL_LOCATIONS:
            loc_combo.set(location_var.get())
        elif location_var.get():
            loc_mode_var.set("custom")
        
        loc_custom_entry = ttk.Entry(loc_frame, textvariable=location_var, width=25, font=('Arial', 9))
        
        def _make_toggle_loc(mv, combo, custom):
            def _toggle():
                if mv.get() == "select":
                    combo.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
                    custom.grid_remove()
                else:
                    combo.grid_remove()
                    custom.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
            return _toggle
        
        _toggle_loc = _make_toggle_loc(loc_mode_var, loc_combo, loc_custom_entry)
        
        ttk.Radiobutton(loc_frame, text="Liste", variable=loc_mode_var, value="select", command=_toggle_loc).grid(row=0, column=1, padx=5)
        ttk.Radiobutton(loc_frame, text="Autre", variable=loc_mode_var, value="custom", command=_toggle_loc).grid(row=0, column=2, padx=5)
        _toggle_loc()
        
        # DUM Distribution Preview (read-only text widget)
        ttk.Label(frame, text="Distribution DUMs (auto):").grid(row=3, column=0, sticky=tk.NW, padx=5, pady=2)
        
        dums_text = tk.Text(frame, height=6, width=50, state='disabled', wrap=tk.WORD)
        dums_text.grid(row=3, column=1, columnspan=3, sticky=(tk.W, tk.E), padx=5, pady=2)
        
        scrollbar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=dums_text.yview)
        scrollbar.grid(row=3, column=4, sticky=(tk.N, tk.S))
        dums_text.configure(yscrollcommand=scrollbar.set)
        
        self.partial_forms.append({
            'partial_number': partial_num,
            'weight_var': weight_var,
            'positions_var': positions_var,
            'ds_serie_var': ds_serie_var,
            'location_var': location_var,
            'dums_text': dums_text
        })
        
        # Trace weight changes to auto-calculate and update display
        weight_var.trace('w', lambda *args: self._update_distribution_preview())
        
        return frame
    
    def _exception_partial_indices(self, partial_weights):
        """
        Partiels 'exception' = dédouanés à l'aéroport par une DS MEAD, sans ED créé.
        Candidats: poids < poids du plus gros DUM (fraction de DUM).
        Un candidat SEUL est pris dans le DUM 1 par la répartition exception: ce n'est une
        exception que s'il tient dans le DUM 1. Plus lourd (ex. partiel 114.2 kg, DUM 1 =
        104 kg), il contient le DUM 1 entier + une partie du DUM 2 → partiel normal (ED
        créé). Sinon la répartition exception perdait l'excédent et coupait un autre DUM
        pour rien, et le Préapurement DS refusait la DS MEAD (114.2 kg ≠ 104 kg).
        """
        dums = self.lta_data.get('dums') or []
        if not dums:
            return []
        max_dum_weight = max(dum['weight'] for dum in dums)
        small = [i for i, w in enumerate(partial_weights) if w > 0 and w < max_dum_weight]
        if len(small) == 1:
            first_dum_weight = round(dums[0]['weight'], WEIGHT_DECIMALS)
            if round(partial_weights[small[0]], WEIGHT_DECIMALS) >= first_dum_weight:
                return []
        return small

    def _update_distribution_preview(self):
        """Update the DUM distribution preview for all partials"""
        try:
            # Check if partial_forms exists (may not be initialized yet)
            if not hasattr(self, 'partial_forms') or not self.partial_forms:
                return  # Forms not generated yet, skip update
            
            # Validate LTA data
            if not self.lta_data.get('dums') or self.lta_data.get('total_weight', 0) <= 0:
                # Show error message in preview
                for form_data in self.partial_forms:
                    form_data['positions_var'].set("0")
                    dums_text = form_data['dums_text']
                    dums_text.configure(state='normal')
                    dums_text.delete('1.0', tk.END)
                    dums_text.insert(tk.END, "⚠️ Données LTA invalides\n(Poids = 0 ou aucun DUM)")
                    dums_text.configure(state='disabled')
                return
            
            # Collect partial weights (never silently treat invalid input as 0 — that orphans DUMs)
            partial_weights = []
            parse_ok = []
            for form_data in self.partial_forms:
                raw_w = form_data['weight_var'].get().strip()
                try:
                    partial_weights.append(float(raw_w))
                    parse_ok.append(True)
                except ValueError:
                    partial_weights.append(0.0)
                    parse_ok.append(False)

            if not all(parse_ok):
                for idx, form_data in enumerate(self.partial_forms):
                    form_data['positions_var'].set("—")
                    dums_text = form_data['dums_text']
                    dums_text.configure(state='normal')
                    dums_text.delete('1.0', tk.END)
                    if not parse_ok[idx]:
                        msg = (
                            "⚠️ Poids invalide — entrez uniquement le poids en kg (nombre).\n"
                            "Ex: 304.9\n\n"
                        )
                        if _looks_like_weight_ds_fields_swapped(
                            form_data['weight_var'].get(),
                            form_data['ds_serie_var'].get(),
                        ):
                            msg += (
                                "Les champs « Poids (kg) » et « DS Série » semblent inversés.\n"
                                "Mettez le nombre en kg dans Poids et la série (ex: 3129 X) dans DS Série."
                            )
                        else:
                            msg += "Vérifiez qu’aucun texte (série DS, lettres) n’est dans le champ Poids."
                        dums_text.insert(tk.END, msg)
                    else:
                        dums_text.insert(
                            tk.END,
                            "Saisissez un poids valide pour chaque partiel pour calculer la distribution.",
                        )
                    dums_text.configure(state='disabled')
                return

            # Detect exception case (partial = fraction of a DUM, cleared at the airport)
            small_partial_indices = self._exception_partial_indices(partial_weights)
            is_exception_case = len(small_partial_indices) > 0
            small_partial_nums = [i + 1 for i in small_partial_indices]

            if is_exception_case:
                # Show exception frame if hidden
                if not self.exception_frame.winfo_manager():
                    self.exception_frame.pack(fill=tk.X, pady=5, before=self.partials_container)
                self._update_exception_frame(small_partial_nums)
            else:
                # Hide exception frame
                if self.exception_frame.winfo_manager():
                    self.exception_frame.pack_forget()

            # For distribution calculation:
            # - Single small partial → use exception distribution (DUM 1 consumed first, legacy logic)
            # - Multiple small partials → use normal sequential distribution (split_dums captures boundaries)
            smallest_partial_positions = None
            smallest_partial_idx = None
            if is_exception_case and len(small_partial_indices) == 1:
                single_pnum = small_partial_nums[0]
                try:
                    if single_pnum in self.exception_partial_vars:
                        pos_str = self.exception_partial_vars[single_pnum]['pos'].get().strip()
                        if pos_str:
                            smallest_partial_positions = int(pos_str)
                            smallest_partial_idx = small_partial_indices[0]
                except (ValueError, AttributeError):
                    pass
            
            # Calculate distribution (blocage + partiel: le plus grand partiel ne reçoit
            # que poids − poids bloqué de DUMs)
            dum_targets, blocage_idx = self._blocage_dum_targets(partial_weights)
            distribution = self._calculate_dum_distribution(dum_targets, smallest_partial_idx, smallest_partial_positions)

            # For multi-smallest exception: override positions with user-filled values.
            # Small partials get user-entered positions; big partial(s) get
            # total_positions - sum(exception positions).
            if is_exception_case and len(small_partial_indices) > 1:
                user_exc_pos = {}
                all_exc_filled = True
                for pnum in small_partial_nums:
                    vars_ = self.exception_partial_vars.get(pnum, {})
                    pos_str = vars_.get('pos', tk.StringVar()).get().strip() if vars_ else ''
                    try:
                        v = int(pos_str)
                        if v > 0:
                            user_exc_pos[pnum] = v
                        else:
                            all_exc_filled = False
                    except (ValueError, TypeError):
                        all_exc_filled = False
                if all_exc_filled and user_exc_pos:
                    total_exc_pos = sum(user_exc_pos.values())
                    remaining_pos = self.lta_data['total_positions'] - total_exc_pos
                    big_idxs = [i for i in range(len(partial_weights)) if (i + 1) not in small_partial_nums]
                    big_total_w = sum(partial_weights[i] for i in big_idxs) or 1.0

                    # Partial-level positions override
                    for idx2 in range(len(distribution)):
                        pnum2 = idx2 + 1
                        if pnum2 in small_partial_nums:
                            distribution[idx2]['positions'] = user_exc_pos.get(pnum2, distribution[idx2]['positions'])
                        elif idx2 in big_idxs:
                            distribution[idx2]['positions'] = round(remaining_pos * partial_weights[idx2] / big_total_w)

                    # DUM-level positions override: fix individual split pieces
                    # Build map: dum_number → list of (dist_idx, dum_list_idx, partial_num, orig_pos)
                    dum_piece_map = {}
                    for dist_idx, dist_entry in enumerate(distribution):
                        pnum2 = dist_idx + 1
                        for d_idx, dum_info in enumerate(dist_entry['dums']):
                            if dum_info['is_split']:
                                dn = dum_info['dum_number']
                                if dn not in dum_piece_map:
                                    dum_piece_map[dn] = []
                                dum_piece_map[dn].append({
                                    'dist_idx': dist_idx,
                                    'd_idx': d_idx,
                                    'partial_num': pnum2,
                                    'orig_pos': dum_info['positions'],
                                    'weight': dum_info['weight'],
                                })
                    for dn, pieces in dum_piece_map.items():
                        exc_p = [p for p in pieces if p['partial_num'] in small_partial_nums]
                        big_p = [p for p in pieces if p['partial_num'] not in small_partial_nums]
                        if not exc_p:
                            continue
                        total_orig = sum(p['orig_pos'] for p in pieces)
                        exc_user_sum = sum(user_exc_pos[p['partial_num']] for p in exc_p)
                        remaining_dum = total_orig - exc_user_sum
                        for p in exc_p:
                            distribution[p['dist_idx']]['dums'][p['d_idx']]['positions'] = user_exc_pos[p['partial_num']]
                        if len(big_p) == 1:
                            distribution[big_p[0]['dist_idx']]['dums'][big_p[0]['d_idx']]['positions'] = remaining_dum
                        elif len(big_p) > 1:
                            big_w_total = sum(p['weight'] for p in big_p) or 1.0
                            for p in big_p:
                                distribution[p['dist_idx']]['dums'][p['d_idx']]['positions'] = round(
                                    remaining_dum * p['weight'] / big_w_total
                                )

            sum_partial_weights = sum(dum_targets)  # hors poids bloqué si blocage
            tw_lta = self.lta_data['total_weight']

            # Update each partial's display
            for idx, form_data in enumerate(self.partial_forms):
                if idx < len(distribution):
                    partial_dist = distribution[idx]

                    # Update positions
                    form_data['positions_var'].set(str(partial_dist['positions']))

                    # Update DUM list
                    dums_text = form_data['dums_text']
                    dums_text.configure(state='normal')
                    dums_text.delete('1.0', tk.END)

                    if idx == blocage_idx:
                        assigned_here = round(sum(d['weight'] for d in partial_dist['dums']), WEIGHT_DECIMALS)
                        unassigned = round(tw_lta - sum(d['weight'] for pd in distribution for d in pd['dums']),
                                           WEIGHT_DECIMALS)
                        dums_text.insert(
                            tk.END,
                            f"🔒 Fusionné avec le blocage → ED blocage existant MODIFIÉ\n"
                            f"   DS Série de ce partiel = DS du blocage (onglet Préparation facultatif)\n"
                            f"   DUMs: {dum_targets[idx]:.2f} kg = {partial_weights[idx]} − {self.blocked_weight} kg bloqués"
                            f" (attribués: {assigned_here:.2f} kg)\n",
                        )
                        if abs(unassigned) > 0.005:
                            dums_text.insert(
                                tk.END,
                                f"   ⚠️ {unassigned:.2f} kg de DUMs non attribués — les poids des partiels doivent "
                                f"totaliser exactement {round(tw_lta + self.blocked_weight, WEIGHT_DECIMALS):.2f} kg\n",
                            )
                        dums_text.insert(tk.END, "\n")

                    if not partial_dist['dums']:
                        if partial_weights[idx] <= 0:
                            dums_text.insert(tk.END, "Aucun DUM assigné (poids partiel = 0)")
                        else:
                            dums_text.insert(tk.END, "Aucun DUM assigné")
                            if abs(sum_partial_weights - tw_lta) > max(0.5, tw_lta * 0.01):
                                dums_text.insert(
                                    tk.END,
                                    f"\n\n⚠️ Somme des partiels{' hors blocage' if blocage_idx is not None else ''} "
                                    f"({sum_partial_weights:.2f} kg) ≠ total DUMs LTA ({tw_lta:.2f} kg). "
                                    "Les poids des N partiels doivent totaliser le poids LTA pour répartir tous les DUMs.",
                                )
                            else:
                                dums_text.insert(
                                    tk.END,
                                    "\n\n⚠️ Plus de masse DUM disponible pour ce partiel — vérifiez les partiels précédents ou la cohérence des données.",
                                )
                    else:
                        for dum_info in partial_dist['dums']:
                            dum_num = dum_info['dum_number']
                            dum_weight = dum_info['weight']
                            dum_positions = dum_info['positions']
                            is_split = dum_info['is_split']
                            split_id = dum_info.get('split_id', '')
                            
                            if is_split:
                                dums_text.insert(tk.END, f"DUM {dum_num} {split_id}: {dum_weight:.2f}kg, {dum_positions}p ⚠️ PARTIEL\n")
                            else:
                                dums_text.insert(tk.END, f"DUM {dum_num}: {dum_weight:.2f}kg, {dum_positions}p\n")
                    
                    dums_text.configure(state='disabled')
        except Exception as e:
            # Silently handle preview errors to avoid disrupting user input
            logger.error(f"Error updating distribution preview: {e}", exc_info=True)
    
    def _calculate_dum_distribution(self, partial_weights, smallest_partial_idx=None, smallest_partial_positions=None):
        """
        Automatically distribute DUMs across partials based on weights.
        Sequential distribution: Fill partials in order until weight is reached.
        Last DUM may be split if needed.
        Exception case: Sequentially fills the largest partial and splits whichever
        DUM naturally falls at the weight boundary.
        
        Args:
            partial_weights: List of weights for each partial
            smallest_partial_idx: Index of smallest partial (for exception case)
            smallest_partial_positions: Manual positions for smallest partial (for exception case)
        """
        distribution = []
        
        total_lta_weight = self.lta_data['total_weight']
        total_lta_positions = self.lta_data['total_positions']
        dums = self.lta_data['dums']
        
        # Validate LTA data
        if not dums or total_lta_weight <= 0 or total_lta_positions <= 0:
            # Return empty distribution if LTA data is invalid
            for _ in partial_weights:
                distribution.append({'weight': 0, 'positions': 0, 'dums': []})
            return distribution
        
        # Check if exception case
        is_exception_case = (smallest_partial_idx is not None and smallest_partial_positions is not None)
        
        # For exception case: smallest partial takes a split from DUM 1 (airport DS MEAD),
        # then remaining DUM flow is distributed sequentially across other partials.
        if is_exception_case:
            non_smallest_indices = [i for i in range(len(partial_weights)) if i != smallest_partial_idx]
            per_partial_dums = {i: [] for i in non_smallest_indices}
            per_partial_weight = {i: 0.0 for i in non_smallest_indices}
            per_partial_positions = {i: 0 for i in non_smallest_indices}
            split_counters = {}

            def next_split_id(dum_number):
                count = split_counters.get(dum_number, 0) + 1
                split_counters[dum_number] = count
                return f"{dum_number}/{count}"

            # Smallest partial consumes DUM 1 first (exception business rule).
            rounded_smallest_weight = round(partial_weights[smallest_partial_idx], WEIGHT_DECIMALS)
            rounded_smallest_positions = round(smallest_partial_positions)
            smallest_partial_dums = []

            current_dum_idx = 0
            remaining_dum_weight = round(dums[0]['weight'], WEIGHT_DECIMALS) if dums else 0
            remaining_dum_positions = round(dums[0]['positions']) if dums else 0
            is_continuing_split = False
            original_dum_weight_at_start = remaining_dum_weight

            if dums and rounded_smallest_weight > 0:
                first_dum_num = dums[0]['number']
                first_dum_weight = round(dums[0]['weight'], WEIGHT_DECIMALS)
                taken_weight = min(rounded_smallest_weight, first_dum_weight)
                smallest_partial_dums.append({
                    'dum_number': first_dum_num,
                    'weight': taken_weight,
                    'positions': rounded_smallest_positions,
                    'is_split': True,
                    'split_id': ''  # airport lot keeps base reference
                })

                remaining_after_smallest = round(first_dum_weight - taken_weight, WEIGHT_DECIMALS)
                if remaining_after_smallest > 0:
                    current_dum_idx = 0
                    remaining_dum_weight = remaining_after_smallest
                    remaining_dum_positions = max(0, round(dums[0]['positions']) - rounded_smallest_positions)
                    is_continuing_split = True
                    original_dum_weight_at_start = first_dum_weight
                else:
                    current_dum_idx = 1
                    if current_dum_idx < len(dums):
                        remaining_dum_weight = round(dums[current_dum_idx]['weight'], WEIGHT_DECIMALS)
                        remaining_dum_positions = round(dums[current_dum_idx]['positions'])
                        original_dum_weight_at_start = remaining_dum_weight
                    else:
                        remaining_dum_weight = 0
                        remaining_dum_positions = 0
                    is_continuing_split = False

            for order_idx, partial_idx in enumerate(non_smallest_indices):
                target_weight = round(partial_weights[partial_idx], WEIGHT_DECIMALS)
                if target_weight <= 0:
                    continue

                weight_accumulated = 0.0
                positions_accumulated = 0

                while weight_accumulated < target_weight and current_dum_idx < len(dums):
                    weight_needed = round(target_weight - weight_accumulated, WEIGHT_DECIMALS)
                    dum_number = dums[current_dum_idx]['number']

                    if remaining_dum_weight <= weight_needed:
                        rounded_weight = round(remaining_dum_weight, WEIGHT_DECIMALS)
                        rounded_positions = round(remaining_dum_positions)
                        actually_split = is_continuing_split and (abs(remaining_dum_weight - original_dum_weight_at_start) > 0.005)

                        per_partial_dums[partial_idx].append({
                            'dum_number': dum_number,
                            'weight': rounded_weight,
                            'positions': rounded_positions,
                            'is_split': actually_split,
                            'split_id': next_split_id(dum_number) if actually_split else ''
                        })
                        weight_accumulated = round(weight_accumulated + rounded_weight, WEIGHT_DECIMALS)
                        positions_accumulated += rounded_positions

                        current_dum_idx += 1
                        is_continuing_split = False
                        if current_dum_idx < len(dums):
                            remaining_dum_weight = round(dums[current_dum_idx]['weight'], WEIGHT_DECIMALS)
                            remaining_dum_positions = round(dums[current_dum_idx]['positions'])
                            original_dum_weight_at_start = remaining_dum_weight
                    else:
                        split_weight = round(weight_needed, WEIGHT_DECIMALS)
                        if remaining_dum_weight > 0:
                            split_positions = round((split_weight / remaining_dum_weight) * remaining_dum_positions)
                        else:
                            split_positions = 0
                        split_positions = max(0, min(split_positions, remaining_dum_positions))

                        per_partial_dums[partial_idx].append({
                            'dum_number': dum_number,
                            'weight': split_weight,
                            'positions': split_positions,
                            'is_split': True,
                            'split_id': next_split_id(dum_number)
                        })
                        weight_accumulated = round(weight_accumulated + split_weight, WEIGHT_DECIMALS)
                        positions_accumulated += split_positions

                        remaining_dum_weight = round(remaining_dum_weight - split_weight, WEIGHT_DECIMALS)
                        remaining_dum_positions = round(remaining_dum_positions - split_positions)
                        is_continuing_split = True
                        break

                per_partial_weight[partial_idx] = round(weight_accumulated, WEIGHT_DECIMALS)
                per_partial_positions[partial_idx] = round(positions_accumulated)

            for partial_idx in range(len(partial_weights)):
                if partial_idx == smallest_partial_idx:
                    distribution.append({
                        'weight': rounded_smallest_weight,
                        'positions': rounded_smallest_positions,
                        'dums': smallest_partial_dums
                    })
                elif partial_idx in per_partial_dums:
                    distribution.append({
                        'weight': per_partial_weight[partial_idx],
                        'positions': per_partial_positions[partial_idx],
                        'dums': per_partial_dums[partial_idx]
                    })
                else:
                    distribution.append({'weight': 0, 'positions': 0, 'dums': []})

            return distribution
        
        # Normal case: sequential distribution (existing logic)
        # Keep split numbering per DUM (e.g. DUM 6 -> 6/1, 6/2),
        # independent of which partial index contains the split.
        split_counters = {}

        def next_split_id(dum_number):
            count = split_counters.get(dum_number, 0) + 1
            split_counters[dum_number] = count
            return f"{dum_number}/{count}"

        current_dum_idx = 0
        remaining_dum_weight = round(dums[0]['weight'], WEIGHT_DECIMALS) if dums else 0
        remaining_dum_positions = round(dums[0]['positions']) if dums else 0
        is_continuing_split = False  # Track if we're continuing a split DUM
        original_dum_weight_at_start = remaining_dum_weight  # Track original DUM weight at start of partial
        
        for partial_idx, partial_weight in enumerate(partial_weights):
            if partial_weight <= 0:
                distribution.append({'weight': 0, 'positions': 0, 'dums': []})
                continue
            # Comparaisons exactes: cible et cumul toujours arrondis à WEIGHT_DECIMALS
            partial_weight = round(partial_weight, WEIGHT_DECIMALS)

            # Calculate positions for this partial (safe division)
            if total_lta_weight > 0:
                partial_positions = round((partial_weight * total_lta_positions) / total_lta_weight)
            else:
                partial_positions = 0
            
            partial_dums = []
            weight_accumulated = 0
            positions_accumulated = 0
            
            # Fill DUMs until we reach the target weight
            while weight_accumulated < partial_weight and current_dum_idx < len(dums):
                weight_needed = round(partial_weight - weight_accumulated, WEIGHT_DECIMALS)
                
                if remaining_dum_weight <= weight_needed:
                    # Take entire remaining DUM (or remaining part of split DUM)
                    # Check if this is the ENTIRE DUM (not a split continuation)
                    # If remaining_dum_weight equals the original DUM weight at start, it's not a split
                    original_dum_weight = round(dums[current_dum_idx]['weight'], WEIGHT_DECIMALS)
                    # Check if this is actually a split: only if we're continuing a split AND the weight is less than original
                    is_actually_split = is_continuing_split and (abs(remaining_dum_weight - original_dum_weight_at_start) > 0.005)
                    
                    # Special case: If this is smallest partial with manual positions (exception case)
                    if (smallest_partial_idx is not None and partial_idx == smallest_partial_idx and 
                        smallest_partial_positions is not None and is_continuing_split):
                        # Exception case: Use manual positions for continuing split in smallest partial
                        positions_to_use = smallest_partial_positions
                    else:
                        # Normal case: Use remaining positions
                        positions_to_use = remaining_dum_positions
                    
                    # Round weight to 1 decimal place to avoid floating point errors
                    rounded_weight = round(remaining_dum_weight, WEIGHT_DECIMALS)
                    rounded_positions = round(positions_to_use)
                    
                    partial_dums.append({
                        'dum_number': dums[current_dum_idx]['number'],
                        'weight': rounded_weight,
                        'positions': rounded_positions,
                        'is_split': is_actually_split,  # Only true if it's actually a split continuation
                        'split_id': next_split_id(dums[current_dum_idx]['number']) if is_actually_split else ''
                    })
                    weight_accumulated = round(weight_accumulated + rounded_weight, WEIGHT_DECIMALS)
                    positions_accumulated += rounded_positions
                    
                    # Move to next DUM
                    current_dum_idx += 1
                    is_continuing_split = False
                    if current_dum_idx < len(dums):
                        remaining_dum_weight = round(dums[current_dum_idx]['weight'], WEIGHT_DECIMALS)
                        remaining_dum_positions = round(dums[current_dum_idx]['positions'])
                        original_dum_weight_at_start = remaining_dum_weight  # Reset for new DUM
                else:
                    # Split the DUM - this is the last DUM for this partial
                    # IMPORTANT: If this is the LAST partial, don't split - take entire remaining DUM
                    # This prevents the last DUM from being incorrectly marked as split
                    is_last_partial = (partial_idx == len(partial_weights) - 1)
                    
                    if is_last_partial:
                        # Last partial: take entire remaining DUM without splitting
                        # (even if weight is slightly more due to floating point)
                        rounded_weight = round(remaining_dum_weight, WEIGHT_DECIMALS)
                        rounded_positions = round(remaining_dum_positions)
                        
                        partial_dums.append({
                            'dum_number': dums[current_dum_idx]['number'],
                            'weight': rounded_weight,
                            'positions': rounded_positions,
                            'is_split': is_continuing_split,  # Only true if it was already split from previous partial
                            'split_id': next_split_id(dums[current_dum_idx]['number']) if is_continuing_split else ''
                        })
                        weight_accumulated = round(weight_accumulated + rounded_weight, WEIGHT_DECIMALS)
                        positions_accumulated += rounded_positions
                        
                        # Move to next DUM
                        current_dum_idx += 1
                        is_continuing_split = False
                        if current_dum_idx < len(dums):
                            remaining_dum_weight = round(dums[current_dum_idx]['weight'], WEIGHT_DECIMALS)
                            remaining_dum_positions = round(dums[current_dum_idx]['positions'])
                            original_dum_weight_at_start = remaining_dum_weight
                    else:
                        # Not last partial: split the DUM as before
                        # Special case: If next partial is smallest partial (exception case), calculate differently
                        next_partial_is_smallest = (smallest_partial_idx is not None and 
                                                    partial_idx + 1 == smallest_partial_idx and 
                                                    smallest_partial_positions is not None)
                        
                        if next_partial_is_smallest:
                            # Exception case: Next partial is smallest with manual positions
                            # This partial gets the remaining positions (total - manual positions)
                            # The smallest partial will get the manual positions
                            positions_for_split = remaining_dum_positions - smallest_partial_positions
                            # Ensure non-negative
                            positions_for_split = max(0, positions_for_split)
                        else:
                            # Normal case: Calculate positions proportionally to the REMAINING DUM's weight
                            if remaining_dum_weight > 0:
                                # Calculate positions based on weight ratio of remaining DUM part
                                positions_for_split = round((weight_needed / remaining_dum_weight) * remaining_dum_positions)
                            else:
                                positions_for_split = 0
                            
                            # Ensure positions don't exceed remaining DUM positions
                            positions_for_split = min(positions_for_split, remaining_dum_positions)
                        
                        # Ensure positions are non-negative
                        positions_for_split = max(0, positions_for_split)
                        
                        # Round weight and positions to avoid floating point errors
                        rounded_weight_needed = round(weight_needed, WEIGHT_DECIMALS)
                        rounded_positions_for_split = round(positions_for_split)
                        
                        partial_dums.append({
                            'dum_number': dums[current_dum_idx]['number'],
                            'weight': rounded_weight_needed,
                            'positions': rounded_positions_for_split,
                            'is_split': True,
                            'split_id': next_split_id(dums[current_dum_idx]['number'])
                        })
                        weight_accumulated = round(weight_accumulated + rounded_weight_needed, WEIGHT_DECIMALS)
                        positions_accumulated += rounded_positions_for_split
                        
                        # Update remaining DUM (round to avoid floating point errors)
                        remaining_dum_weight = round(remaining_dum_weight - rounded_weight_needed, WEIGHT_DECIMALS)
                        if next_partial_is_smallest:
                            # For exception case, remaining positions = manual positions
                            remaining_dum_positions = smallest_partial_positions
                        else:
                            remaining_dum_positions = round(remaining_dum_positions - rounded_positions_for_split)
                        is_continuing_split = True  # Mark that next partial continues this DUM
                        break
            
            # For exception case: use manual positions for smallest partial
            if smallest_partial_idx is not None and partial_idx == smallest_partial_idx and smallest_partial_positions is not None:
                final_positions = smallest_partial_positions
            else:
                final_positions = positions_accumulated  # Use actual accumulated positions from DUMs
            
            # Round accumulated weight to 1 decimal place
            rounded_weight_accumulated = round(weight_accumulated, WEIGHT_DECIMALS)
            rounded_final_positions = round(final_positions)
            
            distribution.append({
                'weight': rounded_weight_accumulated,
                'positions': rounded_final_positions,
                'dums': partial_dums
            })
        
        return distribution
    
    def _save_config(self):
        """Validate and save configuration"""
        try:
            # Validate LTA data first
            if not self.lta_data.get('dums') or self.lta_data.get('total_weight', 0) <= 0:
                messagebox.showerror(
                    "Erreur",
                    "Données LTA invalides.\n\n"
                    "Le LTA doit avoir:\n"
                    "- Un poids total > 0\n"
                    "- Au moins un DUM\n\n"
                    "Vérifiez le fichier Excel du LTA."
                )
                return
            
            # Collect data from forms
            partials = []
            changed_validated = []  # partiels déjà validés dont les lots ont changé
            total_weight_check = 0
            
            # First collect partial weights to calculate distribution
            partial_weights = []
            for form_data in self.partial_forms:
                try:
                    weight = float(form_data['weight_var'].get().strip())
                    partial_weights.append(weight)
                except ValueError:
                    messagebox.showerror("Erreur", f"Poids invalide pour Partiel {form_data['partial_number']}")
                    return
            
            # Get exception case positions if provided (same logic as in _update_distribution_preview)
            smallest_partial_positions = None
            smallest_partial_idx = None
            small_partial_indices = self._exception_partial_indices(partial_weights)
            is_exception_case = len(small_partial_indices) > 0
            small_partial_nums_set = [i + 1 for i in small_partial_indices]

            # For distribution: single small partial → use exception mode; multiple → normal mode
            if is_exception_case and len(small_partial_indices) == 1:
                single_pnum = small_partial_nums_set[0]
                try:
                    if single_pnum in self.exception_partial_vars:
                        pos_str = self.exception_partial_vars[single_pnum]['pos'].get().strip()
                        if pos_str:
                            smallest_partial_positions = int(pos_str)
                            smallest_partial_idx = small_partial_indices[0]
                except (ValueError, AttributeError):
                    pass  # If not valid, use normal calculation
            
            # Calculate DUM distribution automatically (with exception case parameters).
            # Blocage + partiel: le plus grand partiel ne reçoit que poids − poids bloqué de DUMs.
            dum_targets, blocage_idx = self._blocage_dum_targets(partial_weights)
            distribution = self._calculate_dum_distribution(dum_targets, smallest_partial_idx, smallest_partial_positions)

            # Blocage + partiel: la répartition doit être EXACTE — aucun poids de DUM non
            # attribué (sinon la Phase 1 refuse de modifier l'ED blocage).
            if blocage_idx is not None:
                assigned = sum(d['weight'] for pd in distribution for d in pd['dums'])
                unassigned = round(self.lta_data['total_weight'] - assigned, WEIGHT_DECIMALS)
                if abs(unassigned) > 0.005:
                    lta_total = round(self.lta_data['total_weight'] + self.blocked_weight, WEIGHT_DECIMALS)
                    messagebox.showerror(
                        "Répartition inexacte (blocage)",
                        f"{unassigned:.2f} kg de DUMs ne sont attribués à aucun partiel.\n\n"
                        f"Les poids des partiels ({sum(partial_weights):.2f} kg) doivent totaliser exactement "
                        f"le poids LTA ({lta_total:.2f} kg = DUMs {self.lta_data['total_weight']:.2f} + "
                        f"bloqué {self.blocked_weight} kg)."
                    )
                    return

            # Build partials configuration using calculated distribution
            for idx, form_data in enumerate(self.partial_forms):
                partial_num = form_data['partial_number']
                is_small_partial = partial_num in small_partial_nums_set

                # Validate required fields
                weight = form_data['weight_var'].get().strip()
                ds_serie_full = form_data['ds_serie_var'].get().strip()
                location = form_data['location_var'].get().strip()
                
                # Exception partials don't need Location (handled at airport), but DS Série IS required
                if is_exception_case and is_small_partial:
                    if not all([weight, ds_serie_full]):
                        messagebox.showerror(
                            "Validation",
                            f"Partiel {partial_num}: Poids et DS Série sont requis"
                        )
                        return
                else:
                    if not all([weight, ds_serie_full, location]):
                        messagebox.showerror(
                            "Validation",
                            f"Partiel {partial_num}: Tous les champs sont requis (Poids, DS Série, Lieu de Chargement)"
                        )
                        return
                
                # Validate and parse DS Série (required for all partials)
                if ds_serie_full:
                    ds_serie_normalized = normalize_ds_series(ds_serie_full)
                    is_valid, err_msg = validate_ds_series(ds_serie_normalized)
                    if not is_valid:
                        messagebox.showerror("Validation", f"Partiel {partial_num}: DS Série - {err_msg}")
                        return
                    parts = ds_serie_normalized.split()
                    ds_serie = parts[0] if parts else ""
                    ds_cle = parts[1] if len(parts) > 1 else ""
                else:
                    # Should not reach here due to required fields check above
                    ds_serie = ''
                    ds_cle = ''
                
                # Validate location (skip for exception partials)
                if not (is_exception_case and is_small_partial):
                    is_valid, err_msg = validate_location(location)
                    if not is_valid:
                        messagebox.showerror("Validation", f"Partiel {partial_num}: Lieu - {err_msg}")
                        return
                
                # Validate weight
                try:
                    weight_float = float(weight)
                    total_weight_check += weight_float
                except ValueError:
                    extra = ""
                    if _looks_like_weight_ds_fields_swapped(weight, ds_serie_full):
                        extra = "\n\nLes champs « Poids (kg) » et « DS Série » semblent inversés."
                    messagebox.showerror(
                        "Validation",
                        f"Partiel {partial_num}: Poids invalide (nombre en kg uniquement).{extra}"
                    )
                    return
                
                # Get DUMs from calculated distribution
                partial_dist = distribution[idx]
                selected_dums = []
                
                for dum_info in partial_dist['dums']:
                    selected_dums.append({
                        'dum_number': dum_info['dum_number'],
                        'weight': dum_info['weight'],
                        'positions': dum_info['positions'],
                        'is_split': dum_info['is_split'],
                        'split_id': dum_info.get('split_id', '')
                    })
                
                # Validate distribution has DUMs (exception partial has none - handled at airport)
                if not selected_dums and not (is_exception_case and is_small_partial):
                    messagebox.showerror(
                        "Validation",
                        f"Partiel {partial_num}: Aucun DUM assigné par distribution automatique"
                    )
                    return
                
                # For multi-smallest exception small partials: use user-filled positions
                if is_exception_case and is_small_partial and len(small_partial_indices) > 1:
                    vars_ = self.exception_partial_vars.get(partial_num, {})
                    pos_str = vars_.get('pos', tk.StringVar()).get().strip() if vars_ else ''
                    try:
                        actual_positions = int(pos_str) if pos_str else partial_dist['positions']
                    except (ValueError, TypeError):
                        actual_positions = partial_dist['positions']
                else:
                    actual_positions = partial_dist['positions']

                new_partial = {
                    'partial_number': partial_num,
                    'weight': weight_float,
                    'positions': actual_positions,
                    'ds_serie': ds_serie,
                    'ds_cle': ds_cle,
                    'loading_location': location,
                    'dums': selected_dums
                }

                # Keep the progress already recorded for this partial (Phase 1 checkpoint
                # 'ds_validated', signed series 'signed_series') when its DS is unchanged:
                # re-saving the config to fix a typo (e.g. an airport reference) used to wipe
                # them -> Phase 1 redid the ED and Phase 2 skipped the Préapurement DS.
                old_partial = next(
                    (p for p in (self.existing_config or {}).get('partials', [])
                     if p.get('partial_number') == partial_num), None)
                if (old_partial and str(old_partial.get('ds_serie', '')) == str(ds_serie)
                        and str(old_partial.get('ds_cle', '')).upper() == str(ds_cle).upper()):
                    done = {k: old_partial[k] for k in ('ds_validated', 'signed_series') if old_partial.get(k)}
                    if done and self._lots_signature(old_partial) != self._lots_signature(new_partial):
                        # L'ED de ce partiel est déjà validé dans BADR avec l'ANCIENNE répartition:
                        # ses lots ne correspondent plus aux nouveaux DUMs.
                        changed_validated.append((partial_num, done, old_partial, new_partial))
                    new_partial.update(done)

                partials.append(new_partial)

            if changed_validated and not self._confirm_changed_validated_partials(changed_validated, partials):
                return
            
            # For multi-smallest exception: fix big partial positions =
            # total_positions - sum(exception partial positions)
            if is_exception_case and len(small_partial_indices) > 1:
                total_exc_pos = sum(p['positions'] for p in partials if p['partial_number'] in small_partial_nums_set)
                remaining_pos = self.lta_data['total_positions'] - total_exc_pos
                big_parts = [p for p in partials if p['partial_number'] not in small_partial_nums_set]
                big_total_w = sum(p['weight'] for p in big_parts) or 1.0
                for p in partials:
                    if p['partial_number'] not in small_partial_nums_set:
                        p['positions'] = round(remaining_pos * p['weight'] / big_total_w)

            # Validate weight tolerance (allow 1% difference).
            # Blocage: les poids des vols incluent le poids bloqué, absent du total DUMs.
            dums_weight_check = total_weight_check - self.blocked_weight
            weight_diff = abs(dums_weight_check - self.lta_data['total_weight'])
            weight_tolerance = self.lta_data['total_weight'] * 0.01

            if weight_diff > weight_tolerance:
                blocage_note = (f" − {self.blocked_weight} kg bloqués = {dums_weight_check:.2f} kg"
                                if self.blocked_weight > 0 else "")
                response = messagebox.askyesno(
                    "Attention",
                    f"La somme des poids partiels ({total_weight_check} kg{blocage_note}) ne correspond pas exactement au poids total des DUMs ({self.lta_data['total_weight']} kg).\n\n"
                    f"Différence: {weight_diff:.2f} kg\n\n"
                    "Continuer quand même?"
                )
                if not response:
                    return
            
            # Detect split DUMs from distribution
            split_dums = {}
            for partial in partials:
                for dum in partial['dums']:
                    if dum['is_split']:
                        dum_num = str(dum['dum_number'])
                        if dum_num not in split_dums:
                            split_dums[dum_num] = {
                                'total_weight': 0,
                                'splits': []
                            }
                        
                        split_dums[dum_num]['total_weight'] += dum['weight']
                        split_dums[dum_num]['splits'].append({
                            'partial': partial['partial_number'],
                            'split_id': dum['split_id'],
                            'weight': dum['weight'],
                            'positions': dum['positions']
                        })
            
            # Detect exception case: any partial weight < max DUM weight
            # (already computed above as small_partial_nums_set; re-confirm here for clarity)
            # is_exception_case and small_partial_nums_set are already set above.

            # For exception case, validate per-partial airport references and positions
            exception_airport_refs = {}    # {str(partial_num): reference}
            exception_positions_map = {}   # {str(partial_num): int}

            if is_exception_case:
                for pnum in small_partial_nums_set:
                    vars_ = self.exception_partial_vars.get(pnum, {})
                    ref_val = vars_.get('ref', tk.StringVar()).get().strip() if vars_ else ''
                    pos_str = vars_.get('pos', tk.StringVar()).get().strip() if vars_ else ''

                    if not ref_val:
                        messagebox.showerror(
                            "Validation",
                            f"Partiel {pnum} (exception): Veuillez renseigner la référence créée à l'aéroport"
                        )
                        return

                    if not pos_str:
                        messagebox.showerror(
                            "Validation",
                            f"Partiel {pnum} (exception): Veuillez renseigner les positions"
                        )
                        return

                    try:
                        pos_int = int(pos_str)
                        if pos_int <= 0:
                            raise ValueError("Positions must be positive")
                    except ValueError:
                        messagebox.showerror(
                            "Validation",
                            f"Partiel {pnum} (exception): Positions invalides (doit être un nombre > 0)"
                        )
                        return

                    exception_airport_refs[str(pnum)] = ref_val
                    exception_positions_map[str(pnum)] = pos_int

            # Fix split DUM positions for multi-smallest exception case:
            # - exception pieces → user-declared positions
            # - big-partial pieces → total_DUM_orig_positions - sum(exception_user_positions)
            # This ensures DUM-level positions are consistent with partial-level positions.
            if is_exception_case and len(small_partial_indices) > 1 and exception_positions_map:
                # Collect all split DUM pieces from partials
                dum_pieces = {}
                for p_idx, partial in enumerate(partials):
                    for d_idx, dum in enumerate(partial['dums']):
                        if dum['is_split']:
                            dnum = dum['dum_number']
                            if dnum not in dum_pieces:
                                dum_pieces[dnum] = []
                            dum_pieces[dnum].append({
                                'partial_num': partial['partial_number'],
                                'p_idx': p_idx,
                                'd_idx': d_idx,
                                'orig_pos': dum['positions'],
                                'weight': dum['weight'],
                            })

                for dnum, pieces in dum_pieces.items():
                    exc_pieces = [p for p in pieces if str(p['partial_num']) in exception_positions_map]
                    if not exc_pieces:
                        continue
                    big_pieces = [p for p in pieces if str(p['partial_num']) not in exception_positions_map]
                    total_orig = sum(p['orig_pos'] for p in pieces)
                    exc_user_sum = sum(exception_positions_map[str(p['partial_num'])] for p in exc_pieces)
                    remaining = total_orig - exc_user_sum

                    # Correct partials DUM entries
                    for p in exc_pieces:
                        partials[p['p_idx']]['dums'][p['d_idx']]['positions'] = exception_positions_map[str(p['partial_num'])]
                    if len(big_pieces) == 1:
                        partials[big_pieces[0]['p_idx']]['dums'][big_pieces[0]['d_idx']]['positions'] = remaining
                    elif len(big_pieces) > 1:
                        big_total_w = sum(p['weight'] for p in big_pieces) or 1.0
                        for p in big_pieces:
                            partials[p['p_idx']]['dums'][p['d_idx']]['positions'] = round(
                                remaining * p['weight'] / big_total_w
                            )

                    # Correct split_dums entries (same values)
                    dum_str = str(dnum)
                    if dum_str in split_dums:
                        big_total_w_s = sum(p['weight'] for p in big_pieces) or 1.0
                        for s in split_dums[dum_str]['splits']:
                            if str(s['partial']) in exception_positions_map:
                                s['positions'] = exception_positions_map[str(s['partial'])]
                            elif len(big_pieces) == 1:
                                s['positions'] = remaining
                            else:
                                piece = next((p for p in big_pieces if p['partial_num'] == s['partial']), None)
                                if piece:
                                    s['positions'] = round(remaining * piece['weight'] / big_total_w_s)

            # Build config
            config = {
                'lta_reference': self._get_lta_reference(),
                'lta_total_weight': self.lta_data['total_weight'],
                'lta_total_positions': self.lta_data['total_positions'],
                'partial_type': 'exception' if is_exception_case else 'normal',
                'partials': partials,
                'split_dums': split_dums
            }

            # Blocage + partiel: partiel fusionné avec le blocage (son ED existant sera
            # MODIFIÉ en Phase 1, pas créé) et poids bloqué déduit de ses DUMs.
            if blocage_idx is not None:
                config['blocage_partial_number'] = self.partial_forms[blocage_idx]['partial_number']
                config['blocage_weight'] = self.blocked_weight
                config['blocage_lta_total'] = self.blocage_lta_total

            # Add exception case fields if applicable
            if is_exception_case:
                first_pnum = sorted(small_partial_nums_set)[0]
                # New multi-partial fields
                config['smallest_partial_numbers'] = sorted(small_partial_nums_set)
                config['smallest_partial_airport_references'] = exception_airport_refs
                config['smallest_partial_positions_map'] = exception_positions_map
                # Backward-compat single-value fields (first small partial)
                config['smallest_partial_number'] = first_pnum
                config['smallest_partial_airport_reference'] = exception_airport_refs.get(str(first_pnum), '')
                config['smallest_partial_positions'] = exception_positions_map.get(str(first_pnum), 0)
            
            # Save config
            success = save_lta_partial_config(
                self.lta_folder_path,
                self.folder_name,
                config
            )
            
            if success:
                self.config_saved = True
                messagebox.showinfo("Succès", "Configuration sauvegardée!")
                self.dialog.destroy()
            else:
                messagebox.showerror("Erreur", "Impossible de sauvegarder la configuration")
                
        except Exception as e:
            logger.error(f"Error saving partial config: {e}", exc_info=True)
            messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde:\n{e}")
    
    @staticmethod
    def _lots_signature(partial):
        """Lots de l'ED d'un partiel: [(DUM, split_id, poids)] — compare deux répartitions."""
        return sorted((int(d.get('dum_number', 0)), str(d.get('split_id') or ''),
                       round(float(d.get('weight', 0)), WEIGHT_DECIMALS))
                      for d in partial.get('dums', []))

    def _confirm_changed_validated_partials(self, changed, partials):
        """
        Un partiel dont l'ED est déjà validé (checkpoint) reçoit une autre répartition de DUMs:
        l'ED de BADR garde les anciens lots. Demande quoi faire.
          Oui     → garder le checkpoint (l'ED sera corrigé à la main dans BADR)
          Non     → effacer le checkpoint: la Phase 1 créera de nouveau l'ED de ce partiel
          Annuler → ne pas sauvegarder
        """
        def fmt(dums):
            return ", ".join(f"DUM {d['dum_number']}{(' ' + d['split_id']) if d.get('split_id') else ''}"
                             f"={float(d['weight']):.2f}kg" for d in dums)

        lines = []
        for num, done, old, new in changed:
            lines.append(f"Partiel {num} — ED déjà validé: {done.get('ds_validated') or done.get('signed_series')}\n"
                         f"  lots de l'ED (ancienne répartition): {fmt(old.get('dums', []))}\n"
                         f"  nouvelle répartition: {fmt(new.get('dums', []))}")
        answer = messagebox.askyesnocancel(
            "ED déjà validé avec une autre répartition",
            "La répartition des DUMs a changé pour un partiel dont l'Etat de Dépotage est déjà validé "
            "dans BADR. Ses lots ne correspondent plus:\n\n" + "\n\n".join(lines) +
            "\n\nOui = garder l'ED validé (corrigez ses lots à la main dans BADR avant la Phase 2)"
            "\nNon = oublier cet ED: la Phase 1 en créera un nouveau (annulez l'ancien dans BADR)"
            "\nAnnuler = ne pas sauvegarder",
            parent=self.dialog)
        if answer is None:
            return False
        if answer is False:
            numbers = {num for num, *_ in changed}
            for partial in partials:
                if partial['partial_number'] in numbers:
                    partial.pop('ds_validated', None)
                    partial.pop('signed_series', None)
        return True

    def _get_lta_reference(self):
        """Get LTA reference from LTA file and clean leading zeros"""
        try:
            lta_file_patterns = [
                f"{self.folder_name}.txt",
                f"{self.folder_name.replace(' ', '')}.txt",
                f"{self.folder_name.lower().replace(' ', '')}.txt"
            ]
            
            for pattern in lta_file_patterns:
                lta_file = os.path.join(self.lta_folder_path, pattern)
                if os.path.exists(lta_file):
                    with open(lta_file, 'r', encoding='utf-8') as f:
                        lines = f.readlines()
                    if len(lines) >= 4:
                        reference = lines[3].strip()  # Line 4 (index 3)
                        # Remove /1 suffix if present
                        if reference.endswith('/1'):
                            reference = reference[:-2]
                        
                        # Clean leading zeros from the first part (before dash)
                        # Example: "065-123456" -> "65-123456"
                        if '-' in reference:
                            parts = reference.split('-', 1)
                            if len(parts) == 2:
                                # Remove leading zeros from first part
                                first_part = parts[0].lstrip('0') or '0'  # Keep at least one digit
                                reference = f"{first_part}-{parts[1]}"
                        
                        return reference
            
            return "UNKNOWN"
            
        except Exception as e:
            logger.error(f"Error getting LTA reference: {e}")
            return "UNKNOWN"
