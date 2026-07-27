import sys
import sqlite3
import os
import csv
import json
import traceback
import re
from datetime import datetime
from collections import defaultdict

try:
    import pandas as pd
    from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                                   QHBoxLayout, QPushButton, QTableWidget, 
                                   QTableWidgetItem, QFileDialog, QLabel, 
                                   QHeaderView, QMessageBox, QTabWidget, QProgressBar,
                                   QLineEdit, QComboBox, QCheckBox, QGroupBox, 
                                   QDateEdit, QSpinBox, QRadioButton, QButtonGroup,
                                   QListView)
    from PySide6.QtCore import Qt, QThread, Signal, QDate, QTimer
    from PySide6.QtGui import QColor, QStandardItemModel, QStandardItem
except ImportError:
    print("BŁĄD: Brak bibliotek! Uruchom w konsoli: pip install PySide6 pandas openpyxl")
    sys.exit()

class CheckableComboBox(QComboBox):
    """
    Rozwijana lista z checkboxami – pozwala zaznaczyć wiele wydziałów.
    Zaznaczenie „Wszystkie" synchronizuje całą listę.
    checkedItems() zwraca [] gdy wybrano „Wszystkie", lub listę nazw.
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setEditable(True)
        self.lineEdit().setReadOnly(True)
        self.lineEdit().setFocusPolicy(Qt.NoFocus)
        self.lineEdit().setStyleSheet("background: transparent; border: none;")
        self._model = QStandardItemModel(self)
        self.setModel(self._model)
        list_view = QListView(self)
        list_view.setSelectionMode(QListView.NoSelection)
        self.setView(list_view)
        self._skip_hide = False
        self.view().pressed.connect(self._on_item_pressed)
        self._update_display()

    def hidePopup(self):
        if self._skip_hide:
            self._skip_hide = False
            return
        super().hidePopup()

    def _on_item_pressed(self, index):
        self._skip_hide = True
        item = self._model.itemFromIndex(index)
        if not item:
            return
        is_wszystkie = (index.row() == 0)
        if is_wszystkie:
            new_state = Qt.Checked if item.checkState() != Qt.Checked else Qt.Unchecked
            item.setCheckState(new_state)
            for i in range(1, self._model.rowCount()):
                self._model.item(i).setCheckState(new_state)
        else:
            new_state = Qt.Unchecked if item.checkState() == Qt.Checked else Qt.Checked
            item.setCheckState(new_state)
            all_checked = all(
                self._model.item(i).checkState() == Qt.Checked
                for i in range(1, self._model.rowCount())
            )
            w_item = self._model.item(0)
            if w_item:
                w_item.setCheckState(Qt.Checked if all_checked else Qt.Unchecked)
        self._update_display()

    def _update_display(self):
        checked = self.checkedItems()
        if not checked:
            self.lineEdit().setText("Wszystkie")
        elif len(checked) <= 4:
            self.lineEdit().setText(", ".join(checked))
        else:
            self.lineEdit().setText(f"Wybrano: {len(checked)}")

    def addItem(self, text, data=None):
        item = QStandardItem(text)
        item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
        item.setCheckState(Qt.Checked if text == "Wszystkie" else Qt.Unchecked)
        self._model.appendRow(item)
        self._update_display()

    def addItems(self, texts):
        for text in texts:
            self.addItem(text)

    def clear(self):
        self._model.clear()
        self._update_display()

    def checkedItems(self):
        """Zwraca [] gdy 'Wszystkie' zaznaczone, lub listę zaznaczonych wydziałów."""
        if self._model.rowCount() == 0:
            return []
        w = self._model.item(0)
        if w and w.checkState() == Qt.Checked:
            return []
        return [
            self._model.item(i).text()
            for i in range(1, self._model.rowCount())
            if self._model.item(i).checkState() == Qt.Checked
        ]


class BaanWorker(QThread):
    progress = Signal(int, str)
    finished = Signal(dict, int, dict) 
    error = Signal(str)

    REMOVE_MAP = str.maketrans('', '', "".join(chr(i) for i in range(32)) + chr(127) + "\"'")
    DATE_RGX_1 = re.compile(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})')
    DATE_RGX_2 = re.compile(r'(\d{1,2})[./-](\d{1,2})[./-](\d{4})')

    def __init__(self, filepath, db_path, action="load", sequence_dir="", use_sequence=False, fetch_results=True, build_integration=True, potrzeby_config=None, variant_cr_filter="Wszystkie"):
        super().__init__()
        self.filepath = filepath
        self.db_path = db_path
        self.action = action 
        self.sequence_dir = sequence_dir
        self.use_sequence = use_sequence
        self.fetch_results = fetch_results
        self.build_integration = build_integration
        self.potrzeby_config = potrzeby_config or {'active': False}
        self.variant_cr_filter = variant_cr_filter
        self.is_cancelled = False
        self.result_data = {}

    def cancel(self):
        self.is_cancelled = True

    def get_base_op(self, op_string):
        if not op_string: return ""
        return str(op_string).split('/')[0].strip()

    @staticmethod
    def extract_file_date(path):
        if isinstance(path, list): path = path[0] if path else ""
        if not path or not os.path.exists(path): return datetime.now().strftime('%Y-%m-%d')
        try:
            with open(path, 'r', encoding='cp1250', errors='ignore') as f:
                for _ in range(15):
                    line = f.readline()
                    if not line: break
                    m = re.search(r'Data\s*:\s*(\d{2,4}/\d{2}/\d{2,4}(?:\s*\[\d{2}:\d{2}\])?)', line, re.IGNORECASE)
                    if m: return m.group(1).strip()
        except: pass
        try: return datetime.fromtimestamp(os.path.getmtime(path)).strftime('%Y-%m-%d %H:%M')
        except: return datetime.now().strftime('%Y-%m-%d')

    @staticmethod
    def parse_bom_lines(task_path, progress_cb=None, is_cancelled_cb=None):
        """
        Parsuje plik Zestawienia BOM (format Baan/Network, wielowierszowy nagłówek '|').
        DOKŁADNIE ta sama logika ("Inteligentny Skaner") co przycisk '1. BOM'
        w zakładce BAZA DANYCH I SŁOWNIKI — wydzielona tutaj jako metoda statyczna,
        żeby móc jej użyć ponownie (np. w zakładce PORÓWNANIE ZESTAWIEŃ) bez duplikowania kodu.

        Zwraca listę krotek:
        (parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik)
        """
        fast_map = BaanWorker.REMOVE_MAP
        data = []
        current_parent = None
        c_lin, c_poz, c_opis, c_tp, c_def, c_waz, c_ilosc, c_jm, c_brk, c_mag, c_opr, c_lvl = 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, -1
        if progress_cb: progress_cb(5, "Analiza nagłówków BOM (Inteligentny Skaner)...")

        with open(task_path, 'r', encoding='cp1250', errors='replace') as f:
            lines = f.read().splitlines()

        # Pre-skaner odnajdujący kolumny
        # Plik BOM ma dwuwierszowy nagłówek, np.:
        #   wiersz 1: |Lin. |Poz | Opis  |Tp  |Dat    | Data    |No.ol|Ilość netto|...
        #   wiersz 2: |     |    |       |pz  |efek   |ważności |Un.  |           |...
        # Strategia: skanujemy OBA wiersze nagłówka dla wszystkich kolumn OPRÓCZ c_tp,
        # który ustawiamy TYLKO z pierwszego wiersza (żeby "pz" z wiersza 2 nie nadpisało indeksu).
        header_found = False
        header_line_indices = []

        for line_no, line in enumerate(lines[:150]):
            if "|" in line and not line.startswith("---"):
                p_low = [x.translate(fast_map).strip().lower() for x in line.split("|")]
                joined = " ".join(p_low)
                is_header_row = any(kw in joined for kw in ('lin', ' poz', ' tp ', 'opis', 'level', ' jm', 'mag', 'opr', 'efek', 'ważn', 'wazn'))
                if is_header_row:
                    header_line_indices.append(line_no)
                    header_found = True
                elif header_found and header_line_indices and (line_no - header_line_indices[-1]) > 2:
                    break

        first_header_line_no = header_line_indices[0] if header_line_indices else -1
        tp_set = False  # c_tp ustawiamy tylko raz — z pierwszego wiersza nagłówka

        for line_no, line in enumerate(lines[:150]):
            if "|" not in line or line.startswith("---"):
                continue
            # Przetwarzamy tylko wiersze należące do nagłówka
            if header_line_indices and line_no not in header_line_indices:
                continue
            is_first_header = (line_no == first_header_line_no)
            p = [x.translate(fast_map).strip().lower() for x in line.split("|")]
            for idx, h in enumerate(p):
                hc = ' '.join(h.replace('.', '').split())
                if not hc: continue
                if hc in ('lin', 'lin.'): c_lin = idx
                elif hc in ('poz', 'pozycja'): c_poz = idx
                elif hc == 'opis': c_opis = idx
                elif hc in ('tp', 'typ') and is_first_header and not tp_set:
                    c_tp = idx; tp_set = True  # Tp TYLKO z pierwszego wiersza nagłówka
                elif 'efek' in hc or 'data ef' in hc: c_def = idx
                elif ('wa' in hc and ('zn' in hc or 'źn' in hc)) or 'data wa' in hc or 'ważn' in hc: c_waz = idx
                elif hc in ('il', 'ilo', 'ilnet', 'ilosc', 'ilość') or 'ilość' in hc or 'ilosc' in hc: c_ilosc = idx
                elif hc in ('jm', 'j m', 'jedn'): c_jm = idx
                elif hc in ('brk', 'braki', 'brak'): c_brk = idx
                elif 'mag' in hc: c_mag = idx
                elif 'opr' in hc or 'oper' in hc: c_opr = idx
                elif hc in ('level', 'poziom', 'lvl'): c_lvl = idx

        if progress_cb: progress_cb(10, "Wczytywanie strumieniowe pliku BOM...")
        for i, line in enumerate(lines):
            if is_cancelled_cb and is_cancelled_cb(): raise Exception("Operacja przerwana.")
            if "Pozycja produkowana" in line:
                parts = line.split(":")
                if len(parts) > 1: current_parent = parts[1].strip().split()[0].translate(fast_map).strip()
            elif "|" in line and not line.startswith("---"):
                p_orig = [x.translate(fast_map).strip() for x in line.split("|")]

                # POPRAWKA: Inteligentne pobranie "Level" bez niszczenia numeracji kolumn
                if c_lvl != -1 and c_lvl < len(p_orig):
                    lvl_plik = p_orig[c_lvl]
                else:
                    temp_p = list(p_orig)
                    while temp_p and temp_p[-1] == '': temp_p.pop(-1)
                    lvl_plik = temp_p[-1] if temp_p else ""

                p = list(p_orig)
                while len(p) < max(25, c_opr+2, c_lvl+2): p.append("")
                child = p[c_poz]

                if child and child.lower() not in ('poz', 'pozycja') and not child.startswith('-') and current_parent:
                    if p[c_lin].lower() in ('lin', 'lin.'): continue
                    if 'efek' in p[c_def].lower() or 'wa' in p[c_waz].lower(): continue

                    d_efek = p[c_def]
                    d_wazn = p[c_waz]

                    if d_efek and not re.search(r'\d{2,4}[/.\-]\d{1,2}[/.\-]\d{1,4}', d_efek): d_efek = ""
                    if d_wazn and not re.search(r'\d{2,4}[/.\-]\d{1,2}[/.\-]\d{1,4}', d_wazn): d_wazn = ""

                    # POPRAWKA: Normalizacja wartości Tp z BOM
                    # Jeśli do c_tp trafiła data (problem z dwuwierszowym nagłówkiem) - czyścimy
                    raw_tp = p[c_tp]
                    if re.search(r'\d{2,4}[/.\-]\d{1,2}[/.\-]\d{1,4}', raw_tp):
                        raw_tp = ""  # Data zamiast Tp - czyścimy
                    raw_tp_low = raw_tp.lower()
                    if raw_tp_low.startswith('zak') or 'zakup' in raw_tp_low or raw_tp_low == 'b':
                        norm_tp = "Zakup"
                    elif raw_tp_low.startswith('pro') or 'produ' in raw_tp_low or raw_tp_low == 'p':
                        norm_tp = "Produ"
                    else:
                        norm_tp = raw_tp  # Zostawiamy oryginał jeśli nie rozpoznano

                    data.append((
                        current_parent, p[c_lin], child, p[c_opis], norm_tp, d_efek, d_wazn,
                        p[c_ilosc], p[c_jm], p[c_brk], p[c_mag], p[c_opr], lvl_plik
                    ))
            if i > 0 and i % 25000 == 0 and progress_cb: progress_cb(15, f"Analiza BOM: linia {i}...")

        return data

    @staticmethod
    def build_unique_items(all_rows, cr_list, kto_raw, firmy_raw, mal_raw, tj_raw):
        """
        Buduje słownik unikalnych pozycji (Indeks Surowy/Blank, Typ, Złączony Przepływ,
        Magazyn WIP/Mag, Dostawca...) na podstawie surowych wierszy BOM oraz słowników
        (CR/KTO/FIRMY/MALOWANIE/TECH). DOKŁADNIE ta sama logika co budowanie
        'master_items_cache' (💎 Baza Pozycji Master) w głównym potoku Zestawienia —
        wydzielona jako metoda statyczna do ponownego użycia (np. w zakładce
        PORÓWNANIE ZESTAWIEŃ) bez duplikowania kodu.

        Zwraca: dict {item: (sur, item, opis, typ, flow, cr, wip, s_code, s_name, defek, dwazn, jm, lvl)}
        """
        wip_to_wydzial = {str(row[4]).strip().upper(): str(row[0]).strip().upper() for row in cr_list if str(row[4]).strip()}

        kto_dict = {}
        for k in kto_raw:
            clean_flows = [f for f in str(k[1]).split('/') if not f.lower().startswith(('pl2', 'pl3', 'plc'))]
            kto_dict[k[0]] = ('/'.join(clean_flows), k[2])

        firmy_dict = {row[0]: (row[1], row[2]) for row in firmy_raw}
        mal_dict = {row[0]: (row[1], row[2]) for row in mal_raw}
        tj_dict_master = {tj[0]: (tj[1], tj[3]) for tj in tj_raw}

        item_type_map = {}
        for r in all_rows: item_type_map[r[2]] = str(r[4]).lower().strip()
        for m, vals in mal_dict.items(): item_type_map[m] = str(vals[1]).lower().strip()
        for k, vals in kto_dict.items():
            if vals[1]: item_type_map[k] = str(vals[1]).lower().strip()

        items_dict = {}
        all_parents_set = set()
        for r in all_rows:
            all_parents_set.add(r[0])
            child = r[2]
            if child not in items_dict:
                items_dict[child] = {'opis': r[3], 'tp': r[4], 'defek': r[5], 'dwazn': r[6], 'jm': r[8], 'mag': r[10], 'lvl': r[12]}

        for r in all_rows:
            parent = r[0]
            if parent not in items_dict:
                items_dict[parent] = {'opis': '', 'tp': '', 'defek': '', 'dwazn': '', 'jm': '', 'mag': '', 'lvl': ''}

        unique_items = {}
        for it, d in items_dict.items():
            if not it: continue
            sur, _ = mal_dict.get(it, ("", ""))
            it_type = item_type_map.get(it, d['tp'])

            if not it_type and it in all_parents_set:
                it_type = "produkowany"

            sur_type = item_type_map.get(sur, "") if sur else ""

            flow_it, _ = kto_dict.get(it, ("", ""))
            flow_sur, _ = kto_dict.get(sur, ("", ""))

            # 1. Główny warunek: Jeśli pozycja główna (pomalowana) to zakup -> przepływ to tylko "zak"
            if it_type.startswith("zaku") or it_type.startswith("zak"):
                combined_flow = "zak"

            # 2. Jeśli pozycja główna to produkcja i posiada detal surowy
            elif sur:
                flows_list = []

                # Sprawdzamy czym jest detal surowy.
                # POPRAWKA v6.89: Jeśli nie mamy ŻADNEJ informacji o typie Indeksu Surowego
                # (nie jest oznaczony jako "produkowany" w KTO/BOM ani nie ma własnego przepływu
                # w KTO), domyślnie traktujemy go jako ZAKUP. Samo istnienie osobnego Indeksu
                # Surowego (blanku) wskazuje, że jest on kupowany - wcześniej, gdy dany indeks
                # surowy nie występował jako samodzielna pozycja z Tp=Zakup w KONKRETNYM pliku
                # BOM (np. bo w tym eksporcie nie było go jako osobnej linii), przepływ "zak"
                # był gubiony, mimo że nic nie wskazywało na to, że jest produkowany.
                sur_is_known_produced = sur_type.startswith("produ") or bool(flow_sur)
                if sur_type.startswith("zaku") or sur_type.startswith("zak"):
                    flows_list.append("zak")
                elif flow_sur:
                    flows_list.extend(flow_sur.split('/'))
                elif not sur_is_known_produced:
                    flows_list.append("zak")

                # Dodajemy przepływ z pozycji głównej (np. P3)
                if flow_it:
                    flows_list.extend(flow_it.split('/'))

                # Usuwamy duplikaty, zachowując kolejność (łączy zak + P3 w "zak/P3", a P3 + P3 w samo "P3")
                unique_flows = []
                for f in flows_list:
                    f_clean = f.strip()
                    if f_clean and f_clean not in unique_flows:
                        unique_flows.append(f_clean)

                combined_flow = "/".join(unique_flows)

            # 3. Brak detalu surowego, pozycja główna to produkcja
            else:
                combined_flow = flow_it

            bom_mag = d.get('mag', '')
            main_cr = wip_to_wydzial.get(bom_mag.upper(), "")

            supp = firmy_dict.get(it, ("", ""))
            if sur and not supp[0]: supp = firmy_dict.get(sur, ("", ""))

            opis = d['opis']
            if not opis and it in tj_dict_master: opis = tj_dict_master[it][0]

            if not opis and it in all_parents_set:
                opis = "[Wyrób Nadrzędny - Brak opisu w TJ/BOM]"

            jm = d['jm']
            if not jm and it in tj_dict_master: jm = tj_dict_master[it][1]

            unique_items[it] = (sur, it, opis, it_type, combined_flow, main_cr, bom_mag, supp[0], supp[1], d.get('defek', ''), d.get('dwazn', ''), jm, d.get('lvl', ''))

        return unique_items

    def run(self):
        try:
            matched_top_levels = 0
            conn = sqlite3.connect(self.db_path)
            conn.execute("PRAGMA synchronous = OFF")
            conn.execute("PRAGMA journal_mode = MEMORY")
            cursor = conn.cursor()
            fast_map = self.REMOVE_MAP

            if self.action == "startup_load":
                self.progress.emit(10, "Skanowanie pamięci na dysku...")
                try: cursor.execute("CREATE TABLE IF NOT EXISTS metadata (key TEXT PRIMARY KEY, value TEXT)")
                except: pass
                timestamps_dict = {row[0]: row[1] for row in cursor.execute("SELECT key, value FROM metadata").fetchall()}
                
                try: matched_top_levels = cursor.execute("SELECT COUNT(*) FROM integrated_cache WHERE c0 = '1'").fetchone()[0]
                except: matched_top_levels = 0

                self.progress.emit(50, "Pobieranie struktur z pamięci do podglądu...")
                def fetch_safe(query):
                    try: return cursor.execute(query).fetchall()
                    except: return []

                self.result_data = {
                    'raw': fetch_safe("SELECT parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik FROM bom_flat LIMIT 500"),
                    'tj': fetch_safe("SELECT * FROM tj_flat LIMIT 500"),
                    'cr': fetch_safe("SELECT * FROM cr_flat"),
                    'kto': fetch_safe("SELECT * FROM kto_flat"),
                    'firmy': fetch_safe("SELECT * FROM firmy_flat"),
                    'mal': fetch_safe("SELECT * FROM mal_flat"),
                    'integrated': fetch_safe("SELECT * FROM integrated_cache LIMIT 500"),
                    'master_items': fetch_safe("SELECT * FROM master_items_cache LIMIT 500"),
                    'seq_variants': [r[0] for r in fetch_safe("SELECT variant FROM seq_flat")],
                    'potrzeby': fetch_safe("SELECT s.vin9, s.seria, s.model, s.variant, s.vin, s.order_id, s.p_date, s.variants, IFNULL(e.status, 'Brak Danych / W toku') FROM potrzeby_seq s LEFT JOIN potrzeby_exec e ON s.vin9 = e.vin9"),
                    'potrzeby_config': self.potrzeby_config,
                    'missing_vars': []
                }
                conn.close()
                self.progress.emit(100, "Zakończono ładowanie pomyślnie.")
                self.finished.emit({}, matched_top_levels, timestamps_dict)
                return

            tasks = self.batch_tasks if self.action == "batch_load" else [(self.action, self.filepath)]

            for task_action, task_path in tasks:
                if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")
                if task_action not in ["scan_seq", "load"]:
                    if not task_path or (isinstance(task_path, str) and not os.path.exists(task_path)): continue
                
                if task_action.startswith("import_"):
                    meta_key = task_action.replace("_multi", "")
                    file_date = self.extract_file_date(task_path)
                    cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES (?, ?)", (meta_key, file_date))

                if task_action == "import_bom":
                    data = BaanWorker.parse_bom_lines(
                        task_path,
                        progress_cb=lambda v, t: self.progress.emit(v, t),
                        is_cancelled_cb=lambda: self.is_cancelled
                    )
                    cursor.execute("DELETE FROM bom_flat")
                    cursor.executemany("INSERT INTO bom_flat VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", data)

                elif task_action == "import_tj":
                    data_tj = []
                    current_item = ""
                    current_desc = ""
                    self.progress.emit(5, "Wczytywanie pliku TECH...")
                    with open(task_path, 'r', encoding='cp1250', errors='replace') as f:
                        for line in f.read().splitlines():
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            if "|" in line:
                                p = [x.translate(fast_map).strip() for x in line.split("|")]
                                if len(p) >= 21:
                                    if p[0] and p[0].lower() != 'manufact. item' and not p[0].startswith('-'):
                                        current_item = p[0]
                                        current_desc = p[1]
                                    oper = p[6]
                                    if oper and oper.lower() != 'oper.' and not oper.startswith('-'):
                                        item_val = p[0] if p[0] else current_item
                                        desc_val = p[1] if p[1] else current_desc
                                        data_tj.append((
                                            item_val, desc_val, p[2], p[3], p[4], p[5], p[6], p[7], p[8], p[9], 
                                            p[10], p[11], p[12], p[13], p[14], p[15], p[16], p[17], p[18], p[19], p[20]
                                        ))
                    cursor.execute("DELETE FROM tj_flat")
                    cursor.executemany("INSERT INTO tj_flat VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", data_tj)

                elif task_action == "import_cr":
                    self.progress.emit(10, "Wczytywanie Słownika CR z Excela...")
                    try:
                        df = pd.read_excel(task_path).fillna("")
                        data_cr = []
                        for _, row in df.iterrows():
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            r_val = list(row.values)
                            while len(r_val) < 6: r_val.append("")
                            data_cr.append(tuple([str(val).translate(fast_map).strip() for val in r_val[:6]]))
                        cursor.execute("DELETE FROM cr_flat")
                        cursor.executemany("INSERT INTO cr_flat VALUES (?,?,?,?,?,?)", data_cr)
                    except Exception as e:
                        self.error.emit(f"Błąd odczytu pliku Excel: {str(e)}")
                        return

                elif task_action == "import_kto":
                    data_kto = []
                    ignore_whs = {'pl2', 'pl3', 'plc'} 
                    self.progress.emit(10, "Wczytywanie pliku KTO...")
                    with open(task_path, 'r', encoding='cp1250', errors='replace') as f:
                        for i, line in enumerate(f.read().splitlines()):
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            if i > 1: 
                                parts = line.strip().split(';')
                                if len(parts) > 12:
                                    item = parts[0].translate(fast_map).strip()
                                    item_typ = parts[6].translate(fast_map).strip() if len(parts) > 6 else ""
                                    whs_filtered = []
                                    for w in parts[12:]:
                                        w_cl = w.translate(fast_map).strip()
                                        if w_cl.lower() and w_cl.lower() != '0' and not w_cl.lower().startswith(tuple(ignore_whs)):
                                            whs_filtered.append(re.sub(r'^([pP]\d)0$', r'\1', w_cl))
                                    if item: 
                                        data_kto.append((item, '/'.join(whs_filtered), item_typ))
                    cursor.execute("DELETE FROM kto_flat")
                    cursor.executemany("INSERT OR REPLACE INTO kto_flat VALUES (?,?,?)", data_kto)

                elif task_action == "import_firmy":
                    data_firmy = []
                    c_it, c_code, c_name = 0, 2, 3
                    self.progress.emit(10, "Wczytywanie dostawców (Skanowanie Kolumn)...")
                    with open(task_path, 'r', encoding='cp1250', errors='replace') as f:
                        for line in f.read().splitlines():
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            
                            if '|' in line and ('pozycja' in line.lower() or 'item' in line.lower()):
                                raw_parts = line.split('|')
                                parts = [x.translate(fast_map).strip() for x in raw_parts]
                                while parts and parts[0] == '': parts.pop(0)
                                while parts and parts[-1] == '': parts.pop(-1)
                                for idx, h in enumerate(parts):
                                    hl = h.lower()
                                    if hl in ('pozycja', 'item code', 'item'): c_it = idx
                                    elif ('dostawc' in hl or 'partner' in hl or 'buy-from' in hl or 'bp' in hl or 'supplier code' in hl) and 'nazw' not in hl and 'name' not in hl: c_code = idx
                                    elif 'nazw' in hl or 'name' in hl: c_name = idx
                                continue
                                
                            if '|' in line and not line.startswith('---'):
                                raw_parts = line.split('|')
                                parts = [x.translate(fast_map).strip() for x in raw_parts]
                                while parts and parts[0] == '': parts.pop(0)
                                
                                if len(parts) > max(c_it, c_code, c_name):
                                    item = parts[c_it]
                                    s_code = parts[c_code]
                                    s_name = parts[c_name]
                                    if item and item.lower() not in ('item code', 'item', 'pozycja'):
                                        data_firmy.append((item, s_code, s_name))
                                        
                    cursor.execute("DELETE FROM firmy_flat")
                    cursor.executemany("INSERT OR REPLACE INTO firmy_flat VALUES (?,?,?)", data_firmy)

                elif task_action == "import_mal":
                    data_mal = []
                    self.progress.emit(10, "Wczytywanie bazy malowania...")
                    with open(task_path, 'r', encoding='cp1250', errors='replace') as f:
                        for line in f.read().splitlines():
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            if '|' in line and not line.startswith('---'):
                                parts = [x.translate(fast_map).strip() for x in line.split('|')]
                                while parts and parts[0] == '': parts.pop(0)
                                while parts and parts[-1] == '': parts.pop(-1)
                                if len(parts) >= 10:
                                    painted = parts[0]
                                    if painted and painted.lower() != 'pomalowana pozycja':
                                        data_mal.append((painted, parts[2], parts[9]))
                    cursor.execute("DELETE FROM mal_flat")
                    cursor.executemany("INSERT OR REPLACE INTO mal_flat VALUES (?,?,?)", data_mal)

                elif task_action in ["import_potrzeby_seq", "import_potrzeby_seq_multi"]:
                    data_p_seq = []
                    files_to_process = task_path if isinstance(task_path, list) else [task_path]
                    
                    for single_file in files_to_process:
                        self.progress.emit(15, f"Analiza Sekwencji: {os.path.basename(single_file)}...")
                        with open(single_file, 'r', encoding='cp1250', errors='ignore') as f:
                            lines = f.read().splitlines()

                        header_idx = -1
                        for i, line in enumerate(lines[:30]):
                            if "model" in line.lower() and ("serial" in line.lower() or "plant order" in line.lower()):
                                header_idx = i
                                break

                        if header_idx != -1:
                            headers = [h.translate(fast_map).strip().lower() for h in lines[header_idx].split(';')]
                            is_columnar_format = any("special item" in h or "specjalna" in h for h in headers)
                            
                            col_series = next((i for i, h in enumerate(headers) if "series" in h), -1)
                            col_model = next((i for i, h in enumerate(headers) if "model" in h), -1)
                            col_serial = next((i for i, h in enumerate(headers) if h in ["serial number", "nr seryjny", "numer seryjny"]), -1)
                            col_vin17 = next((i for i, h in enumerate(headers) if "serial number 17" in h), -1)
                            col_van = next((i for i, h in enumerate(headers) if "van number" in h), -1)
                            col_po = next((i for i, h in enumerate(headers) if h in ["production order", "zlecenie produkcyjne"]), -1)
                            col_plo = next((i for i, h in enumerate(headers) if "plant order" in h), -1)
                            col_proj = next((i for i, h in enumerate(headers) if h in ["project", "projekt"]), -1)
                            col_date = next((i for i, h in enumerate(headers) if h == "inline" or h.startswith("inline")), -1)
                            if col_date == -1:  # fallback na offline jeśli brak inline
                                col_date = next((i for i, h in enumerate(headers) if "offline" in h), -1)
                            col_item = next((i for i, h in enumerate(headers) if h == "item"), -1)

                            variant_col_indices = []
                            col_to_variant_name = {}
                            
                            if is_columnar_format:
                                variant_col_indices = [idx for idx, h in enumerate(headers) if ("item" in h or "specjalna" in h) and "order" not in h and "zlecenie" not in h and "date" not in h]
                            else:
                                for i in range(header_idx - 1, max(-1, header_idx - 6), -1):
                                    row_low = lines[i].lower()
                                    if "item" in row_low or "variant" in row_low:
                                        parts = lines[i].split(';')
                                        for col_idx in range(5, len(parts)):
                                            val = parts[col_idx].translate(fast_map).strip()
                                            if val and val.lower() not in ('item', 'engg variant', 'description', 'rewizja'):
                                                col_to_variant_name[col_idx] = val
                                        if col_to_variant_name: break 
                                variant_col_indices = list(col_to_variant_name.keys())

                            for i in range(header_idx + 1, len(lines)):
                                parts = lines[i].split(';')
                                
                                raw_vin9 = parts[col_serial].translate(fast_map).strip() if col_serial != -1 and col_serial < len(parts) else ""
                                if not raw_vin9 and col_plo != -1 and col_plo < len(parts): raw_vin9 = parts[col_plo].translate(fast_map).strip()
                                if not raw_vin9 and len(parts) > 4: raw_vin9 = parts[4].translate(fast_map).strip()

                                if raw_vin9.isdigit() and len(raw_vin9) >= 5:
                                    vin9 = raw_vin9
                                    seria = parts[col_series].translate(fast_map).strip() if col_series != -1 and col_series < len(parts) else ""
                                    model = parts[col_model].translate(fast_map).strip() if col_model != -1 and col_model < len(parts) else ""
                                    base_var = parts[col_item].translate(fast_map).strip() if col_item != -1 and col_item < len(parts) else ""
                                    
                                    vin = parts[col_vin17].translate(fast_map).strip() if col_vin17 != -1 and col_vin17 < len(parts) else ""
                                    if not vin and col_van != -1 and col_van < len(parts): vin = parts[col_van].translate(fast_map).strip()
                                        
                                    order_id = parts[col_proj].translate(fast_map).strip() if col_proj != -1 and col_proj < len(parts) else ""
                                    if (not order_id or order_id == '0') and col_po != -1 and col_po < len(parts): order_id = parts[col_po].translate(fast_map).strip()
                                    if not order_id and col_plo != -1 and col_plo < len(parts): order_id = parts[col_plo].translate(fast_map).strip()
                                        
                                    raw_date = parts[col_date].translate(fast_map).strip() if col_date != -1 and col_date < len(parts) else ""
                                    parsed_date = raw_date
                                    m1 = self.DATE_RGX_1.search(raw_date)
                                    m2 = self.DATE_RGX_2.search(raw_date)
                                    if m1: parsed_date = f"{m1.group(1)}-{int(m1.group(2)):02d}-{int(m1.group(3)):02d}"
                                    elif m2: parsed_date = f"{m2.group(3)}-{int(m2.group(2)):02d}-{int(m2.group(1)):02d}"
                                    
                                    machine_variants = []
                                    if base_var and base_var != '0':
                                        machine_variants.append(base_var)
                                        
                                    if is_columnar_format:
                                        for v_idx in variant_col_indices:
                                            if v_idx < len(parts):
                                                val = parts[v_idx].translate(fast_map).strip()
                                                if val and val != '0' and val != base_var: machine_variants.append(val)
                                    else:
                                        for v_idx in variant_col_indices:
                                            if v_idx < len(parts) and parts[v_idx].strip() in ('1', '1.0', "'1", '"1"'):
                                                machine_variants.append(col_to_variant_name[v_idx])
                                    
                                    variants_str = ", ".join(list(set(machine_variants)))
                                    data_p_seq.append((vin9, seria, model, base_var, vin, order_id, variants_str, parsed_date))
                    cursor.execute("DELETE FROM potrzeby_seq")
                    cursor.executemany("INSERT OR REPLACE INTO potrzeby_seq VALUES (?,?,?,?,?,?,?,?)", data_p_seq)

                elif task_action in ["import_potrzeby_exec", "import_potrzeby_exec_multi"]:
                    data_p_exec = []
                    files_to_process = task_path if isinstance(task_path, list) else [task_path]
                    
                    for single_file in files_to_process:
                        self.progress.emit(15, f"Wczytywanie Wykonania: {os.path.basename(single_file)}...")
                        try:
                            if single_file.lower().endswith(('.xlsx', '.xls')):
                                df = pd.read_excel(single_file).fillna("")
                                df.columns = [str(c).strip().lower() for c in df.columns]
                                vin9_col = next((c for c in df.columns if 'vin9' in c or 'vin 9' in c), None)
                                status_col = next((c for c in df.columns if 'status' in c), None)
                                if vin9_col and status_col:
                                    vins = df[vin9_col].astype(str).tolist()
                                    statuses = df[status_col].astype(str).tolist()
                                    for v, st in zip(vins, statuses):
                                        if self.is_cancelled: raise Exception("Operacja przerwana.")
                                        v9 = v.translate(fast_map).strip()
                                        if v9: data_p_exec.append((v9, st.translate(fast_map).strip()))
                            else:
                                with open(single_file, 'r', encoding='cp1250', errors='ignore') as f:
                                    lines = f.read().splitlines()
                                    if lines:
                                        header = lines[0]
                                        sep = ';' if ';' in header else ','
                                        headers = [h.strip().lower() for h in header.split(sep)]
                                        vin9_idx = next((i for i, h in enumerate(headers) if 'vin9' in h or 'vin 9' in h), -1)
                                        status_idx = next((i for i, h in enumerate(headers) if 'status' in h), -1)
                                        if vin9_idx != -1 and status_idx != -1:
                                            for line in lines[1:]:
                                                parts = line.split(sep)
                                                if len(parts) > max(vin9_idx, status_idx):
                                                    v9 = parts[vin9_idx].translate(fast_map).strip()
                                                    st = parts[status_idx].translate(fast_map).strip()
                                                    if v9: data_p_exec.append((v9, st))
                        except Exception as e:
                            self.error.emit(f"Błąd analizy pliku wykonania {os.path.basename(single_file)}: {str(e)}")
                            return
                    cursor.execute("DELETE FROM potrzeby_exec")
                    cursor.executemany("INSERT OR REPLACE INTO potrzeby_exec VALUES (?,?)", data_p_exec)

                elif task_action == "scan_seq":
                    sequence_variants = set()
                    if self.sequence_dir and os.path.isdir(self.sequence_dir):
                        self.progress.emit(20, "Czyste skanowanie bazy sekwencji...")
                        for filename in os.listdir(self.sequence_dir):
                            if self.is_cancelled: raise Exception("Operacja przerwana.")
                            if filename.lower().endswith('.csv'):
                                seq_path = os.path.join(self.sequence_dir, filename)
                                try:
                                    with open(seq_path, 'r', encoding='cp1250', errors='ignore') as f_seq:
                                        lines = f_seq.read().splitlines()
                                        header_idx = -1
                                        for i, line in enumerate(lines[:30]):
                                            line_low = line.lower()
                                            if "model" in line_low and ("serial" in line_low or "plant order" in line_low):
                                                header_idx = i
                                                break
                                                
                                        if header_idx != -1:
                                            headers = [h.translate(fast_map).strip().lower() for h in lines[header_idx].split(';')]
                                            is_columnar = any("special item" in h or "specjalna" in h for h in headers)
                                            col_item = next((i for i, h in enumerate(headers) if h == "item"), -1)
                                            
                                            if is_columnar:
                                                variant_cols = [idx for idx, h in enumerate(headers) if ("item" in h or "specjalna" in h) and "order" not in h and "zlecenie" not in h and "date" not in h]
                                                for i in range(header_idx + 1, len(lines)):
                                                    parts = lines[i].split(';')
                                                    for v_idx in variant_cols:
                                                        if v_idx < len(parts):
                                                            val = parts[v_idx].translate(fast_map).strip()
                                                            if val and val != '0': sequence_variants.add(val)
                                            else:
                                                col_to_var = {}
                                                for i in range(header_idx - 1, max(-1, header_idx - 6), -1):
                                                    if "item" in lines[i].lower() or "variant" in lines[i].lower():
                                                        parts = lines[i].split(';')
                                                        for col_idx in range(5, len(parts)):
                                                            val = parts[col_idx].translate(fast_map).strip()
                                                            if val and val.lower() not in ('item', 'engg variant', 'description', 'rewizja'):
                                                                col_to_var[col_idx] = val
                                                        if col_to_var: break
                                                for i in range(header_idx + 1, len(lines)):
                                                    parts = lines[i].split(';')
                                                    if col_item != -1 and col_item < len(parts):
                                                        val = parts[col_item].translate(fast_map).strip()
                                                        if val and val != '0': sequence_variants.add(val)
                                                    for v_idx, v_name in col_to_var.items():
                                                        if v_idx < len(parts) and parts[v_idx].strip() in ('1', '1.0', "'1", '"1"'):
                                                            sequence_variants.add(v_name)
                                except Exception: 
                                    pass
                        cursor.execute("DELETE FROM seq_flat")
                        cursor.executemany("INSERT OR IGNORE INTO seq_flat VALUES (?)", [(v,) for v in sequence_variants])
                conn.commit()

            if not self.fetch_results:
                conn.close()
                self.progress.emit(100, f"Załadowano dane: {self.action}")
                self.result_data = {}
                self.finished.emit({}, 0, {})
                return

            # ==============================================================
            # GENEROWANIE WYNIKÓW, ZESTAWIENIA I MASTER ITEMS
            # ==============================================================
            cursor.execute("SELECT key, value FROM metadata")
            timestamps_dict = {row[0]: row[1] for row in cursor.fetchall()}
            
            cursor.execute("SELECT * FROM cr_flat")
            cr_list = cursor.fetchall()
            cr_dict = {row[1]: row for row in cr_list}

            cursor.execute("SELECT item, flow, typ FROM kto_flat")
            kto_raw = cursor.fetchall()

            cursor.execute("SELECT item, supp_code, supp_name FROM firmy_flat")
            firmy_raw = cursor.fetchall()

            cursor.execute("SELECT painted, unpainted, typ FROM mal_flat")
            mal_raw = cursor.fetchall()

            cursor.execute("SELECT * FROM tj_flat")
            tj_raw = cursor.fetchall()
            tj_map = defaultdict(list)
            for tj in tj_raw: tj_map[tj[0]].append(tj)

            cursor.execute("SELECT parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik FROM bom_flat")
            all_rows = cursor.fetchall()

            # unique_items = {item: (sur, item, opis, typ, flow, cr, wip, s_code, s_name, defek, dwazn, jm, lvl)}
            # Budowane metodą statyczną build_unique_items — ta sama logika jest reużywana
            # w zakładce PORÓWNANIE ZESTAWIEŃ (CompareWorker) do wyliczania Poz. Sur./Przepływu/Mag.

            self.progress.emit(80, "Budowanie bazy wszystkich unikalnych pozycji...")
            unique_items = BaanWorker.build_unique_items(all_rows, cr_list, kto_raw, firmy_raw, mal_raw, tj_raw)

            cursor.execute("DROP TABLE IF EXISTS master_items_cache")
            cursor.execute("CREATE TABLE master_items_cache (sur TEXT, item TEXT, opis TEXT, typ TEXT, flow TEXT, cr TEXT, wip TEXT, s_code TEXT, s_name TEXT, defek TEXT, dwazn TEXT, jm TEXT, lvl TEXT)")
            cursor.executemany("INSERT INTO master_items_cache VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", list(unique_items.values()))
            conn.commit()

            cursor.execute("SELECT variant FROM seq_flat")
            saved_seq_variants = {r[0] for r in cursor.fetchall()}

            # POPRAWKA v6.89: Warianty maszyn z wczytanej Sekwencji Maszyn (zakładka POTRZEBY,
            # np. plik GH) muszą być zawsze traktowane jako "w sekwencji" dla filtra
            # "Aktywuj filtr sekwencji". Wcześniej filtr znał tylko warianty ze skanu folderu
            # (seq_flat) - jeśli wczytany plik sekwencji (np. GH) nie był w tym folderze / miał
            # inny format, jego warianty były całkowicie wycinane z Zestawienia (integrated_cache),
            # a Macierz Potrzeb wychodziła puste dla tych maszyn (np. dla CR/wydziału P60), mimo
            # że sekwencja była poprawnie wczytana.
            cursor.execute("SELECT variant, variants FROM potrzeby_seq")
            for p_var, p_vars in cursor.fetchall():
                v_base = str(p_var).strip().replace("'", "").replace('"', '')
                if v_base and v_base != '0':
                    saved_seq_variants.add(v_base)
                for v in str(p_vars).replace("'", "").replace('"', '').split(','):
                    v_clean = v.strip()
                    if v_clean and v_clean != '0':
                        saved_seq_variants.add(v_clean)

            cursor.execute("SELECT s.vin9, s.seria, s.model, s.variant, s.vin, s.order_id, s.p_date, s.variants, IFNULL(e.status, 'Brak Danych / W toku') FROM potrzeby_seq s LEFT JOIN potrzeby_exec e ON s.vin9 = e.vin9")
            potrzeby_rows = cursor.fetchall()

            demand_z1 = defaultdict(int)
            demand_z2 = defaultdict(int)
            
            if self.potrzeby_config.get('active', False):
                self.progress.emit(45, "Rozwijanie MRP...")
                calc_mode = self.potrzeby_config.get('mode', 'date')
                val1 = self.potrzeby_config.get('val1', 0)
                val2 = self.potrzeby_config.get('val2', 0)
                target1 = self.potrzeby_config.get('target1', '2099-01-01')
                target2 = self.potrzeby_config.get('target2', '2099-01-01')
                valid_statuses = [str(s).strip().lower() for s in self.potrzeby_config.get('statuses', [])]
                valid_machine_count = 0

                for r_p in potrzeby_rows:
                    base_var = str(r_p[3]).strip().lstrip('0')
                    p_date = str(r_p[6]).strip()
                    variants_str = str(r_p[7]).replace("'", "")
                    status = str(r_p[8]).strip().lower()
                    if status not in valid_statuses or not p_date: continue
                    
                    in_z1 = False; in_z2 = False
                    if calc_mode == 'date':
                        if p_date <= target1: in_z1 = True
                        if p_date <= target2: in_z2 = True
                    elif calc_mode == 'qty':
                        valid_machine_count += 1
                        if valid_machine_count <= val1: in_z1 = True
                        if valid_machine_count <= val2: in_z2 = True
                    
                    if in_z1:
                        if base_var: demand_z1[base_var] += 1
                        for v in variants_str.split(','):
                            v_clean = v.strip().lstrip('0')
                            if v_clean: demand_z1[v_clean] += 1
                    if in_z2:
                        if base_var: demand_z2[base_var] += 1
                        for v in variants_str.split(','):
                            v_clean = v.strip().lstrip('0')
                            if v_clean: demand_z2[v_clean] += 1

            if self.build_integration and all_rows:
                self.progress.emit(50, "Tworzenie Zestawienia z MRP...")
                graph = defaultdict(list)
                all_parents = set(); all_children = set()
                for r in all_rows: 
                    graph[r[0]].append(r)
                    all_parents.add(r[0]); all_children.add(r[2])

                if self.use_sequence and saved_seq_variants:
                    seq_norm = {v.lstrip('0') for v in saved_seq_variants}
                    top_levels_list = [n for n in all_parents.union(all_children) if n in saved_seq_variants or n.lstrip('0') in seq_norm]
                else: 
                    top_levels_list = list(all_parents - all_children)

                cursor.execute("DROP TABLE IF EXISTS integrated_cache")
                cursor.execute("CREATE TABLE integrated_cache (" + ",".join([f"c{i} TEXT" for i in range(31)]) + ")")
                conn.commit()

                buffer_rows = []
                cr_filter_val = self.variant_cr_filter.strip().upper()
                search_flow = re.sub(r'^([pP]\d)0$', r'\1', cr_filter_val)

                for idx, top in enumerate(top_levels_list):
                    if self.is_cancelled: raise Exception("Operacja przerwana.")
                    
                    u_item = unique_items.get(top, ("", top, "", "", "", "", "", "", "", "", "", "", ""))
                    w_sur = u_item[0]; wariant_przeplyw = u_item[4]; w_firmy = (u_item[7], u_item[8])
                    
                    if cr_filter_val and cr_filter_val != "WSZYSTKIE":
                        if search_flow not in [x.strip() for x in wariant_przeplyw.upper().split('/')]: continue
                    
                    if len(top_levels_list) > 0 and idx % max(1, int(len(top_levels_list)/100)) == 0: 
                        self.progress.emit(50 + int((idx / len(top_levels_list)) * 45), "Analiza Zestawienia...")

                    top_clean = str(top).strip().lstrip('0')
                    d1 = demand_z1.get(top_clean, 0); d2 = demand_z2.get(top_clean, 0)
                    str_n1 = str(d1) if self.potrzeby_config.get('active', False) else ""
                    str_n2 = str(d2) if self.potrzeby_config.get('active', False) else ""

                    # POPRAWKA v6.89: Opis wariantu bierzemy z prawdziwej bazy TECH (tj_flat),
                    # tak jak każda inna pozycja (patrz build_unique_items -> tj_dict_master).
                    # Jeśli w TECH nie ma opisu dla danego wariantu, zostawiamy dawny placeholder
                    # "[ WARIANT / MODUŁ ]", żeby nie zgubić informacji, że to wiersz nagłówkowy.
                    wariant_opis = u_item[2].strip() if u_item[2] else ""
                    if not wariant_opis:
                        wariant_opis = "[ WARIANT / MODUŁ ]"

                    wariant_row = (1, top, "", "", w_sur, top, str(top), wariant_opis, "", wariant_przeplyw, str_n1, str_n2, "", "", "1", "szt", "", "", "")
                    row1_full = wariant_row + ("", "", "", "", "", "", "", "", "", w_firmy[0], w_firmy[1], 1.0)
                    buffer_rows.append(tuple(str(x) if x is not None else "" for x in row1_full))

                    stack = []
                    for child_row in reversed(graph.get(top, [])): 
                        stack.append((child_row, top, 2, {top}, str(top), 1.0))

                    while stack:
                        if self.is_cancelled: raise Exception("Operacja przerwana.")
                        current_child_row, wariant, lvl, visited, parent_path, acc_qty = stack.pop()
                        if lvl > 30: continue 

                        curr = current_child_row[0]; c_node = current_child_row[2] 
                        bom_opr = current_child_row[11]; target_op_base = str(bom_opr).strip() 
                        
                        try: qty_val = float(str(current_child_row[7]).replace(',', '.').strip()) if str(current_child_row[7]).strip() else 0.0
                        except ValueError: qty_val = 0.0
                            
                        current_acc_qty = acc_qty * qty_val
                        current_path = f"{parent_path} > {c_node}"
                        
                        c_u_item = unique_items.get(c_node, ("", c_node, "", "", "", "", "", "", "", "", "", "", ""))
                        c_sur = c_u_item[0]; przeplyw_val = c_u_item[4]; firmy_info = (c_u_item[7], c_u_item[8])
                            
                        if self.potrzeby_config.get('active', False):
                            c_node_clean = str(c_node).strip().lstrip('0')
                            d1_child = demand_z1.get(c_node_clean, 0); d2_child = demand_z2.get(c_node_clean, 0)
                            n1 = round(current_acc_qty * d1_child, 3) if d1_child else round(current_acc_qty * int(str_n1 if str_n1 else 0), 3)
                            n2 = round(current_acc_qty * d2_child, 3) if d2_child else round(current_acc_qty * int(str_n2 if str_n2 else 0), 3)
                            s_c1 = str(int(n1)) if n1.is_integer() else str(n1)
                            s_c2 = str(int(n2)) if n2.is_integer() else str(n2)
                        else:
                            s_c1 = ""; s_c2 = ""
                        
                        # POPRAWKA BUG1: Używamy wzbogaconego typu z unique_items (z kto/mal), nie surowego tp z BOM
                        enriched_tp = c_u_item[3] if c_u_item[3] else current_child_row[4]
                        row_drzewo = (lvl, wariant, curr, current_child_row[1], c_sur, c_node, current_path, current_child_row[3], enriched_tp, 
                                      przeplyw_val, s_c1, s_c2, current_child_row[5], current_child_row[6], current_child_row[7], current_child_row[8], current_child_row[10], bom_opr, current_child_row[12])
                        
                        parent_ops = tj_map.get(curr, [])
                        matched_op = None
                        if target_op_base: 
                            for op in parent_ops:
                                if self.get_base_op(op[6]) == target_op_base:
                                    matched_op = op; break 
                        
                        if matched_op:
                            cr_kod = matched_op[9]
                            cr_info = cr_dict.get(cr_kod, ("", "", "", "", "", ""))
                            row_d_full = row_drzewo + (matched_op[6], matched_op[8], cr_info[0], cr_kod, matched_op[10], matched_op[11], matched_op[12], cr_info[4], cr_info[2], firmy_info[0], firmy_info[1], current_acc_qty)
                        else:
                            row_d_full = row_drzewo + ("", "", "", "", "", "", "", "", "", firmy_info[0], firmy_info[1], current_acc_qty)

                        buffer_rows.append(tuple(str(x) if x is not None else "" for x in row_d_full))

                        # POPRAWKA: Nie rozwijamy składników pozycji zakupowych.
                        # Jeśli pozycja jest zakupem (typ z KTO/mal), pomijamy jej BOM —
                        # nawet jeśli struktura istnieje w bazie (stara technologia / podwykonawca).
                        node_is_purchase = enriched_tp.lower().startswith('zak')
                        if c_node in graph and c_node not in visited and not node_is_purchase:
                            new_visited = set(visited); new_visited.add(c_node)
                            for gc_row in reversed(graph.get(c_node, [])): 
                                stack.append((gc_row, wariant, lvl + 1, new_visited, current_path, current_acc_qty))

                    if len(buffer_rows) >= 50000:
                        cursor.executemany("INSERT INTO integrated_cache VALUES (" + ",".join(["?"]*31) + ")", buffer_rows)
                        conn.commit(); buffer_rows.clear()

                if buffer_rows:
                    cursor.executemany("INSERT INTO integrated_cache VALUES (" + ",".join(["?"]*31) + ")", buffer_rows)
                    conn.commit(); buffer_rows.clear()

            self.progress.emit(95, "Pobieranie limitowanego podglądu...")
            
            def fetch_s2(query):
                try: return cursor.execute(query).fetchall()
                except: return []
            
            raw_preview = fetch_s2("SELECT parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik FROM bom_flat LIMIT 500")
            preview_integrated = fetch_s2("SELECT * FROM integrated_cache LIMIT 500")
            master_preview = fetch_s2("SELECT * FROM master_items_cache LIMIT 500")

            all_n = {str(r[0]).translate(fast_map).strip().lstrip('0') for r in all_rows}.union({str(r[2]).translate(fast_map).strip().lstrip('0') for r in all_rows})
            required_variants = set()
            for r_p in potrzeby_rows:
                v_str = str(r_p[7]).replace("'", "").replace('"', '')
                for v in v_str.split(','):
                    v_clean = v.translate(fast_map).strip().lstrip('0')
                    if v_clean: required_variants.add(v_clean)

            missing_vars = sorted(list(required_variants - all_n))

            conn.close()
            self.result_data = {
                'raw': raw_preview, 
                'tj': tj_raw[:500],
                'cr': cr_list,
                'kto': kto_raw,
                'firmy': firmy_raw,
                'mal': mal_raw,
                'integrated': preview_integrated,
                'master_items': master_preview,
                'seq_variants': list(saved_seq_variants),
                'potrzeby': potrzeby_rows,
                'potrzeby_config': self.potrzeby_config,
                'missing_vars': missing_vars
            }
            
            self.progress.emit(100, "Gotowe!")
            self.finished.emit({}, matched_top_levels, timestamps_dict)

        except MemoryError:
            self.error.emit("BŁĄD PAMIĘCI RAM!\nBaza przerosła pamięć komputera.")
        except Exception as e:
            self.error.emit(f"Błąd krytyczny: {str(e)}\n{traceback.format_exc()}")

# ============================================================
# WĄTEK PORÓWNANIA DWÓCH ZESTAWIEŃ (ZAKŁADKA: PORÓWNANIE ZESTAWIEŃ)
# ============================================================
class CompareWorker(QThread):
    """
    Wątek porównujący dwa niezależne pliki Zestawień materiałowych (BOM z dwóch różnych dat).

    Wczytywanie i obróbka plików odbywa się DOKŁADNIE tak samo jak przy wczytywaniu
    '1. BOM' w zakładce 🛠️ BAZA DANYCH I SŁOWNIKI (BaanWorker.parse_bom_lines), a wyliczanie
    pozycji (Indeks Surowy/Blank, Złączony Przepływ, Magazyn WIP/Mag, Dostawca, itd.) odbywa się
    DOKŁADNIE tak samo jak budowanie 💎 Bazy Pozycji Master w Zestawieniu (BaanWorker.build_unique_items).

    Aktywne słowniki (CR / KTO / FIRMY / MALOWANIE / TECH) są pobierane z bieżącej bazy danych
    (tej samej, którą wczytuje się w zakładce BAZA DANYCH I SŁOWNIKI) — oba pliki Zestawień
    są parsowane niezależnie i NIE nadpisują danych bom_flat/integrated_cache używanych
    przez pozostałe zakładki.
    """
    progress = Signal(int, str)
    finished = Signal(int, int, int, str, str)   # dodane, usuniete, zmienione, data_z1, data_z2
    error = Signal(str)

    def __init__(self, path1, path2, db_path, detect_changes=True):
        super().__init__()
        self.path1 = path1
        self.path2 = path2
        self.db_path = db_path
        self.detect_changes = detect_changes
        self.is_cancelled = False
        self.result_data = []

    def cancel(self):
        self.is_cancelled = True

    def _cancel_check(self):
        return self.is_cancelled

    def run(self):
        try:
            self.progress.emit(2, "Wczytywanie aktywnych słowników (CR/KTO/FIRMY/MALOWANIE/TECH)...")
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cr_list = cursor.execute("SELECT * FROM cr_flat").fetchall()
            kto_raw = cursor.execute("SELECT item, flow, typ FROM kto_flat").fetchall()
            firmy_raw = cursor.execute("SELECT item, supp_code, supp_name FROM firmy_flat").fetchall()
            mal_raw = cursor.execute("SELECT painted, unpainted, typ FROM mal_flat").fetchall()
            tj_raw = cursor.execute("SELECT * FROM tj_flat").fetchall()
            conn.close()

            date1 = BaanWorker.extract_file_date(self.path1)
            date2 = BaanWorker.extract_file_date(self.path2)

            if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")
            self.progress.emit(8, "Parsowanie Zestawienia 1 (analiza BOM)...")
            rows1 = BaanWorker.parse_bom_lines(
                self.path1,
                progress_cb=lambda v, t: self.progress.emit(8 + int(v * 0.30), f"Z1: {t}"),
                is_cancelled_cb=self._cancel_check
            )
            if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")

            self.progress.emit(40, "Parsowanie Zestawienia 2 (analiza BOM)...")
            rows2 = BaanWorker.parse_bom_lines(
                self.path2,
                progress_cb=lambda v, t: self.progress.emit(40 + int(v * 0.30), f"Z2: {t}"),
                is_cancelled_cb=self._cancel_check
            )
            if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")

            self.progress.emit(72, "Wyliczanie pozycji Zestawienia 1 (Poz. Sur. / Przepływ / Mag)...")
            items1 = BaanWorker.build_unique_items(rows1, cr_list, kto_raw, firmy_raw, mal_raw, tj_raw)
            if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")

            self.progress.emit(84, "Wyliczanie pozycji Zestawienia 2 (Poz. Sur. / Przepływ / Mag)...")
            items2 = BaanWorker.build_unique_items(rows2, cr_list, kto_raw, firmy_raw, mal_raw, tj_raw)
            if self.is_cancelled: raise Exception("Operacja przerwana przez użytkownika.")

            self.progress.emit(94, "Obliczanie różnic (dodano / usunięto / zmieniono)...")
            diff_rows, n_added, n_removed, n_changed = self._compute_diff(items1, items2)

            self.result_data = diff_rows
            self.progress.emit(100, "Gotowe!")
            self.finished.emit(n_added, n_removed, n_changed, date1, date2)

        except Exception as e:
            self.error.emit(f"Błąd porównania zestawień: {str(e)}\n{traceback.format_exc()}")

    def _compute_diff(self, items1, items2):
        """
        unique_items[item] = (sur, item, opis, typ, flow, cr, wip, s_code, s_name, defek, dwazn, jm, lvl)
        Zwraca (rows, n_added, n_removed, n_changed), gdzie każdy wiersz to:
        (Status, sur, item, opis, typ, flow, cr, wip, s_code, s_name, defek, dwazn, jm, lvl, Szczegóły_Zmian)
        """
        keys1 = set(items1.keys())
        keys2 = set(items2.keys())
        added_keys = keys2 - keys1
        removed_keys = keys1 - keys2
        common_keys = keys1 & keys2

        # Porównywane pola (pomijamy idx=1, czyli sam kod pozycji, będący kluczem)
        compare_idx =   [0,               2,      3,     4,          5,         6,         7,               8,                9,          10,          11,   12]
        compare_names = ["Indeks Surowy", "Opis", "Typ", "Przepływ", "Wydział", "Mag WIP", "Kod Dostawcy",  "Nazwa Dostawcy", "D.Efek.",  "D.Ważn.",   "JM", "Lvl Plik"]

        rows = []
        for k in sorted(added_keys):
            t = items2[k]
            rows.append(("DODANO",) + tuple(t) + ("",))

        for k in sorted(removed_keys):
            t = items1[k]
            rows.append(("USUNIĘTO",) + tuple(t) + ("",))

        n_changed = 0
        if self.detect_changes:
            for k in sorted(common_keys):
                t1 = items1[k]; t2 = items2[k]
                changes = []
                for idx, name in zip(compare_idx, compare_names):
                    v1 = str(t1[idx]).strip(); v2 = str(t2[idx]).strip()
                    if v1 != v2:
                        changes.append(f"{name}: '{v1}' → '{v2}'")
                if changes:
                    rows.append(("ZMIENIONO",) + tuple(t2) + (" | ".join(changes),))
                    n_changed += 1

        return rows, len(added_keys), len(removed_keys), n_changed

# ============================================================
# GUI v6.89
# ============================================================
class BaanExplorerV6_89(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Baan ERP Data Center v6.89 (+ Opis wariantu z bazy TECH, poprawka Macierzy dla sekwencji GH)")
        self.resize(1650, 900)

        data_dir = os.path.join(os.path.expanduser("~"), "Documents", "BaanExplorer_Data")
        os.makedirs(data_dir, exist_ok=True)
        self.db_path = os.path.join(data_dir, "baza_baana_v60.db")
        self.config_path = os.path.join(data_dir, "config.json")
        
        self.full_tree_data = []
        self.full_tj_data = []
        self.full_cr_data = []
        self.full_kto_data = []
        self.full_firmy_data = []
        self.full_mal_data = []
        self.full_seq_data = []
        self.full_integrated_data = []
        self.full_master_items = []
        self.full_potrzeby_data = []
        self.filtered_data_export = []
        self.matrix_data_export = []
        self.matrix_headers_export = []
        self.full_raw_bom = []
        self.last_potrzeby_config = {}
        self.full_compare_data = []
        
        self.table_totals = {}
        self.batch_queue = []
        self.batch_rebuild = False

        self.setStyleSheet("""
            QWidget { background-color: #FFFFFF; color: #000000; font-family: 'Segoe UI'; font-size: 10pt; }
            QLabel { color: #000000; font-weight: bold; }
            QTableWidget { background-color: #FFFFFF; color: #000000; gridline-color: #707070; border: 1px solid #000000; }
            QHeaderView::section { background-color: #E0E0E0; color: #000000; font-weight: bold; border: 1px solid #707070; padding: 4px; }
            QPushButton { background-color: #F0F0F0; color: #000000; border: 2px solid #000000; padding: 6px; font-weight: bold; }
            QPushButton:hover { background-color: #DCDCDC; }
            QComboBox, QLineEdit, QDateEdit, QSpinBox { border: 1px solid #000000; padding: 4px; background-color: #F8F9F9; }
            QProgressBar { border: 2px solid #000000; text-align: center; color: #000000; font-weight: bold; }
            QProgressBar::chunk { background-color: #1ABC9C; }
            QGroupBox { font-weight: bold; border: 2px solid #A0A0A0; margin-top: 10px; margin-bottom: 5px; }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 3px; }
            QTabWidget::pane { border: 1px solid #C0C0C0; }
            QTabBar::tab { background: #E0E0E0; border: 1px solid #C0C0C0; padding: 8px 15px; font-weight: bold; }
            QTabBar::tab:selected { background: #FFFFFF; border-bottom-color: #FFFFFF; color: #2980B9; }
        """)

        self.headers_multi = ["Poziom", "Wariant", "Rodzic", "Lin.", "Poz. Sur.", "Poz", "Ścieżka", "Opis", "Tp", "Przepływ", "D.Efek.", "D.Ważn.", "Ilość", "JM", "Mag", "Opr", "Lvl Plik"]
        # Mapowanie kol. integrated_cache -> headers_multi (pomijamy c10=Potrz Z1, c11=Potrz Z2)
        self.bom_view_col_map = [0,1,2,3,4,5,6,7,8,9,12,13,14,15,16,17,18]
        self.headers_tj = ["Wyrób/Detal", "Opis Wyrobu", "J.tech", "JM", "Techn.", "Opis Techn.", "Oper.", "Zad.", "Opis Operacji", "C.r", "Masz.", "Cz.tpz", "Czas jed.", "Zaj.pr", "Zaj.ma", "Nakł.", "Inf.dod.", "Data ef.", "Data wa.", "R.wst", "Pt.zl"]
        self.headers_cr = ["Główne Centrum Robocze", "Centrum Robocze", "Opis CR", "Typ CR", "Magazyn WIP", "Pracownik"]
        self.headers_kto = ["Pozycja (Item)", "Złączony Przepływ", "Typ Poz."]
        self.headers_firmy = ["Pozycja (Item)", "Kod Dostawcy", "Nazwa Dostawcy"]
        self.headers_mal = ["Pomalowana Pozycja", "Pozycja Surowa", "Typ (Produ/Zakup)"]
        self.headers_raw = ["Rodzic", "Lin.", "Poz", "Opis", "Tp", "D.Efek.", "D.Ważn.", "Ilość", "JM", "Brk", "Mag", "Opr", "Lvl Plik"]
        # headers_integrated zawiera WSZYSTKIE kolumny z integrated_cache (w tym Potrz Z1/Z2)
        # Zakładka STRUKTURA BOM używa bom_view_col_map do pominięcia tych kolumn
        self.headers_integrated = ["Poziom", "Wariant", "Rodzic", "Lin.", "Poz. Sur.", "Poz", "Ścieżka", "Opis", "Tp", "Przepływ", "Potrz Z1", "Potrz Z2", "D.Efek.", "D.Ważn.", "Ilość", "JM", "Mag", "Opr", "Lvl Plik", "Operacja_Tech", "Opis Operacji", "Wydział (CR)", "CR", "Maszyna", "TPZ", "Czas Jedn.", "Magazyn WIP", "Opis CR", "Kod Dostawcy", "Nazwa Dostawcy", "AccQty"]
        self.headers_potrzeby = ["VIN 9", "Seria", "Model", "Wariant Bazowy", "Pełny VIN", "Numer Zlecenia", "Data Inline", "Przypisane Warianty", "Status (Z Pliku)"]
        self.headers_master = ["Indeks Surowy", "Indeks Pozycji", "Opis", "Typ", "Złączony Przepływ", "Wydział (Główne CR)", "Magazyn WIP", "Kod Dostawcy", "Nazwa Dostawcy", "Data Efektywna", "Data Ważności", "JM", "Lvl Plik"]
        # headers_compare = Status ("DODANO"/"USUNIĘTO"/"ZMIENIONO") + wszystkie kolumny Bazy Pozycji Master + kolumna zmian
        self.headers_compare = ["Status"] + self.headers_master + ["Szczegóły Zmian"]

        main_layout = QVBoxLayout()
        self.main_tabs = QTabWidget()
        
        # ZAKŁADKA 1
        self.tab_bom = QWidget()
        bom_layout = QVBoxLayout(self.tab_bom)
        bom_control_panel = QVBoxLayout()
        
        row1 = QHBoxLayout()
        self.btn_load_bom = QPushButton("1. BOM")
        self.btn_load_bom.clicked.connect(lambda: self.run_import("import_bom", True))
        self.btn_load_tj = QPushButton("2. TECH")
        self.btn_load_tj.clicked.connect(lambda: self.run_import("import_tj", True))
        self.btn_load_kto = QPushButton("3. KTO")
        self.btn_load_kto.clicked.connect(lambda: self.run_import("import_kto", True))
        self.btn_load_firmy = QPushButton("4. FIRMY")
        self.btn_load_firmy.clicked.connect(lambda: self.run_import("import_firmy", True))
        self.btn_load_mal = QPushButton("5. MALOWANIE")
        self.btn_load_mal.clicked.connect(lambda: self.run_import("import_mal", True))
        
        for btn in [self.btn_load_bom, self.btn_load_tj, self.btn_load_kto, self.btn_load_firmy, self.btn_load_mal]:
            row1.addWidget(btn)
        row1.addStretch()
        bom_control_panel.addLayout(row1)

        batch_group = QGroupBox("Hurtowe Wczytywanie Zrzutów (z zapamiętanych ścieżek)")
        batch_layout = QVBoxLayout(batch_group)
        row_c1 = QHBoxLayout()
        self.chk_b_bom = QCheckBox("BOM")
        self.chk_b_tj = QCheckBox("TECH")
        self.chk_b_cr = QCheckBox("CR")
        self.chk_b_kto = QCheckBox("KTO")
        self.chk_b_firmy = QCheckBox("FIRMY")
        self.chk_b_mal = QCheckBox("MALOWANIE")
        
        for chk in [self.chk_b_bom, self.chk_b_tj, self.chk_b_cr, self.chk_b_kto, self.chk_b_firmy, self.chk_b_mal]:
            chk.setChecked(True)
            row_c1.addWidget(chk)
        row_c1.addStretch()

        row_c2 = QHBoxLayout()
        self.chk_b_seq = QCheckBox("BAZA WARIANTÓW SEKWENCJI")
        self.chk_b_seq.setChecked(True)
        self.chk_b_rebuild = QCheckBox("BUDUJ ZESTAWIENIE NA KONIEC")
        self.chk_b_rebuild.setStyleSheet("color: #117864; font-weight: bold;")
        self.chk_b_rebuild.setChecked(True)
        self.btn_batch_run = QPushButton("⚡ URUCHOM ZAZNACZONE (AUTOPILOT)")
        self.btn_batch_run.setStyleSheet("background-color: #E67E22; color: white; font-weight: bold; padding: 6px 15px;")
        self.btn_batch_run.clicked.connect(self.run_batch)
        
        row_c2.addWidget(self.chk_b_seq)
        row_c2.addSpacing(20)
        row_c2.addWidget(self.chk_b_rebuild)
        row_c2.addStretch()
        row_c2.addWidget(self.btn_batch_run)
        
        batch_layout.addLayout(row_c1)
        batch_layout.addLayout(row_c2)
        bom_control_panel.addWidget(batch_group)

        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Aktywny Słownik CR:"))
        self.txt_cr_path = QLineEdit()
        self.txt_cr_path.setReadOnly(True)
        self.btn_change_cr = QPushButton("📁 ZMIEŃ")
        self.btn_change_cr.clicked.connect(self.choose_cr_file)
        self.btn_load_cr = QPushButton("⬇️ WCZYTAJ CR")
        self.btn_load_cr.setStyleSheet("background-color: #D5F5E3;")
        self.btn_load_cr.clicked.connect(self.direct_load_cr)
        
        row2.addWidget(self.txt_cr_path)
        row2.addWidget(self.btn_change_cr)
        row2.addWidget(self.btn_load_cr)
        bom_control_panel.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(QLabel("Folder Sekwencji:"))
        self.txt_seq_dir = QLineEdit()
        self.txt_seq_dir.setReadOnly(True)
        self.btn_change_seq = QPushButton("📁 ZMIEŃ")
        self.btn_change_seq.clicked.connect(self.choose_seq_dir)
        self.btn_load_seq = QPushButton("⬇️ SKANUJ DO BAZY")
        self.btn_load_seq.setStyleSheet("background-color: #D5F5E3;")
        self.btn_load_seq.clicked.connect(self.direct_load_seq)
        
        self.chk_use_seq = QCheckBox("Aktywuj filtr sekwencji (W Zestawieniu)")
        
        self.btn_rebuild_bom = QPushButton("⟳ Odśwież Strukturę / Przelicz")
        self.btn_rebuild_bom.setStyleSheet("background-color: #FAD7A1; padding: 6px; font-weight: bold;")
        self.btn_rebuild_bom.clicked.connect(self.reload_tree)
        
        row3.addWidget(self.txt_seq_dir)
        row3.addWidget(self.btn_change_seq)
        row3.addWidget(self.btn_load_seq)
        row3.addSpacing(20)
        row3.addWidget(self.chk_use_seq)
        row3.addWidget(self.btn_rebuild_bom)
        row3.addStretch()
        
        bom_control_panel.addLayout(row3)
        bom_layout.addLayout(bom_control_panel)

        self.sub_tabs = QTabWidget()
        self.table_multi = QTableWidget()
        self.table_multi.setColumnCount(len(self.headers_multi))
        self.table_multi.setHorizontalHeaderLabels(self.headers_multi)
        self.sub_tabs.addTab(self.table_multi, "STRUKTURA BOM")

        self.table_tj = QTableWidget()
        self.table_tj.setColumnCount(len(self.headers_tj))
        self.table_tj.setHorizontalHeaderLabels(self.headers_tj)
        self.sub_tabs.addTab(self.table_tj, "TECHNOLOGIA (TJ)")

        self.table_cr = QTableWidget()
        self.table_cr.setColumnCount(len(self.headers_cr))
        self.table_cr.setHorizontalHeaderLabels(self.headers_cr)
        self.sub_tabs.addTab(self.table_cr, "SŁOWNIK CR")
        
        self.table_kto = QTableWidget()
        self.table_kto.setColumnCount(len(self.headers_kto))
        self.table_kto.setHorizontalHeaderLabels(self.headers_kto)
        self.sub_tabs.addTab(self.table_kto, "SŁOWNIK KTO")

        self.table_firmy = QTableWidget()
        self.table_firmy.setColumnCount(len(self.headers_firmy))
        self.table_firmy.setHorizontalHeaderLabels(self.headers_firmy)
        self.sub_tabs.addTab(self.table_firmy, "SŁOWNIK DOSTAWCÓW")

        self.table_mal = QTableWidget()
        self.table_mal.setColumnCount(len(self.headers_mal))
        self.table_mal.setHorizontalHeaderLabels(self.headers_mal)
        self.sub_tabs.addTab(self.table_mal, "SŁOWNIK MALOWANIA")

        self.table_seq = QTableWidget()
        self.table_seq.setColumnCount(1)
        self.table_seq.setHorizontalHeaderLabels(["Unikalne Warianty Zapisane w Bazie"])
        self.table_seq.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.sub_tabs.addTab(self.table_seq, "ZAPAMIĘTANE SEKWENCJE")

        self.table_raw = QTableWidget()
        self.table_raw.setColumnCount(len(self.headers_raw))
        self.table_raw.setHorizontalHeaderLabels(self.headers_raw)
        self.sub_tabs.addTab(self.table_raw, "PODGLĄD SUROWY BOM")

        bom_layout.addWidget(self.sub_tabs)
        self.main_tabs.addTab(self.tab_bom, "🛠️ BAZA DANYCH I SŁOWNIKI")

        # ZAKŁADKA 2
        self.tab_zest = QWidget()
        zest_layout = QVBoxLayout(self.tab_zest)
        self.zest_subtabs = QTabWidget()

        self.tab_zest_full = QWidget()
        zest_full_layout = QVBoxLayout(self.tab_zest_full)
        zest_top = QHBoxLayout()
        self.btn_rebuild_zest = QPushButton("⟳ Zbuduj Integrację (Odśwież)")
        self.btn_rebuild_zest.setStyleSheet("background-color: #FAD7A1; padding: 6px;")
        self.btn_rebuild_zest.clicked.connect(self.reload_tree)
        self.chk_use_seq_zest = QCheckBox("Aktywuj filtr sekwencji (W Zestawieniu)")
        self.chk_use_seq.toggled.connect(self.chk_use_seq_zest.setChecked)
        self.chk_use_seq_zest.toggled.connect(self.chk_use_seq.setChecked)
        self.chk_use_seq_zest.toggled.connect(lambda checked: self.save_config("use_seq", checked))

        self.combo_variant_cr_filter = QComboBox()
        self.combo_variant_cr_filter.addItem("Wszystkie")

        zest_top.addWidget(self.btn_rebuild_zest)
        zest_top.addWidget(self.chk_use_seq_zest)
        zest_top.addSpacing(15)
        zest_top.addWidget(QLabel("Filtr Głównego CR dla Wariantów:"))
        zest_top.addWidget(self.combo_variant_cr_filter)
        zest_top.addStretch()
        zest_full_layout.addLayout(zest_top)
        
        self.table_integrated = QTableWidget()
        self.table_integrated.setColumnCount(len(self.headers_integrated))
        self.table_integrated.setHorizontalHeaderLabels(self.headers_integrated)
        zest_full_layout.addWidget(self.table_integrated)
        self.zest_subtabs.addTab(self.tab_zest_full, "Zintegrowany Arkusz")

        self.tab_zest_filter = QWidget()
        filter_layout = QVBoxLayout(self.tab_zest_filter)
        report_group = QGroupBox("Dynamiczne Filtrowanie i Sumowanie Zapotrzebowań (MRP)")
        report_layout = QHBoxLayout(report_group)
        self.combo_wydzial = CheckableComboBox()
        self.combo_wydzial.setMinimumWidth(160)
        self.combo_wip = QComboBox()
        self.btn_apply_filter = QPushButton("Generuj Zwykły Raport") 
        self.btn_apply_filter.clicked.connect(self.apply_filters)
        self.btn_apply_sum = QPushButton("∑ Sumuj Unikalne Pozycje")
        self.btn_apply_sum.setStyleSheet("background-color: #A9DFBF; font-weight: bold; padding: 6px 15px;")
        self.btn_apply_sum.clicked.connect(self.apply_sum_filter)

        report_layout.addWidget(QLabel("Wydział:"))
        report_layout.addWidget(self.combo_wydzial)
        report_layout.addWidget(QLabel("Magazyn WIP:"))
        report_layout.addWidget(self.combo_wip)
        report_layout.addWidget(self.btn_apply_filter)
        report_layout.addSpacing(20)
        report_layout.addWidget(self.btn_apply_sum)
        report_layout.addStretch()

        self.table_filtered = QTableWidget()
        self.table_filtered.setColumnCount(len(self.headers_integrated))
        self.table_filtered.setHorizontalHeaderLabels(self.headers_integrated)
        filter_layout.addWidget(report_group)
        filter_layout.addWidget(self.table_filtered)
        self.zest_subtabs.addTab(self.tab_zest_filter, "Filtry / Raporty")

        self.tab_zest_matrix = QWidget()
        matrix_layout = QVBoxLayout(self.tab_zest_matrix)
        matrix_group = QGroupBox("Generowanie Listy Kompletacyjnej (Macierz Maszyn)")
        matrix_group_layout = QHBoxLayout(matrix_group)
        self.combo_wydzial_mx = CheckableComboBox()
        self.combo_wydzial_mx.setMinimumWidth(160)
        self.combo_wip_mx = QComboBox()
        self.btn_apply_matrix = QPushButton("🧮 Generuj Macierz")
        self.btn_apply_matrix.setStyleSheet("background-color: #F39C12; font-weight: bold; color: white; padding: 6px 15px;")
        self.btn_apply_matrix.clicked.connect(self.apply_matrix_filter)

        matrix_group_layout.addWidget(QLabel("Wydział:"))
        matrix_group_layout.addWidget(self.combo_wydzial_mx)
        matrix_group_layout.addWidget(QLabel("WIP:"))
        matrix_group_layout.addWidget(self.combo_wip_mx)
        matrix_group_layout.addSpacing(20)
        matrix_group_layout.addWidget(self.btn_apply_matrix)
        matrix_group_layout.addStretch()

        self.table_matrix = QTableWidget()
        self.table_matrix.setColumnCount(8)
        self.table_matrix.setHorizontalHeaderLabels(["Lp.", "Poz. Sur.", "Nr Pozycji", "Opis", "Przepływ", "Mag", "Główne CR", "Dostawca"])
        matrix_layout.addWidget(matrix_group)
        matrix_layout.addWidget(self.table_matrix)
        self.zest_subtabs.addTab(self.tab_zest_matrix, "Macierz Maszyn")

        self.tab_master_widget = QWidget()
        master_lay = QVBoxLayout(self.tab_master_widget)
        master_info = QLabel("💎 Centralna Baza Wszystkich Unikalnych Pozycji (z D. Efektywną i Ważnością)")
        master_info.setStyleSheet("color: #1F618D; font-style: italic; margin-bottom: 5px;")
        self.table_master = QTableWidget()
        self.table_master.setColumnCount(len(self.headers_master))
        self.table_master.setHorizontalHeaderLabels(self.headers_master)
        master_lay.addWidget(master_info)
        master_lay.addWidget(self.table_master)
        self.zest_subtabs.addTab(self.tab_master_widget, "💎 Baza Pozycji (Master)")

        zest_layout.addWidget(self.zest_subtabs)
        self.main_tabs.addTab(self.tab_zest, "📊 ZESTAWIENIE")

        # ZAKŁADKA 3
        self.tab_potrzeby_main = QWidget()
        p_main_layout = QVBoxLayout(self.tab_potrzeby_main)
        self.potrzeby_subtabs = QTabWidget()

        self.tab_p_dane = QWidget()
        potrzeby_layout = QVBoxLayout(self.tab_p_dane)
        potrzeby_controls = QHBoxLayout()
        self.btn_load_p_seq = QPushButton("📁 1. WCZYTAJ LISTĘ SEKWENCJI")
        self.btn_load_p_seq.setStyleSheet("background-color: #D5F5E3;")
        self.btn_load_p_seq.clicked.connect(lambda: self.run_import("import_potrzeby_seq", False))
        self.btn_load_p_exec = QPushButton("📁 2. WCZYTAJ PLIK WYKONANIA")
        self.btn_load_p_exec.setStyleSheet("background-color: #D5F5E3;")
        self.btn_load_p_exec.clicked.connect(lambda: self.run_import("import_potrzeby_exec", False))

        potrzeby_controls.addWidget(self.btn_load_p_seq)
        potrzeby_controls.addWidget(self.btn_load_p_exec)
        potrzeby_controls.addStretch()
        potrzeby_layout.addLayout(potrzeby_controls)

        self.table_potrzeby = QTableWidget()
        self.table_potrzeby.setColumnCount(len(self.headers_potrzeby))
        self.table_potrzeby.setHorizontalHeaderLabels(self.headers_potrzeby)
        potrzeby_layout.addWidget(self.table_potrzeby)
        self.potrzeby_subtabs.addTab(self.tab_p_dane, "Dane Sekwencji")

        self.tab_p_slownik = QWidget()
        slownik_layout = QHBoxLayout(self.tab_p_slownik)
        status_group = QGroupBox("1. Słownik Statusów (Wybierz, które generują zapotrzebowanie)")
        status_layout = QVBoxLayout(status_group)
        self.table_status = QTableWidget()
        self.table_status.setColumnCount(2)
        self.table_status.setHorizontalHeaderLabels(["Status Maszyny", "Licz Potrzeby?"])
        self.table_status.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        
        status_buttons = QHBoxLayout()
        self.btn_fetch_statuses = QPushButton("🔄 Pobierz statusy")
        self.btn_fetch_statuses.clicked.connect(self.populate_status_dict)
        self.btn_add_status_row = QPushButton("➕ Dodaj Wiersz")
        self.btn_add_status_row.clicked.connect(lambda: self.add_status_row())
        self.btn_remove_status_row = QPushButton("➖ Usuń Wiersz")
        self.btn_remove_status_row.setStyleSheet("color: #C0392B;")
        self.btn_remove_status_row.clicked.connect(self.remove_status_row)
        
        status_buttons.addWidget(self.btn_fetch_statuses)
        status_buttons.addWidget(self.btn_add_status_row)
        status_buttons.addWidget(self.btn_remove_status_row)
        status_layout.addLayout(status_buttons)
        status_layout.addWidget(self.table_status)
        slownik_layout.addWidget(status_group)

        dates_group = QGroupBox("2. Konfiguracja Zakresów")
        dates_layout = QVBoxLayout(dates_group)
        mode_layout = QHBoxLayout()
        self.radio_date = QRadioButton("Kalkuluj po Datach")
        self.radio_qty = QRadioButton("Kalkuluj po Ilości Maszyn")
        self.mode_group = QButtonGroup()
        self.mode_group.addButton(self.radio_date)
        self.mode_group.addButton(self.radio_qty)
        self.radio_date.toggled.connect(self.on_mode_changed)
        mode_layout.addWidget(self.radio_date)
        mode_layout.addWidget(self.radio_qty)
        mode_layout.addStretch()
        dates_layout.addLayout(mode_layout)

        base_layout = QHBoxLayout()
        base_layout.addWidget(QLabel("Data Bazowa (Startowa):"))
        self.date_base = QDateEdit()
        self.date_base.setCalendarPopup(True)
        self.date_base.dateChanged.connect(self.on_spin_changed)
        base_layout.addWidget(self.date_base)
        base_layout.addStretch()
        dates_layout.addLayout(base_layout)

        r1_layout = QHBoxLayout()
        self.lbl_r1_text = QLabel("Zakres 1:")
        self.spin_r1 = QSpinBox()
        self.spin_r1.setRange(1, 1000)
        self.spin_r1.valueChanged.connect(self.on_spin_changed)
        self.lbl_r1_target = QLabel("-> Wyliczona Data: ")
        self.lbl_r1_target.setStyleSheet("color: #2E86C1; font-weight: bold;")
        r1_layout.addWidget(self.lbl_r1_text)
        r1_layout.addWidget(self.spin_r1)
        r1_layout.addWidget(self.lbl_r1_target)
        r1_layout.addStretch()
        dates_layout.addLayout(r1_layout)

        r2_layout = QHBoxLayout()
        self.lbl_r2_text = QLabel("Zakres 2:")
        self.spin_r2 = QSpinBox()
        self.spin_r2.setRange(1, 1000)
        self.spin_r2.valueChanged.connect(self.on_spin_changed)
        self.lbl_r2_target = QLabel("-> Wyliczona Data: ")
        self.lbl_r2_target.setStyleSheet("color: #2E86C1; font-weight: bold;")
        r2_layout.addWidget(self.lbl_r2_text)
        r2_layout.addWidget(self.spin_r2)
        r2_layout.addWidget(self.lbl_r2_target)
        r2_layout.addStretch()
        dates_layout.addLayout(r2_layout)

        dates_layout.addSpacing(20)
        self.btn_apply_potrzeby = QPushButton("🧮 PRZELICZ POTRZEBY W ZESTAWIENIU")
        self.btn_apply_potrzeby.setStyleSheet("background-color: #F1C40F; font-size: 14px; padding: 15px; font-weight:bold;")
        self.btn_apply_potrzeby.clicked.connect(self.trigger_potrzeby_calc)
        dates_layout.addWidget(self.btn_apply_potrzeby)

        self.lbl_missing_vars = QLabel("Oczekuję na przeliczenie Zestawienia...")
        self.lbl_missing_vars.setWordWrap(True)
        self.lbl_missing_vars.setStyleSheet("background-color: #EAEDED; padding: 5px; margin-top: 10px;")
        dates_layout.addWidget(self.lbl_missing_vars)
        dates_layout.addStretch()

        slownik_layout.addWidget(dates_group)
        self.potrzeby_subtabs.addTab(self.tab_p_slownik, "Konfiguracja")
        p_main_layout.addWidget(self.potrzeby_subtabs)
        self.main_tabs.addTab(self.tab_potrzeby_main, "📝 POTRZEBY")

        # ZAKŁADKA 4: PORÓWNANIE ZESTAWIEŃ
        self.tab_compare = QWidget()
        compare_layout = QVBoxLayout(self.tab_compare)

        compare_group = QGroupBox("Porównanie Dwóch Zestawień Materiałowych (BOM z różnych dat)")
        compare_group_layout = QVBoxLayout(compare_group)

        row_cmp1 = QHBoxLayout()
        row_cmp1.addWidget(QLabel("Zestawienie 1 (wcześniejsze):"))
        self.txt_cmp_z1_path = QLineEdit()
        self.txt_cmp_z1_path.setReadOnly(True)
        self.btn_load_cmp_z1 = QPushButton("📁 WCZYTAJ Z1")
        self.btn_load_cmp_z1.clicked.connect(lambda: self.choose_compare_file(1))
        row_cmp1.addWidget(self.txt_cmp_z1_path)
        row_cmp1.addWidget(self.btn_load_cmp_z1)
        compare_group_layout.addLayout(row_cmp1)

        row_cmp2 = QHBoxLayout()
        row_cmp2.addWidget(QLabel("Zestawienie 2 (późniejsze):"))
        self.txt_cmp_z2_path = QLineEdit()
        self.txt_cmp_z2_path.setReadOnly(True)
        self.btn_load_cmp_z2 = QPushButton("📁 WCZYTAJ Z2")
        self.btn_load_cmp_z2.clicked.connect(lambda: self.choose_compare_file(2))
        row_cmp2.addWidget(self.txt_cmp_z2_path)
        row_cmp2.addWidget(self.btn_load_cmp_z2)
        compare_group_layout.addLayout(row_cmp2)

        row_cmp3 = QHBoxLayout()
        self.chk_cmp_detect_changes = QCheckBox("Wykrywaj też zmiany atrybutów (Przepływ/Mag/Opis/Typ/Dostawca) dla pozycji obecnych w obu zestawieniach")
        self.chk_cmp_detect_changes.setChecked(True)
        self.btn_run_compare = QPushButton("⚖️ PORÓWNAJ ZESTAWIENIA")
        self.btn_run_compare.setStyleSheet("background-color: #E67E22; color: white; font-weight: bold; padding: 6px 15px;")
        self.btn_run_compare.clicked.connect(self.run_compare)
        row_cmp3.addWidget(self.chk_cmp_detect_changes)
        row_cmp3.addStretch()
        row_cmp3.addWidget(self.btn_run_compare)
        compare_group_layout.addLayout(row_cmp3)

        self.lbl_cmp_dates = QLabel("📅 Data Zestawienia 1: —     |     📅 Data Zestawienia 2: —")
        self.lbl_cmp_dates.setStyleSheet("color: #117864; font-style: italic; font-weight: normal;")
        compare_group_layout.addWidget(self.lbl_cmp_dates)

        compare_layout.addWidget(compare_group)

        legend = QLabel("🟢 DODANO — nowa pozycja w Zestawieniu 2      🔴 USUNIĘTO — pozycja obecna tylko w Zestawieniu 1      🟡 ZMIENIONO — zmiana atrybutów (Przepływ / Mag / Opis / Typ / Dostawca)")
        legend.setStyleSheet("color: #566573; font-weight: normal; margin-top: 2px; margin-bottom: 2px;")
        compare_layout.addWidget(legend)

        self.table_compare = QTableWidget()
        self.table_compare.setColumnCount(len(self.headers_compare))
        self.table_compare.setHorizontalHeaderLabels(self.headers_compare)
        compare_layout.addWidget(self.table_compare)

        self.main_tabs.addTab(self.tab_compare, "🔀 PORÓWNANIE ZESTAWIEŃ")

        main_layout.addWidget(self.main_tabs)

        # GLOBALNY DÓŁ
        self.lbl_timestamps = QLabel("📅 DATY ZRZUTÓW ➔ Oczekuję na dane...")
        self.lbl_timestamps.setStyleSheet("background-color: #E8F8F5; padding: 6px; border: 1px solid #1ABC9C; color: #117864;")
        main_layout.addWidget(self.lbl_timestamps)

        search_layout = QHBoxLayout()
        search_layout.addWidget(QLabel("🔎 Szukaj w całej bazie:"))
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Wpisz szukaną frazę i wciśnij ENTER...")
        self.search_input.returnPressed.connect(self.perform_deep_search)
        search_layout.addWidget(self.search_input)
        
        self.btn_search = QPushButton("SZUKAJ")
        self.btn_search.setStyleSheet("background-color: #3498DB; color: white; font-weight: bold;")
        self.btn_search.clicked.connect(self.perform_deep_search)
        search_layout.addWidget(self.btn_search)
        
        self.btn_clear_search = QPushButton("WYCZYŚĆ")
        self.btn_clear_search.setStyleSheet("background-color: #95A5A6; color: white; font-weight: bold;")
        self.btn_clear_search.clicked.connect(self.clear_search)
        search_layout.addWidget(self.btn_clear_search)
        
        self.lbl_record_count = QLabel("Rekordów: 0")
        self.lbl_record_count.setStyleSheet("color: #C0392B; font-weight: bold; margin-left: 15px; margin-right: 15px;")
        search_layout.addWidget(self.lbl_record_count)
        
        self.btn_export = QPushButton("💾 EKSPORTUJ PEŁNE DANE")
        self.btn_export.clicked.connect(lambda: self.export_data(use_visible_only=False))
        self.btn_export.setStyleSheet("background-color: #D4E6F1; font-weight: bold;")
        search_layout.addWidget(self.btn_export)

        self.btn_export_filtered = QPushButton("🔍 EKSPORTUJ WYSZUKANE")
        self.btn_export_filtered.clicked.connect(lambda: self.export_data(use_visible_only=True))
        self.btn_export_filtered.setStyleSheet("background-color: #FAD7A1; font-weight: bold;")
        search_layout.addWidget(self.btn_export_filtered)
        main_layout.addLayout(search_layout)

        progress_layout = QHBoxLayout()
        self.progress = QProgressBar()
        self.progress.hide()
        self.btn_cancel = QPushButton("🛑 PRZERWIJ")
        self.btn_cancel.setStyleSheet("background-color: #E74C3C; color: white; font-weight: bold;")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.hide()
        self.btn_cancel.clicked.connect(self.cancel_worker)
        
        progress_layout.addWidget(self.progress)
        progress_layout.addWidget(self.btn_cancel)
        main_layout.addLayout(progress_layout)
        
        self.lbl_info = QLabel("Gotowy do pracy.")
        main_layout.addWidget(self.lbl_info)

        tables = [self.table_multi, self.table_tj, self.table_cr, self.table_kto,
                  self.table_firmy, self.table_mal, self.table_seq, self.table_raw,
                  self.table_integrated, self.table_filtered, self.table_matrix, self.table_potrzeby, self.table_master,
                  self.table_compare]
        for t in tables:
            t.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
            t.verticalHeader().setDefaultSectionSize(25) 
            t.setWordWrap(False) 

        self.main_tabs.currentChanged.connect(self.on_tab_changed)
        self.sub_tabs.currentChanged.connect(self.on_tab_changed)
        self.potrzeby_subtabs.currentChanged.connect(self.on_tab_changed)
        self.zest_subtabs.currentChanged.connect(self.on_tab_changed)

        container = QWidget()
        container.setLayout(main_layout)
        self.setCentralWidget(container)

        self.db_setup()
        self.init_logic()
        
        QTimer.singleShot(100, self.check_and_load_existing_data)

    def db_setup(self):
        conn = sqlite3.connect(self.db_path)
        try:
            cols = conn.execute("PRAGMA table_info(master_items_cache)").fetchall()
            if cols and len(cols) != 13:
                conn.execute("DROP TABLE master_items_cache")
        except: pass

        conn.execute("CREATE TABLE IF NOT EXISTS bom_flat (parent TEXT, lin TEXT, child TEXT, opis TEXT, tp TEXT, defek TEXT, dwazn TEXT, ilosc TEXT, jm TEXT, brk TEXT, mag TEXT, opr TEXT, lvl_plik TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS tj_flat (item TEXT, desc1 TEXT, j_tech TEXT, jm TEXT, techn TEXT, desc2 TEXT, oper TEXT, zad TEXT, opis TEXT, c_r TEXT, masz TEXT, cz_tpz TEXT, czas_jed TEXT, zaj_pr TEXT, zaj_ma TEXT, nakl TEXT, inf_dod TEXT, data_ef TEXT, data_wa TEXT, r_wst TEXT, pt_zl TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS cr_flat (main_cr TEXT, cr TEXT, opis TEXT, typ TEXT, wip TEXT, pracownik TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS kto_flat (item TEXT PRIMARY KEY, flow TEXT, typ TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS firmy_flat (item TEXT PRIMARY KEY, supp_code TEXT, supp_name TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS mal_flat (painted TEXT PRIMARY KEY, unpainted TEXT, typ TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS seq_flat (variant TEXT PRIMARY KEY)")
        conn.execute("CREATE TABLE IF NOT EXISTS potrzeby_seq (vin9 TEXT PRIMARY KEY, seria TEXT, model TEXT, variant TEXT, vin TEXT, order_id TEXT, variants TEXT, p_date TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS potrzeby_exec (vin9 TEXT PRIMARY KEY, status TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS metadata (key TEXT PRIMARY KEY, value TEXT)")
        conn.execute("CREATE TABLE IF NOT EXISTS master_items_cache (sur TEXT, item TEXT, opis TEXT, typ TEXT, flow TEXT, cr TEXT, wip TEXT, s_code TEXT, s_name TEXT, defek TEXT, dwazn TEXT, jm TEXT, lvl TEXT)")
        conn.close()

    def get_config(self):
        default = {"last_dir": "", "seq_dir": "", "import_cr_path": "", "use_seq": False}
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, 'r', encoding='utf-8') as f:
                    default.update(json.load(f))
            except: pass
        return default

    def save_config(self, key, value):
        cfg = self.get_config()
        cfg[key] = value
        with open(self.config_path, 'w', encoding='utf-8') as f:
            json.dump(cfg, f)

    def init_logic(self):
        cfg = self.get_config()
        self.txt_seq_dir.setText(cfg.get("seq_dir", ""))
        self.txt_cr_path.setText(cfg.get("import_cr_path", ""))
        self.chk_use_seq.setChecked(cfg.get("use_seq", False))
        self.chk_use_seq_zest.setChecked(cfg.get("use_seq", False))
        
        if cfg.get('calc_mode', 'date') == 'qty': 
            self.radio_qty.setChecked(True)
        else: 
            self.radio_date.setChecked(True)
            
        base_d = cfg.get('base_date', '')
        if base_d: self.date_base.setDate(QDate.fromString(base_d, "yyyy-MM-dd"))
        else: self.date_base.setDate(QDate.currentDate())
            
        self.spin_r1.setValue(cfg.get('range1', 1))
        self.spin_r2.setValue(cfg.get('range2', 3))
        self.on_mode_changed()
        
        self.table_status.setRowCount(0)
        for st_name, is_checked in cfg.get('status_dict', {}).items():
            self.add_status_row(st_name, is_checked)

    def closeEvent(self, event):
        cfg = self.get_config()
        cfg['calc_mode'] = 'date' if self.radio_date.isChecked() else 'qty'
        cfg['base_date'] = self.date_base.date().toString("yyyy-MM-dd")
        cfg['range1'] = self.spin_r1.value()
        cfg['range2'] = self.spin_r2.value()

        status_dict = {}
        for row in range(self.table_status.rowCount()):
            st_name = self.table_status.item(row, 0).text()
            chk = self.table_status.cellWidget(row, 1).layout().itemAt(0).widget()
            status_dict[st_name] = chk.isChecked()
            
        cfg['status_dict'] = status_dict

        with open(self.config_path, 'w', encoding='utf-8') as f:
            json.dump(cfg, f)
        event.accept()

    def choose_cr_file(self):
        f, _ = QFileDialog.getOpenFileName(self, "Wybierz Słownik CR", self.get_config().get("last_dir", ""), "Excel (*.xlsx *.xls)")
        if f:
            self.txt_cr_path.setText(f)
            self.save_config("import_cr_path", f)
            self.save_config("last_dir", os.path.dirname(f))

    def choose_seq_dir(self):
        d = QFileDialog.getExistingDirectory(self, "Wybierz folder z sekwencjami", self.txt_seq_dir.text())
        if d:
            self.txt_seq_dir.setText(d)
            self.save_config("seq_dir", d)

    def direct_load_cr(self):
        if not self.txt_cr_path.text() or not os.path.exists(self.txt_cr_path.text()):
            QMessageBox.warning(self, "Błąd", "Wskaż najpierw prawidłowy plik Słownika CR.")
            return
        self.run_import("import_cr", build_integration=True, filepath=self.txt_cr_path.text())

    def direct_load_seq(self):
        if not self.txt_seq_dir.text() or not os.path.isdir(self.txt_seq_dir.text()):
            QMessageBox.warning(self, "Błąd", "Wskaż najpierw prawidłowy folder sekwencji.")
            return
        self.run_import("scan_seq", build_integration=True)

    def check_and_load_existing_data(self):
        conn = sqlite3.connect(self.db_path)
        cur = conn.cursor()
        try: c1 = cur.execute("SELECT COUNT(*) FROM bom_flat").fetchone()[0]
        except sqlite3.OperationalError: c1 = 0
            
        if c1 > 0:
            self.lbl_info.setText("Odtwarzanie ostatniego stanu z pamięci w tle...")
            self.lock_ui()
            self.worker = BaanWorker(filepath=None, db_path=self.db_path, action="startup_load", sequence_dir=self.txt_seq_dir.text(), use_sequence=self.chk_use_seq.isChecked(), build_integration=False, variant_cr_filter="Wszystkie")
            self.worker.progress.connect(self.update_status)
            self.worker.finished.connect(lambda dummy_dict, count, ts: self.on_finished(count, ts))
            self.worker.error.connect(self.on_error)
            self.worker.start()
        conn.close()

    def on_mode_changed(self):
        if self.radio_date.isChecked():
            self.lbl_r1_text.setText("Zakres 1 (Dni Roboczych):")
            self.lbl_r2_text.setText("Zakres 2 (Dni Roboczych):")
            self.date_base.setEnabled(True)
            self.calculate_target_dates()
        else:
            self.lbl_r1_text.setText("Zakres 1 (Ilość Maszyn):")
            self.lbl_r2_text.setText("Zakres 2 (Ilość Maszyn):")
            self.date_base.setEnabled(False)
            self.lbl_r1_target.setText(f"-> Odliczy: {self.spin_r1.value()} szt.")
            self.lbl_r2_target.setText(f"-> Odliczy: {self.spin_r2.value()} szt.")

    def on_spin_changed(self):
        if self.radio_date.isChecked(): self.calculate_target_dates()
        else:
            self.lbl_r1_target.setText(f"-> Odliczy: {self.spin_r1.value()} szt.")
            self.lbl_r2_target.setText(f"-> Odliczy: {self.spin_r2.value()} szt.")

    def calculate_target_dates(self):
        if not self.radio_date.isChecked(): return
        
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        try:
            cursor.execute("SELECT DISTINCT p_date FROM potrzeby_seq WHERE p_date IS NOT NULL AND p_date != '' ORDER BY p_date")
            factory_dates = [r[0] for r in cursor.fetchall()]
        except:
            factory_dates = []
        conn.close()

        base_d = self.date_base.date().toString("yyyy-MM-dd")
        days_r1 = max(0, self.spin_r1.value() - 1)
        days_r2 = max(0, self.spin_r2.value() - 1)

        if not factory_dates:
            def add_working_days(start_qdate, work_days):
                current = start_qdate
                added = 0
                while added < work_days:
                    current = current.addDays(1)
                    if current.dayOfWeek() < 6: 
                        added += 1
                return current.toString("yyyy-MM-dd")

            target_1 = add_working_days(self.date_base.date(), days_r1)
            target_2 = add_working_days(self.date_base.date(), days_r2)
        else:
            idx = next((i for i, fd in enumerate(factory_dates) if fd >= base_d), len(factory_dates) - 1)
            t1_idx = min(idx + days_r1, len(factory_dates) - 1)
            t2_idx = min(idx + days_r2, len(factory_dates) - 1)
            target_1 = factory_dates[t1_idx]
            target_2 = factory_dates[t2_idx]

        self.current_target_1 = target_1
        self.current_target_2 = target_2
        self.lbl_r1_target.setText(f"-> Data: {target_1}")
        self.lbl_r2_target.setText(f"-> Data: {target_2}")

    def populate_status_dict(self):
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT DISTINCT status FROM potrzeby_exec WHERE status IS NOT NULL AND status != ''")
        db_statuses = [r[0] for r in cursor.fetchall()]
        conn.close()

        current_statuses = {}
        for row in range(self.table_status.rowCount()):
            st_name = self.table_status.item(row, 0).text()
            chk = self.table_status.cellWidget(row, 1).layout().itemAt(0).widget()
            current_statuses[st_name] = chk.isChecked()

        added_new = 0
        for st in db_statuses:
            if st not in current_statuses:
                current_statuses[st] = True 
                added_new += 1

        self.table_status.setRowCount(0)
        for st_name, is_checked in current_statuses.items():
            self.add_status_row(st_name, is_checked)

        if added_new > 0: QMessageBox.information(self, "Zaktualizowano", f"Dodano {added_new} nowych statusów.")
        elif db_statuses: QMessageBox.information(self, "Aktualne", "Brak nowych statusów w bazie.")
        else: QMessageBox.information(self, "Brak Statusów", "Najpierw wgraj plik Wykonania.")

    def add_status_row(self, status_name="Nowy Status", checked=True):
        row_idx = self.table_status.rowCount()
        self.table_status.insertRow(row_idx)
        it_name = QTableWidgetItem(status_name)
        self.table_status.setItem(row_idx, 0, it_name)
        chk_widget = QWidget()
        chk_layout = QHBoxLayout(chk_widget)
        chk_box = QCheckBox("TAK")
        chk_box.setChecked(checked)
        chk_layout.addWidget(chk_box)
        chk_layout.setAlignment(Qt.AlignCenter)
        chk_layout.setContentsMargins(0,0,0,0)
        self.table_status.setCellWidget(row_idx, 1, chk_widget)

    def remove_status_row(self):
        current_row = self.table_status.currentRow()
        if current_row >= 0: self.table_status.removeRow(current_row)
        else: QMessageBox.information(self, "Brak zaznaczenia", "Kliknij na status do usunięcia.")

    def trigger_potrzeby_calc(self):
        active_statuses = []
        for row in range(self.table_status.rowCount()):
            st_name = self.table_status.item(row, 0).text()
            chk = self.table_status.cellWidget(row, 1).layout().itemAt(0).widget()
            if chk.isChecked(): active_statuses.append(st_name)
                
        cfg = {
            'active': True,
            'mode': 'date' if self.radio_date.isChecked() else 'qty',
            'val1': self.spin_r1.value(),
            'val2': self.spin_r2.value(),
            'target1': getattr(self, 'current_target_1', '2099-01-01'),
            'target2': getattr(self, 'current_target_2', '2099-01-01'),
            'statuses': active_statuses
        }
        self.last_potrzeby_config = cfg
        self.lock_ui()
        self.worker = BaanWorker(filepath="", db_path=self.db_path, action="load", sequence_dir=self.txt_seq_dir.text(), use_sequence=self.chk_use_seq.isChecked(), fetch_results=True, build_integration=True, potrzeby_config=cfg, variant_cr_filter=self.combo_variant_cr_filter.currentText())
        self.worker.progress.connect(self.update_status)
        self.worker.finished.connect(lambda dummy_dict, count, ts: self.on_finished(count, ts))
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def cancel_worker(self):
        if hasattr(self, 'worker') and self.worker.isRunning():
            self.btn_cancel.setEnabled(False)
            self.lbl_info.setText("⏳ Zatrzymywanie...")
            self.worker.cancel()

    def lock_ui(self):
        for btn in [self.btn_load_bom, self.btn_load_tj, self.btn_load_kto, self.btn_load_firmy, self.btn_load_mal, self.btn_change_cr, self.btn_load_cr, self.btn_change_seq, self.btn_load_seq, self.btn_export, self.btn_batch_run, self.btn_rebuild_zest, self.btn_rebuild_bom, self.btn_load_p_seq, self.btn_load_p_exec, self.btn_apply_potrzeby, self.btn_apply_filter, self.btn_apply_sum, self.btn_apply_matrix, self.btn_search, self.btn_clear_search, self.btn_remove_status_row, self.btn_load_cmp_z1, self.btn_load_cmp_z2, self.btn_run_compare]:
            btn.setEnabled(False)
        self.btn_cancel.setEnabled(True)
        self.btn_cancel.show()
        self.progress.show()

    def unlock_ui(self):
        for btn in [self.btn_load_bom, self.btn_load_tj, self.btn_load_kto, self.btn_load_firmy, self.btn_load_mal, self.btn_change_cr, self.btn_load_cr, self.btn_change_seq, self.btn_load_seq, self.btn_export, self.btn_batch_run, self.btn_rebuild_zest, self.btn_rebuild_bom, self.btn_load_p_seq, self.btn_load_p_exec, self.btn_apply_potrzeby, self.btn_apply_filter, self.btn_apply_sum, self.btn_apply_matrix, self.btn_search, self.btn_clear_search, self.btn_remove_status_row, self.btn_load_cmp_z1, self.btn_load_cmp_z2, self.btn_run_compare]:
            btn.setEnabled(True)
        self.btn_cancel.hide()
        self.btn_cancel.setEnabled(False)
        self.progress.hide()

    def run_import(self, action_type, build_integration=False, filepath=None):
        if action_type in ["import_potrzeby_seq", "import_potrzeby_exec"] and not filepath:
            title = "Wybierz pliki Sekwencji" if action_type == "import_potrzeby_seq" else "Wybierz pliki Wykonania"
            files, _ = QFileDialog.getOpenFileNames(self, title, self.get_config().get("last_dir", ""), "Wszystkie pliki (*)")
            if not files: return
            self.save_config("last_dir", os.path.dirname(files[0]))
            self.lock_ui()
            self.batch_queue = [(action_type + "_multi", files)]
            self.batch_rebuild = build_integration
            self.process_next_batch_task()
            return
            
        if action_type != "scan_seq" and not filepath:
            filepath, _ = QFileDialog.getOpenFileName(self, "Wybierz plik", self.get_config().get("last_dir", ""), "Wszystkie pliki (*)")
            if not filepath: return
            self.save_config("last_dir", os.path.dirname(filepath))
            self.save_config(f"{action_type}_path", filepath)
        
        self.lock_ui()
        self.batch_queue = [(action_type, filepath)]
        self.batch_rebuild = build_integration
        self.process_next_batch_task()

    def run_batch(self):
        cfg = self.get_config()
        self.batch_queue = []
        missing = []
        mapping = [
            (self.chk_b_bom, 'import_bom', 'BOM'),
            (self.chk_b_tj, 'import_tj', 'TECH (TJ)'),
            (self.chk_b_cr, 'import_cr', 'Słownik CR'),
            (self.chk_b_kto, 'import_kto', 'KTO'),
            (self.chk_b_firmy, 'import_firmy', 'FIRMY'),
            (self.chk_b_mal, 'import_mal', 'MALOWANIE'),
            (self.chk_b_seq, 'scan_seq', 'BAZA WARIANTÓW SEKWENCJI')
        ]
        for chk, action, name in mapping:
            if chk.isChecked():
                if action == "scan_seq":
                    path = self.txt_seq_dir.text()
                    if path and os.path.isdir(path): self.batch_queue.append((action, path))
                    else: missing.append(name)
                else:
                    path = cfg.get(f"{action}_path", "")
                    if path and os.path.exists(path): self.batch_queue.append((action, path))
                    else: missing.append(name)
        if missing:
            QMessageBox.warning(self, "Brak ścieżek", f"Brakuje plików dla:\n\n{', '.join(missing)}")
            return

        self.batch_rebuild = self.chk_b_rebuild.isChecked()
        if not self.batch_queue and not self.batch_rebuild: return
        self.lock_ui()
        self.process_next_batch_task()

    def process_next_batch_task(self):
        if self.batch_queue:
            action, path = self.batch_queue.pop(0)
            self.worker = BaanWorker(filepath=path, db_path=self.db_path, action=action, sequence_dir=self.txt_seq_dir.text(), use_sequence=self.chk_use_seq.isChecked(), fetch_results=False, build_integration=False, variant_cr_filter="Wszystkie")
            self.worker.progress.connect(self.update_status)
            self.worker.finished.connect(lambda dummy_dict, c, t: self.process_next_batch_task())
            self.worker.error.connect(self.on_error)
            self.worker.start()
        else:
            self.worker = BaanWorker(filepath="", db_path=self.db_path, action="load", sequence_dir=self.txt_seq_dir.text(), use_sequence=self.chk_use_seq.isChecked(), fetch_results=True, build_integration=self.batch_rebuild, potrzeby_config=self.last_potrzeby_config, variant_cr_filter=self.combo_variant_cr_filter.currentText())
            self.worker.progress.connect(self.update_status)
            self.worker.finished.connect(lambda dummy_dict, c, t: self.on_finished(c, t))
            self.worker.error.connect(self.on_error)
            self.worker.start()

    def reload_tree(self):
        self.lock_ui()
        self.worker = BaanWorker(filepath=None, db_path=self.db_path, action="load", sequence_dir=self.txt_seq_dir.text(), use_sequence=self.chk_use_seq.isChecked(), fetch_results=True, build_integration=True, potrzeby_config=self.last_potrzeby_config, variant_cr_filter=self.combo_variant_cr_filter.currentText())
        self.worker.progress.connect(self.update_status)
        self.worker.finished.connect(lambda dummy_dict, c, t: self.on_finished(c, t))
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def update_status(self, val, txt):
        self.progress.setValue(val)
        self.lbl_info.setText(txt)

    def on_error(self, err):
        self.batch_queue.clear()
        self.unlock_ui()
        if "przerwana" in err.lower(): self.lbl_info.setText("❌ " + err)
        else: QMessageBox.critical(self, "Błąd", err)

    def on_finished(self, matched_count, ts_dict):
        results_dict = self.worker.result_data
        
        self.full_integrated_data = results_dict.get('integrated', [])
        self.full_tree_data = self.full_integrated_data 
        
        self.full_tj_data = results_dict.get('tj', [])
        self.full_cr_data = results_dict.get('cr', [])
        self.full_kto_data = results_dict.get('kto', [])
        self.full_firmy_data = results_dict.get('firmy', [])
        self.full_mal_data = results_dict.get('mal', [])
        self.full_seq_data = results_dict.get('seq_variants', [])
        self.full_potrzeby_data = results_dict.get('potrzeby', [])
        self.full_raw_bom = results_dict.get('raw', [])
        self.full_master_items = results_dict.get('master_items', [])
        
        if 'potrzeby_config' in results_dict:
            self.last_potrzeby_config = results_dict['potrzeby_config']
        
        ignore_list = ('pl2', 'pl3', 'plc', 'pl20', 'pl30', 'plc0')
        wydzialy = sorted(list(set([str(row[0]).strip().upper() for row in self.full_cr_data if row[0] and not str(row[0]).strip().lower().startswith(ignore_list)])))
        wips = sorted(list(set([str(row[4]).strip().upper() for row in self.full_cr_data if row[4] and not str(row[4]).strip().lower().startswith(ignore_list)])))
        
        current_cr_filter = self.combo_variant_cr_filter.currentText()
        self.combo_variant_cr_filter.blockSignals(True)
        self.combo_variant_cr_filter.clear()
        self.combo_variant_cr_filter.addItem("Wszystkie")
        self.combo_variant_cr_filter.addItems(wydzialy)
        idx_cr = self.combo_variant_cr_filter.findText(current_cr_filter)
        if idx_cr >= 0:
            self.combo_variant_cr_filter.setCurrentIndex(idx_cr)
        self.combo_variant_cr_filter.blockSignals(False)

        self.combo_wydzial.clear()
        self.combo_wydzial.addItem("Wszystkie")
        self.combo_wydzial.addItems(wydzialy)
        
        self.combo_wip.clear()
        self.combo_wip.addItem("Wszystkie")
        self.combo_wip.addItems(wips)
        
        self.combo_wydzial_mx.clear()
        self.combo_wydzial_mx.addItem("Wszystkie")
        self.combo_wydzial_mx.addItems(wydzialy)
        
        self.combo_wip_mx.clear()
        self.combo_wip_mx.addItem("Wszystkie")
        self.combo_wip_mx.addItems(wips)

        # Wypełniamy nowe combo dla Raportu CR

        
        t_bom = ts_dict.get('import_bom', '-')
        t_tj = ts_dict.get('import_tj', '-')
        t_cr = ts_dict.get('import_cr', '-')
        t_kto = ts_dict.get('import_kto', '-')
        t_firmy = ts_dict.get('import_firmy', '-')
        t_mal = ts_dict.get('import_mal', '-')
        
        conn = sqlite3.connect(self.db_path)
        try:
            old_cols_check = conn.execute("PRAGMA table_info(master_items_cache)").fetchall()
            if old_cols_check and len(old_cols_check) < 13:
                self.lbl_timestamps.setText(f"📅 Baza: {ts_dict.get('import_bom', '-')} | ⚠️ UWAGA: Wczytano stare dane! Kliknij Zbuduj Integrację.")
                QMessageBox.information(self, "Aktualizacja bazy", "Widzisz przesunięte kolumny, ponieważ program wczytał stare dane z poprzedniej sesji. Kliknij 'Zbuduj Integrację (Odśwież)', aby nadpisać bazę w nowym formacie!")
            else:
                self.lbl_timestamps.setText(f"📅 DATY: BOM:{t_bom} | TJ:{t_tj} | CR:{t_cr} | KTO:{t_kto} | FIRMY:{t_firmy} | MAL:{t_mal}")
        except: pass
        
        try: total_int = conn.execute("SELECT COUNT(*) FROM integrated_cache").fetchone()[0]
        except: total_int = len(self.full_integrated_data)
        try: total_raw = conn.execute("SELECT COUNT(*) FROM bom_flat").fetchone()[0]
        except: total_raw = len(self.full_raw_bom)
        try: total_master = conn.execute("SELECT COUNT(*) FROM master_items_cache").fetchone()[0]
        except: total_master = len(self.full_master_items)
        conn.close()

        self.table_totals = {
            self.table_integrated: total_int,
            self.table_multi: total_int,
            self.table_raw: total_raw,
            self.table_potrzeby: len(self.full_potrzeby_data),
            self.table_tj: len(self.full_tj_data),
            self.table_cr: len(self.full_cr_data),
            self.table_kto: len(self.full_kto_data),
            self.table_firmy: len(self.full_firmy_data),
            self.table_mal: len(self.full_mal_data),
            self.table_seq: len(self.full_seq_data),
            self.table_filtered: len(self.filtered_data_export),
            self.table_matrix: len(self.matrix_data_export),
            self.table_master: total_master
        }

        self.display_data(self.table_integrated, self.full_integrated_data)
        self.display_data(self.table_potrzeby, self.full_potrzeby_data)
        self.display_data(self.table_multi, self.full_tree_data)
        self.display_data(self.table_tj, self.full_tj_data)
        self.display_data(self.table_cr, self.full_cr_data)
        self.display_data(self.table_kto, self.full_kto_data)
        self.display_data(self.table_firmy, self.full_firmy_data)
        self.display_data(self.table_mal, self.full_mal_data)
        self.display_data(self.table_raw, self.full_raw_bom)
        self.display_data(self.table_master, self.full_master_items)
        
        self.table_seq.setUpdatesEnabled(False)
        self.table_seq.setRowCount(len(self.full_seq_data))
        for r_idx, v in enumerate(sorted(list(self.full_seq_data))):
            it = QTableWidgetItem(str(v))
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            it.setForeground(Qt.black)
            self.table_seq.setItem(r_idx, 0, it)
        self.table_seq.setUpdatesEnabled(True)

        missing = results_dict.get('missing_vars', [])
        if not self.full_potrzeby_data:
            self.lbl_missing_vars.setText("Brak wczytanej sekwencji maszyn.")
            self.lbl_missing_vars.setStyleSheet("color: #7F8C8D; font-weight: bold; background-color: #EAEDED; padding: 5px; border-radius: 3px;")
        elif missing:
            ms = ", ".join(missing[:10]) + (f" ... i {len(missing)-10} innych" if len(missing) > 10 else "")
            self.lbl_missing_vars.setText(f"⚠️ UWAGA: Brakuje {len(missing)} wariantów z Sekwencji:\n{ms}")
            self.lbl_missing_vars.setStyleSheet("color: #C0392B; font-weight: bold; background-color: #FADBD8; padding: 5px; border: 1px solid #C0392B; border-radius: 3px;")
        else:
            self.lbl_missing_vars.setText("✅ Zgodność: 100%. Wszystkie warianty z Sekwencji zostały poprawnie rozwinięte w Zestawieniu.")
            self.lbl_missing_vars.setStyleSheet("color: #27AE60; font-weight: bold; background-color: #D5F5E3; padding: 5px; border: 1px solid #27AE60; border-radius: 3px;")

        self._update_true_row_count(self.table_integrated, self.full_integrated_data)

        self.unlock_ui()
        self.lbl_info.setText("✓ ZAKOŃCZONO.")
        
        if self.radio_date.isChecked():
            self.calculate_target_dates()

    def display_data(self, table, rows):
        table.setUpdatesEnabled(False)
        table.setRowCount(len(rows))
        
        is_potrzeby = (table == self.table_potrzeby)
        # POPRAWKA: Zakładka STRUKTURA BOM pokazuje dane z integrated_cache ale bez kolumn Potrz Z1/Z2
        is_bom_view = (table == self.table_multi)
        col_map = self.bom_view_col_map if is_bom_view else None
        is_compare = (table == self.table_compare)
        compare_colors = {
            "DODANO": QColor("#D5F5E3"),     # zielony - nowa pozycja
            "USUNIĘTO": QColor("#FADBD8"),   # czerwony - pozycja usunięta
            "ZMIENIONO": QColor("#FCF3CF"),  # żółty - zmiana atrybutów
        }

        is_active = self.last_potrzeby_config.get('active', False)
        calc_mode = self.last_potrzeby_config.get('mode', 'date')
        t1 = self.last_potrzeby_config.get('target1', '')
        t2 = self.last_potrzeby_config.get('target2', '')
        v1 = self.last_potrzeby_config.get('val1', 0)
        v2 = self.last_potrzeby_config.get('val2', 0)
        valid_st = [str(s).strip().lower() for s in self.last_potrzeby_config.get('statuses', [])]
        
        valid_machine_count = 0
        max_cols = table.columnCount() 

        for r_idx, r_data in enumerate(rows):
            row_color = None
            if is_potrzeby and is_active:
                if len(r_data) >= 9:
                    p_date = str(r_data[6]).strip()
                    status = str(r_data[8]).strip().lower()
                    if status in valid_st and p_date:
                        if calc_mode == 'date':
                            if p_date <= t1: row_color = QColor("#D5F5E3") 
                            elif p_date <= t2: row_color = QColor("#D6EAF8") 
                        elif calc_mode == 'qty':
                            valid_machine_count += 1
                            if valid_machine_count <= v1: row_color = QColor("#D5F5E3")
                            elif valid_machine_count <= v2: row_color = QColor("#D6EAF8")
            elif is_compare and r_data:
                row_color = compare_colors.get(str(r_data[0]).strip())

            if col_map is not None:
                # Zakładka STRUKTURA BOM: wybieramy tylko odpowiednie kolumny z integrated_cache
                for display_idx, src_idx in enumerate(col_map):
                    if display_idx >= max_cols: break
                    c_data = r_data[src_idx] if src_idx < len(r_data) else ""
                    item = QTableWidgetItem(str(c_data))
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    item.setForeground(Qt.black)
                    if r_data and str(r_data[0]) == '1': item.setBackground(Qt.lightGray)
                    table.setItem(r_idx, display_idx, item)
            else:
                for c_idx, c_data in enumerate(r_data):
                    if c_idx >= max_cols: break
                    item = QTableWidgetItem(str(c_data))
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    item.setForeground(Qt.black)
                    
                    if row_color: item.setBackground(row_color)
                    elif r_data and str(r_data[0]) == '1' and table == self.table_integrated: item.setBackground(Qt.lightGray)
                    elif r_data and str(r_data[0]) == 'SUMA' and table == self.table_filtered: item.setBackground(Qt.lightGray)
                        
                    table.setItem(r_idx, c_idx, item)
        table.setUpdatesEnabled(True)

    def _get_true_db_count(self, table, dataset):
        table_name = ""
        if table == self.table_integrated or table == self.table_multi: table_name = "integrated_cache"
        elif table == self.table_raw: table_name = "bom_flat"
        elif table == self.table_tj: table_name = "tj_flat"
        elif table == self.table_cr: table_name = "cr_flat"
        elif table == self.table_kto: table_name = "kto_flat"
        elif table == self.table_firmy: table_name = "firmy_flat"
        elif table == self.table_mal: table_name = "mal_flat"
        elif table == self.table_seq: table_name = "seq_flat"
        elif table == self.table_potrzeby: table_name = "potrzeby_seq"
        elif table == self.table_master: table_name = "master_items_cache"
            
        if table_name:
            conn = sqlite3.connect(self.db_path)
            try: count = conn.execute(f"SELECT COUNT(*) FROM {table_name}").fetchone()[0]
            except Exception: count = len(dataset) if dataset else 0
            finally: conn.close()
            return count
        else:
            return len(dataset) if dataset else 0

    def _update_true_row_count(self, table, dataset):
        shown = table.rowCount()
        total_len = self._get_true_db_count(table, dataset)
        if shown < total_len:
            self.lbl_record_count.setText(f"Wyświetlam {shown:,} z {total_len:,} (POGLĄD LIMITOWANY)".replace(',', ' '))
        else:
            self.lbl_record_count.setText(f"Wyświetlam {shown:,} z {total_len:,}".replace(',', ' '))

    def on_tab_changed(self):
        self.search_input.blockSignals(True)
        self.search_input.clear()
        self.search_input.blockSignals(False)

        table, dataset, _ = self.get_active_table_and_dataset()
        if table is not None and dataset is not None:
            self._update_true_row_count(table, dataset)

    def get_active_table_and_dataset(self):
        m_idx = self.main_tabs.currentIndex()
        if m_idx == 0:
            s_idx = self.sub_tabs.currentIndex()
            if s_idx == 0: return self.table_multi, self.full_tree_data, "integrated_cache"
            elif s_idx == 1: return self.table_tj, self.full_tj_data, "tj_flat"
            elif s_idx == 2: return self.table_cr, self.full_cr_data, "cr_flat"
            elif s_idx == 3: return self.table_kto, self.full_kto_data, "kto_flat"
            elif s_idx == 4: return self.table_firmy, self.full_firmy_data, "firmy_flat"
            elif s_idx == 5: return self.table_mal, self.full_mal_data, "mal_flat"
            elif s_idx == 6: return self.table_seq, self.full_seq_data, "seq_flat"
            elif s_idx == 7: return self.table_raw, self.full_raw_bom, "bom_flat"
        elif m_idx == 1:
            z_idx = self.zest_subtabs.currentIndex()
            if z_idx == 0: return self.table_integrated, self.full_integrated_data, "integrated_cache"
            elif z_idx == 1: return self.table_filtered, self.filtered_data_export, None
            elif z_idx == 2: return self.table_matrix, self.matrix_data_export, None
            elif z_idx == 3: return self.table_master, self.full_master_items, "master_items_cache"
        elif m_idx == 2:
            p_idx = self.potrzeby_subtabs.currentIndex()
            if p_idx == 0: return self.table_potrzeby, self.full_potrzeby_data, "potrzeby_seq"
        elif m_idx == 3:
            return self.table_compare, self.full_compare_data, None
        return None, None, None

    def perform_deep_search(self):
        table, dataset, db_table = self.get_active_table_and_dataset()
        if table is None: return

        text = self.search_input.text().strip().lower()
        if text == "":
            self.clear_search()
            return

        self.lock_ui()
        self.lbl_info.setText("Przeszukiwanie bazy danych SQL...")
        QApplication.processEvents()

        try:
            results = []
            total_matches = 0
            
            if db_table:
                conn = sqlite3.connect(self.db_path)
                cursor = conn.cursor()
                
                if db_table == "potrzeby_seq":
                    cols = ["vin9", "seria", "model", "variant", "vin", "order_id", "p_date", "variants", "status"]
                    where_clause = " OR ".join([f"LOWER(CAST({c} AS TEXT)) LIKE ?" for c in cols])
                    base_query = f"SELECT * FROM (SELECT s.vin9, s.seria, s.model, s.variant, s.vin, s.order_id, s.p_date, s.variants, IFNULL(e.status, 'Brak Danych / W toku') as status FROM potrzeby_seq s LEFT JOIN potrzeby_exec e ON s.vin9 = e.vin9) WHERE {where_clause}"
                    params = [f"%{text}%"] * len(cols)
                elif db_table == "seq_flat":
                    where_clause = "LOWER(CAST(variant AS TEXT)) LIKE ?"
                    base_query = f"SELECT * FROM seq_flat WHERE {where_clause}"
                    params = [f"%{text}%"]
                elif db_table == "bom_flat":
                    cursor.execute(f"PRAGMA table_info({db_table})")
                    all_cols = [c[1] for c in cursor.fetchall()]
                    where_clause = " OR ".join([f"LOWER(CAST({c} AS TEXT)) LIKE ?" for c in all_cols])
                    base_query = f"SELECT parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik FROM {db_table} WHERE {where_clause}"
                    params = [f"%{text}%"] * len(all_cols)
                else:
                    cursor.execute(f"PRAGMA table_info({db_table})")
                    cols = [c[1] for c in cursor.fetchall()]
                    where_clause = " OR ".join([f"LOWER(CAST({c} AS TEXT)) LIKE ?" for c in cols])
                    base_query = f"SELECT * FROM {db_table} WHERE {where_clause}"
                    params = [f"%{text}%"] * len(cols)
                    
                count_query = f"SELECT COUNT(*) FROM ({base_query})"
                cursor.execute(count_query, params)
                total_matches = cursor.fetchone()[0]
                
                fetch_query = f"{base_query} LIMIT 10000"
                cursor.execute(fetch_query, params)
                
                if db_table == "seq_flat":
                    results = [r[0] for r in cursor.fetchall()]
                else:
                    results = cursor.fetchall()
                
                conn.close()
            else:
                if dataset:
                    for row in dataset:
                        if any(text in str(cell).lower() for cell in row):
                            results.append(row)
                total_matches = len(results)
                results = results[:10000]

            if db_table == "seq_flat":
                results = [[v] for v in results]

            self.display_data(table, results)
            
            if total_matches > 10000:
                self.lbl_record_count.setText(f"Znaleziono w bazie: {total_matches:,} wierszy (Wyświetlam 10 000)".replace(',', ' '))
            else:
                self.lbl_record_count.setText(f"Znaleziono w bazie: {total_matches:,} wierszy".replace(',', ' '))
                
        except Exception as e:
            QMessageBox.critical(self, "Błąd wyszukiwania", f"Wystąpił błąd podczas szukania w SQL:\n{str(e)}")
        finally:
            self.unlock_ui()
            self.lbl_info.setText("✓ Wyszukiwanie zakończone pomyślnie.")

    def clear_search(self):
        self.search_input.clear()
        table, dataset, db_table = self.get_active_table_and_dataset()
        if table is not None and dataset is not None:
            if db_table == "seq_flat":
                formatted_dataset = [[v] for v in dataset]
                self.display_data(table, formatted_dataset)
            else:
                self.display_data(table, dataset)
            self._update_true_row_count(table, dataset)

    def apply_filters(self):
        selected_wydzialy = self.combo_wydzial.checkedItems()   # [] = wszystkie
        selected_wydzialy_upper = {w.upper() for w in selected_wydzialy}
        wip = self.combo_wip.currentText()
        
        self.lock_ui()
        self.lbl_info.setText("Przeszukuję bazę...")
        QApplication.processEvents()

        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()

        try:
            cursor.execute("SELECT c30 FROM integrated_cache LIMIT 1")
        except sqlite3.OperationalError:
            self.unlock_ui()
            QMessageBox.warning(self, "Brak Danych", "Baza jest pusta. Kliknij 'Zbuduj Integrację'.")
            return

        # POPRAWKA BUG2: Budujemy wip_to_wydzial ze słownika CR
        wip_to_wydzial = defaultdict(set)
        for cr_row in self.full_cr_data:
            cr_w = str(cr_row[0]).strip().upper()
            cr_m = str(cr_row[4]).strip().upper()
            if cr_w and cr_m:
                wip_to_wydzial[cr_m].add(cr_w)

        def row_matches_filter(row):
            """Sprawdza czy wiersz potomny pasuje do aktywnych filtrów wydziału i WIP."""
            r_mag = str(row[16]).strip()
            r_wydzial = str(row[21]).strip()
            r_wip = str(row[26]).strip()
            r_mag_upper = r_mag.upper()

            if not selected_wydzialy_upper:  # Wszystkie zaznaczone lub brak wyboru
                match_wydzial = True
            else:
                if r_wydzial.upper() in selected_wydzialy_upper:
                    match_wydzial = True
                elif r_wydzial == "":
                    # Używamy kolumny przepływu (c9) jako dodatkowego źródła wydziału
                    r_flow = str(row[9]).strip().upper()
                    flow_parts = {f.strip() for f in r_flow.split('/')}
                    if selected_wydzialy_upper & wip_to_wydzial.get(r_mag_upper, set()):
                        match_wydzial = True
                    elif selected_wydzialy_upper & flow_parts:
                        match_wydzial = True
                    else:
                        match_wydzial = False
                else:
                    match_wydzial = False

            effective_wip_upper = (r_wip if r_wip else r_mag).upper()
            match_wip = (wip == "Wszystkie" or wip == "") or (effective_wip_upper == wip.upper())
            return match_wydzial and match_wip

        # Wczytujemy wszystkie wiersze jednorazowo
        cursor.execute("SELECT * FROM integrated_cache")
        all_rows_raw = cursor.fetchall()
        conn.close()

        # POPRAWKA BUG2: Warianty poziomu 1 przepuszczamy TYLKO gdy mają pasujące potomstwo
        # Najpierw zbieramy które warianty mają co najmniej jedno pasujące dziecko
        variants_with_match = set()
        for row in all_rows_raw:
            if str(row[0]).strip() != '1' and row_matches_filter(row):
                variants_with_match.add(str(row[1]).strip())

        # Budujemy finalny wynik zachowując oryginalną kolejność
        filtered = []
        current_variant_included = False
        for row in all_rows_raw:
            if str(row[0]).strip() == '1':
                v = str(row[1]).strip()
                current_variant_included = v in variants_with_match
                if current_variant_included:
                    filtered.append(row)
            else:
                if current_variant_included and row_matches_filter(row):
                    filtered.append(row)

        if len(filtered) > 300000:
            self.unlock_ui()
            QMessageBox.warning(self, "Zbyt Ogólny Filtr", "Wynik filtra przekroczył 300 000 wierszy! Operacja przerwana.")
            return

        self.filtered_data_export = filtered
        self.table_totals[self.table_filtered] = len(filtered)
        self.display_data(self.table_filtered, filtered[:10000])
        self.unlock_ui()
        opis = f" [{', '.join(selected_wydzialy)}]" if selected_wydzialy else " [Wszystkie]"
        self.lbl_info.setText(f"✓ Wygenerowano raport{opis}. Znaleziono: {len(filtered):,} wierszy.".replace(',', ' '))

    def apply_sum_filter(self):
        selected_wydzialy = self.combo_wydzial.checkedItems()   # [] = wszystkie
        selected_wydzialy_upper = {w.upper() for w in selected_wydzialy}
        wip = self.combo_wip.currentText()
        
        self.lock_ui()
        self.lbl_info.setText("Sumuję dane...")
        QApplication.processEvents()

        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()

        try:
            cursor.execute("SELECT c30 FROM integrated_cache LIMIT 1")
        except sqlite3.OperationalError:
            self.unlock_ui()
            QMessageBox.warning(self, "Brak Danych", "Baza jest pusta. Kliknij 'Zbuduj Integrację'.")
            return

        # POPRAWKA BUG2: Budujemy wip_to_wydzial ze słownika CR
        wip_to_wydzial = defaultdict(set)
        for cr_row in self.full_cr_data:
            cr_w = str(cr_row[0]).strip().upper()
            cr_m = str(cr_row[4]).strip().upper()
            if cr_w and cr_m:
                wip_to_wydzial[cr_m].add(cr_w)

        mags_per_poz = defaultdict(set)
        aggregated = {}
        
        cursor.execute("SELECT * FROM integrated_cache")
        for row in cursor:
            if str(row[0]).strip() == '1' or str(row[5]).strip() == 'INFORMACJA':
                continue

            r_mag = str(row[16]).strip()
            r_wydzial = str(row[21]).strip()
            r_wip = str(row[26]).strip()
            r_mag_upper = r_mag.upper()

            if not selected_wydzialy_upper: match_wydzial = True
            else:
                if r_wydzial.upper() in selected_wydzialy_upper: match_wydzial = True
                elif r_wydzial == "":
                    # Używamy kolumny przepływu (c9) jako dodatkowego źródła wydziału
                    r_flow = str(row[9]).strip().upper()
                    flow_parts = {f.strip() for f in r_flow.split('/')}
                    if selected_wydzialy_upper & wip_to_wydzial.get(r_mag_upper, set()): match_wydzial = True
                    elif selected_wydzialy_upper & flow_parts: match_wydzial = True
                    else: match_wydzial = False
                else: match_wydzial = False
            
            effective_wip_upper = (r_wip if r_wip else r_mag).upper()
            match_wip = (wip == "Wszystkie" or wip == "") or (effective_wip_upper == wip.upper())
            
            if match_wydzial and match_wip: 
                poz = str(row[5]).strip()
                if not poz: continue

                n1 = 0.0; n2 = 0.0
                try: n1 = float(str(row[10]).replace(',', '.')) if str(row[10]).strip() else 0.0
                except: pass
                try: n2 = float(str(row[11]).replace(',', '.')) if str(row[11]).strip() else 0.0
                except: pass

                mag = str(row[16]).strip()
                if mag: mags_per_poz[poz].add(mag)

                if poz not in aggregated:
                    agg_row = list(row)
                    agg_row[0] = "SUMA"  
                    agg_row[1] = ""; agg_row[2] = ""; agg_row[3] = ""      
                    agg_row[6] = ""; agg_row[14] = ""; agg_row[18] = ""     
                    agg_row[10] = n1; agg_row[11] = n2
                    aggregated[poz] = agg_row
                else:
                    aggregated[poz][10] += n1
                    aggregated[poz][11] += n2

        conn.close()

        final_aggregated = []
        for poz in sorted(aggregated.keys()):
            agg_row = aggregated[poz]
            n1 = agg_row[10]
            n2 = agg_row[11]
            agg_row[10] = str(int(n1)) if n1.is_integer() else str(round(n1, 3))
            agg_row[11] = str(int(n2)) if n2.is_integer() else str(round(n2, 3))
            
            if n1 == 0: agg_row[10] = ""
            if n2 == 0: agg_row[11] = ""
                
            sorted_mags = sorted(list(mags_per_poz[poz]))
            agg_row[16] = "*".join(sorted_mags)
            final_aggregated.append(agg_row)

        self.filtered_data_export = final_aggregated
        self.table_totals[self.table_filtered] = len(final_aggregated)
        self.display_data(self.table_filtered, final_aggregated[:10000])
        self.unlock_ui()
        opis = f" [{', '.join(selected_wydzialy)}]" if selected_wydzialy else " [Wszystkie]"
        self.lbl_info.setText(f"✓ Wygenerowano SUMĘ{opis}. Zsumowanych pozycji: {len(final_aggregated):,}.".replace(',', ' '))

    def apply_matrix_filter(self):
        try:
            selected_wydzialy = self.combo_wydzial_mx.checkedItems()   # [] = wszystkie
            selected_wydzialy_upper = {w.upper() for w in selected_wydzialy}
            wip = self.combo_wip_mx.currentText()
            if not self.full_potrzeby_data:
                QMessageBox.warning(self, "Brak", "Wczytaj najpierw Sekwencję Maszyn.")
                return

            self.lock_ui()
            self.lbl_info.setText("Buduję Macierz ze strumieniowania danych z dysku...")
            QApplication.processEvents()

            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()

            try:
                cursor.execute("SELECT c30 FROM integrated_cache LIMIT 1")
            except sqlite3.OperationalError:
                self.unlock_ui()
                QMessageBox.warning(self, "Odświeżenie", "Baza jest nieaktualna. Kliknij 'Zbuduj Integrację'.")
                return

            # Budujemy wip_to_wydzial ze słownika CR
            wip_to_wydzial = defaultdict(set)
            for cr_row in self.full_cr_data:
                cr_w = str(cr_row[0]).strip().upper()
                cr_m = str(cr_row[4]).strip().upper()
                if cr_w and cr_m:
                    wip_to_wydzial[cr_m].add(cr_w)

            machine_list = []
            wariant_to_machines = defaultdict(list)
            for r_p in self.full_potrzeby_data:
                vin9 = str(r_p[0]).strip()
                project = str(r_p[5]).strip()
                p_date = str(r_p[6]).strip()
                
                machine_list.append((vin9, project, p_date))
                
                b_var = str(r_p[3]).strip().replace("'", "").replace('"', '').lstrip('0')
                if b_var:
                    wariant_to_machines[b_var].append(vin9)
                
                v_str = str(r_p[7]).replace("'", "").replace('"', '')
                for v in v_str.split(','):
                    v_clean = v.strip().lstrip('0')
                    if v_clean: 
                        wariant_to_machines[v_clean].append(vin9)

            if not machine_list:
                self.unlock_ui()
                QMessageBox.warning(self, "Brak maszyn", "Brak maszyn w sekwencji.")
                return

            # all_wydzialy=True gdy nic nie wybrano lub wybrano "Wszystkie"
            all_wydzialy = not selected_wydzialy_upper
            # Pokazuj rozbicie na wydziały w komórkach gdy: wszystkie lub wiele wydziałów
            show_wydzial_breakdown = all_wydzialy or len(selected_wydzialy_upper) > 1
            all_cr_wydzialy = {str(cr[0]).strip().upper() for cr in self.full_cr_data}

            matrix = {}
            cursor.execute("SELECT * FROM integrated_cache")
            
            for row in cursor:
                if str(row[0]).strip() == '1' or str(row[5]).strip() == 'INFORMACJA': 
                    continue

                r_mag = str(row[16]).strip()
                r_wydzial = str(row[21]).strip()
                r_wip = str(row[26]).strip()
                r_mag_upper = r_mag.upper()
                row_wydzial_label = ""

                if all_wydzialy:
                    match_wydzial = True
                    # Ustalamy etykietę wydziału dla komórki
                    if r_wydzial:
                        row_wydzial_label = r_wydzial.upper()
                    else:
                        r_flow = str(row[9]).strip().upper()
                        flow_parts = [f.strip() for f in r_flow.split('/') if f.strip()]
                        found_w = next((w for w in flow_parts if w in all_cr_wydzialy), "")
                        if not found_w:
                            found_w = next(iter(wip_to_wydzial.get(r_mag_upper, set())), "")
                        row_wydzial_label = found_w
                else:
                    if r_wydzial.upper() in selected_wydzialy_upper:
                        match_wydzial = True
                        row_wydzial_label = r_wydzial.upper()
                    elif r_wydzial == "":
                        r_flow = str(row[9]).strip().upper()
                        flow_parts = {f.strip() for f in r_flow.split('/')}
                        matched_w = selected_wydzialy_upper & wip_to_wydzial.get(r_mag_upper, set())
                        if not matched_w:
                            matched_w = selected_wydzialy_upper & flow_parts
                        if matched_w:
                            match_wydzial = True
                            row_wydzial_label = next(iter(matched_w))
                        else:
                            match_wydzial = False
                    else:
                        match_wydzial = False

                effective_wip_upper = (r_wip if r_wip else r_mag).upper()
                match_wip = (wip == "Wszystkie" or wip == "") or (effective_wip_upper == wip.upper())

                if match_wydzial and match_wip:
                    poz = str(row[5]).strip()
                    if not poz: continue
                    
                    wariant = str(row[1]).strip().lstrip('0')
                    try: acc_qty = float(str(row[30]))
                    except: acc_qty = 0.0

                    if poz not in matrix:
                        matrix[poz] = {
                            'info': [str(row[4]), poz, str(row[7]), str(row[9]), str(row[16]), str(row[21]), str(row[29])],
                            'machines': defaultdict(float),
                            'machines_wydzial': defaultdict(lambda: defaultdict(float))
                        }
                    
                    for vin9 in wariant_to_machines.get(wariant, []):
                        matrix[poz]['machines'][vin9] += acc_qty
                        if show_wydzial_breakdown and row_wydzial_label:
                            matrix[poz]['machines_wydzial'][vin9][row_wydzial_label] += acc_qty

            conn.close()

            table_data = []
            lp = 1
            for poz in sorted(matrix.keys()):
                row_dict = matrix[poz]
                total_sum = sum(row_dict['machines'].values())
                if total_sum > 0:
                    row_list = [lp] + row_dict['info'].copy()
                    for m in machine_list:
                        vin9 = m[0]
                        val = row_dict['machines'].get(vin9, 0.0)
                        if val > 0:
                            val_num = int(val) if val == int(val) else round(val, 3)
                            if show_wydzial_breakdown:
                                # Tryb z rozbiciem: komórka = "P50-12 | P31-5"
                                w_dict = row_dict['machines_wydzial'].get(vin9, {})
                                if w_dict:
                                    parts = []
                                    for w_lbl in sorted(w_dict.keys()):
                                        q = w_dict[w_lbl]
                                        q_fmt = int(q) if q == int(q) else round(q, 3)
                                        parts.append(f"{w_lbl}-{q_fmt}")
                                    cell = " | ".join(parts)
                                else:
                                    cell = str(val_num)
                            else:
                                cell = val_num
                            row_list.append(cell)
                        else:
                            row_list.append("")
                    table_data.append(row_list)
                    lp += 1

            headers = ["Lp.", "Poz. Sur.", "Nr Pozycji", "Opis", "Przepływ", "Mag", "Główne CR", "Dostawca"]
            for m in machine_list:
                headers.append(f"{m[0]}\n{m[1]}\n{m[2]}")

            self.table_matrix.setColumnCount(len(headers))
            self.table_matrix.setHorizontalHeaderLabels(headers)
            self.matrix_headers_export = headers
            self.matrix_data_export = table_data
            self.table_totals[self.table_matrix] = len(table_data)
            
            self.display_data(self.table_matrix, table_data[:5000])
            self.unlock_ui()
            opis = f" [{', '.join(selected_wydzialy)}]" if selected_wydzialy else " [Wszystkie]"
            self.lbl_info.setText(f"✓ Macierz wygenerowana{opis}. Pozycji: {len(table_data):,}.".replace(',', ' '))
        
        except Exception as e:
            self.unlock_ui()
            QMessageBox.critical(self, "Błąd", f"Wystąpił błąd:\n{str(e)}")

    # ==============================================================
    # PORÓWNANIE ZESTAWIEŃ
    # ==============================================================
    def choose_compare_file(self, slot):
        """Wskazanie pliku Zestawienia 1 lub Zestawienia 2 (ten sam format co przycisk '1. BOM')."""
        title = f"Wybierz plik Zestawienia {slot}"
        f, _ = QFileDialog.getOpenFileName(self, title, self.get_config().get("last_dir", ""), "Wszystkie pliki (*)")
        if not f:
            return
        if slot == 1:
            self.txt_cmp_z1_path.setText(f)
            self.save_config("compare_z1_path", f)
        else:
            self.txt_cmp_z2_path.setText(f)
            self.save_config("compare_z2_path", f)
        self.save_config("last_dir", os.path.dirname(f))
        self._update_compare_dates_preview()

    def _update_compare_dates_preview(self):
        p1 = self.txt_cmp_z1_path.text().strip()
        p2 = self.txt_cmp_z2_path.text().strip()
        d1 = BaanWorker.extract_file_date(p1) if p1 and os.path.exists(p1) else "—"
        d2 = BaanWorker.extract_file_date(p2) if p2 and os.path.exists(p2) else "—"
        self.lbl_cmp_dates.setText(f"📅 Data Zestawienia 1: {d1}     |     📅 Data Zestawienia 2: {d2}")

    def run_compare(self):
        p1 = self.txt_cmp_z1_path.text().strip()
        p2 = self.txt_cmp_z2_path.text().strip()
        if not p1 or not os.path.exists(p1) or not p2 or not os.path.exists(p2):
            QMessageBox.warning(self, "Brak plików", "Wskaż poprawne pliki obu Zestawień (Zestawienie 1 i Zestawienie 2) przed porównaniem.")
            return
        if p1 == p2:
            reply = QMessageBox.question(self, "Ten sam plik", "Zestawienie 1 i Zestawienie 2 wskazują na ten sam plik. Kontynuować mimo to?",
                                          QMessageBox.Yes | QMessageBox.No)
            if reply != QMessageBox.Yes:
                return

        self.lock_ui()
        self.lbl_info.setText("Uruchamiam porównanie zestawień...")
        self.worker = CompareWorker(p1, p2, self.db_path, detect_changes=self.chk_cmp_detect_changes.isChecked())
        self.worker.progress.connect(self.update_status)
        self.worker.finished.connect(self.on_compare_finished)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_compare_finished(self, added, removed, changed, date1, date2):
        self.full_compare_data = self.worker.result_data
        self.table_totals[self.table_compare] = len(self.full_compare_data)
        self.lbl_cmp_dates.setText(f"📅 Data Zestawienia 1: {date1}     |     📅 Data Zestawienia 2: {date2}")

        self.display_data(self.table_compare, self.full_compare_data[:10000])
        self._update_true_row_count(self.table_compare, self.full_compare_data)
        self.unlock_ui()

        msg = f"✓ Porównanie zakończone. Dodano: {added:,}, Usunięto: {removed:,}".replace(',', ' ')
        if self.chk_cmp_detect_changes.isChecked():
            msg += f", Zmieniono: {changed:,}".replace(',', ' ')
        self.lbl_info.setText(msg)

        if not self.full_compare_data:
            QMessageBox.information(self, "Brak różnic", "Nie znaleziono żadnych różnic pomiędzy wskazanymi Zestawieniami.")

    def get_active_tab_name(self):
        """Zwraca bezpieczną nazwę aktywnej zakładki do użycia w nazwie pliku eksportu."""
        table, _, _ = self.get_active_table_and_dataset()
        if table is None:
            return "Eksport"
        tab_names = {
            id(self.table_multi):       "Struktura_BOM",
            id(self.table_tj):          "Technologia",
            id(self.table_cr):          "Slownik_CR",
            id(self.table_kto):         "KTO",
            id(self.table_firmy):       "Firmy",
            id(self.table_mal):         "Slownik_Malowania",
            id(self.table_seq):         "Sekwencje",
            id(self.table_raw):         "BOM_Surowy",
            id(self.table_integrated):  "Zestawienie_Pelne",
            id(self.table_filtered):    "Raport_Filtrowany",
            id(self.table_matrix):      "Macierz_Maszyn",
            id(self.table_master):      "Baza_Pozycji",
            id(self.table_potrzeby):    "Potrzeby",
            id(self.table_compare):     "Porownanie_Zestawien",
        }
        return tab_names.get(id(table), "Eksport")

    def get_full_data_for_export(self, table, dataset, db_table):
        """
        Zwraca PEŁNY zestaw danych z bazy (bez limitu wyświetlania) oraz nagłówki kolumn.
        Zwraca: (data, headers, is_matrix)
        """
        # Nagłówki z nagłówka tabeli widżetu
        headers = []
        for col in range(table.columnCount()):
            hdr = table.horizontalHeaderItem(col)
            headers.append(hdr.text() if hdr else f"Kol_{col}")

        # Macierz: dane już pełne w matrix_data_export (widget wyświetla tylko 5000)
        if table == self.table_matrix:
            return self.matrix_data_export, self.matrix_headers_export, True

        # Filtry/Raporty: dane pełne w filtered_data_export (widget wyświetla tylko 10000)
        if table == self.table_filtered:
            return self.filtered_data_export, headers, False

        # Bez bazy (in-memory only) — zwracamy dataset z pamięci
        if db_table is None:
            return list(dataset) if dataset else [], headers, False

        # Pobieramy pełne dane z bazy SQLite
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        try:
            if db_table == "potrzeby_seq":
                cursor.execute(
                    "SELECT s.vin9, s.seria, s.model, s.variant, s.vin, s.order_id, "
                    "s.p_date, s.variants, IFNULL(e.status, 'Brak Danych / W toku') "
                    "FROM potrzeby_seq s LEFT JOIN potrzeby_exec e ON s.vin9 = e.vin9"
                )
                data = cursor.fetchall()
            elif db_table == "bom_flat":
                cursor.execute(
                    "SELECT parent, lin, child, opis, tp, defek, dwazn, ilosc, jm, brk, mag, opr, lvl_plik "
                    "FROM bom_flat"
                )
                data = cursor.fetchall()
            elif db_table == "seq_flat":
                cursor.execute("SELECT variant FROM seq_flat")
                data = [[r[0]] for r in cursor.fetchall()]
            elif db_table == "integrated_cache" and table == self.table_multi:
                # Zakładka Struktura BOM: wybieramy kolumny przez bom_view_col_map
                cursor.execute("SELECT * FROM integrated_cache")
                col_map = self.bom_view_col_map
                data = []
                for row in cursor.fetchall():
                    data.append(tuple(row[i] if i < len(row) else "" for i in col_map))
            else:
                cursor.execute(f"SELECT * FROM {db_table}")
                data = cursor.fetchall()
            return data, headers, False
        except Exception:
            return list(dataset) if dataset else [], headers, False
        finally:
            conn.close()

    def export_data(self, use_visible_only=False):
        """
        Eksportuje dane z aktywnej zakładki.
        use_visible_only=False → pełny eksport ze wszystkich rekordów w bazie
        use_visible_only=True  → eksport tylko widocznych (wyszukanych/przefiltrowanych) wierszy
        Nazwa pliku zawiera nazwę arkusza.
        """
        table, dataset, db_table = self.get_active_table_and_dataset()
        if table is None:
            return

        tab_name = self.get_active_tab_name()

        if use_visible_only:
            # Wyszukane/widoczne wiersze — czytamy z widżetu QTableWidget
            if table == self.table_matrix:
                # Macierz: nagłówki wielowierszowe z matrix_headers_export,
                # ale dane odczytujemy z widżetu (mogą być przefiltrowane przez wyszukiwanie)
                export_headers = self.matrix_headers_export
                data = []
                for row in range(table.rowCount()):
                    row_data = []
                    for col in range(table.columnCount()):
                        item = table.item(row, col)
                        row_data.append(item.text() if item else "")
                    data.append(row_data)
                is_matrix = True
            else:
                headers = []
                for col in range(table.columnCount()):
                    hdr = table.horizontalHeaderItem(col)
                    headers.append(hdr.text() if hdr else f"Kol_{col}")
                data = []
                for row in range(table.rowCount()):
                    row_data = []
                    for col in range(table.columnCount()):
                        item = table.item(row, col)
                        row_data.append(item.text() if item else "")
                    data.append(row_data)
                export_headers = headers
                is_matrix = False
            default_name = f"{tab_name}_wyszukane.xlsx"
        else:
            # Pełny eksport z bazy / pełnego datasetu
            data, export_headers, is_matrix = self.get_full_data_for_export(table, dataset, db_table)
            default_name = f"{tab_name}.xlsx"

        last_dir = self.get_config().get("last_dir", "")
        default_path = os.path.join(last_dir, default_name)
        path, selected_filter = QFileDialog.getSaveFileName(
            self, "Zapisz Plik", default_path,
            "Excel (*.xlsx);;CSV (*.csv)"
        )
        if not path:
            return

        self.lbl_info.setText("Eksportowanie danych...")
        QApplication.processEvents()

        try:
            if not data:
                QMessageBox.warning(self, "Puste dane", "Brak danych do wyeksportowania.")
                return

            if is_matrix:
                if path.endswith('.csv'):
                    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
                        writer = csv.writer(f, delimiter=';')
                        h1, h2, h3 = [], [], []
                        for h in export_headers:
                            parts = h.split('\n')
                            h1.append(parts[0])
                            h2.append(parts[1] if len(parts) > 1 else "")
                            h3.append(parts[2] if len(parts) > 2 else "")
                        writer.writerow(h1)
                        writer.writerow(h2)
                        writer.writerow(h3)
                        for row in data:
                            writer.writerow(row)
                else:
                    h1, h2, h3 = [], [], []
                    for h in export_headers:
                        parts = h.split('\n')
                        h1.append(parts[0])
                        h2.append(parts[1] if len(parts) > 1 else "")
                        h3.append(parts[2] if len(parts) > 2 else "")
                    df_matrix = pd.DataFrame([h1, h2, h3] + data)
                    df_matrix.to_excel(path, index=False, header=False, engine='openpyxl')
            else:
                df = pd.DataFrame(data, columns=export_headers)
                if path.endswith('.csv'):
                    df.to_csv(path, index=False, sep=';', encoding='utf-8-sig')
                else:
                    df.to_excel(path, index=False, engine='openpyxl')

            QMessageBox.information(self, "Sukces", f"Pomyślnie wyeksportowano {len(data)} wierszy.")
            self.lbl_info.setText(f"✓ Zapisano plik: {os.path.basename(path)}")
            self.save_config("last_dir", os.path.dirname(path))

        except PermissionError:
            QMessageBox.critical(self, "Błąd", f"Plik jest otwarty w innym programie:\n{path}\nZamknij go i spróbuj ponownie.")
        except Exception as e:
            QMessageBox.critical(self, "Błąd eksportu", str(e))

if __name__ == "__main__":
    try:
        app = QApplication(sys.argv)
        app.setStyle("Fusion")
        window = BaanExplorerV6_89()
        window.show()
        sys.exit(app.exec())
    except Exception: 
        traceback.print_exc()
        input("Błąd krytyczny...")