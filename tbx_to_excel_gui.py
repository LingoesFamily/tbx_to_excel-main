#!/usr/bin/env python3
"""
TBX to Excel Converter - GUI Version
双向转换器：支持TBX↔Excel互转
优化兼容性：输出TBX符合标准，可供Goldpan Editor等工具正常打开
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import xml.etree.ElementTree as ET
import pandas as pd
from pathlib import Path
from typing import List, Dict, Any, Optional
from collections import defaultdict
import sys
import re

class TBXConverter:
    def __init__(self, tbx_file_path: str):
        self.tbx_file_path = Path(tbx_file_path)
        self.namespace = {}
        self.terms_data = []
        self.entries_data = {}
        self.available_fields = set()
        self.selected_fields = []
        self.field_mappings = {}
        self.languages_detected = set()

    def _scan_available_fields(self) -> None:
        try:
            tree = ET.parse(self.tbx_file_path)
            root = tree.getroot()
            self._register_namespaces(root)

            default_ns = self.namespace.get('default', '')

            term_entries = root.findall('.//termEntry')
            if not term_entries and default_ns:
                term_entries = root.findall(f'.//{default_ns}termEntry')

            if not term_entries:
                for elem in root.iter():
                    if 'termentry' in elem.tag.lower():
                        term_entries.append(elem)

            for entry in term_entries[:3]:
                lang_groups = []
                lang_groups.extend(entry.findall('.//langSet'))
                lang_groups.extend(entry.findall('.//langGrp'))

                for lang_grp in lang_groups:
                    term_groups = []
                    term_groups.extend(lang_grp.findall('.//tig'))
                    term_groups.extend(lang_grp.findall('.//termGrp'))

                    for term_grp in term_groups:
                        for elem in term_grp.iter():
                            tag_name = elem.tag.lower()

                            if tag_name == 'term':
                                self.available_fields.add('term')
                            elif 'note' in tag_name:
                                note_type = elem.get('type', 'note')
                                self.available_fields.add(f"termNote_{note_type}")
                            elif 'descrip' in tag_name:
                                descrip_type = elem.get('type', 'description')
                                self.available_fields.add(f"descrip_{descrip_type}")
                            elif tag_name in ['definition', 'context', 'example', 'note']:
                                self.available_fields.add(tag_name)

                for elem in entry.iter():
                    if 'descrip' in elem.tag.lower():
                        descrip_type = elem.get('type', 'description')
                        self.available_fields.add(f"entry_descrip_{descrip_type}")

            self.available_fields.update(['entry_id', 'language', 'term'])

        except Exception as e:
            self.available_fields.update([
                'entry_id', 'language', 'term', 'termNote_status',
                'termNote_forbidden', 'termNote_preferred'
            ])

    def _register_namespaces(self, root: ET.Element) -> None:
        for attrib_name, uri in root.attrib.items():
            if attrib_name.startswith('xmlns'):
                if attrib_name.startswith('xmlns:'):
                    prefix = attrib_name[6:]
                else:
                    prefix = 'default'
                self.namespace[prefix] = f"{{{uri}}}"

        if 'default' not in self.namespace:
            common_default = 'http://www.lisa.org/TBX-Specification.33.0.html'
            self.namespace['default'] = f"{{{common_default}}}"

        for prefix, uri_full in self.namespace.items():
            if prefix != 'default':
                ET.register_namespace(prefix, uri_full.strip('{}'))
            else:
                ET.register_namespace('', uri_full.strip('{}'))

    def _extract_term_info(self, lang_grp: ET.Element) -> Dict[str, Any]:
        term_info = {}
        lang_code = (lang_grp.get('xml:lang') or
                    lang_grp.get('lang') or
                    lang_grp.get('{http://www.w3.org/XML/1998/namespace}lang', ''))
        term_info['language'] = lang_code
        self.languages_detected.add(lang_code)

        term_groups = []
        term_groups.extend(lang_grp.findall('.//tig'))
        term_groups.extend(lang_grp.findall('tig'))
        term_groups.extend(lang_grp.findall('.//termGrp'))
        term_groups.extend(lang_grp.findall('termGrp'))

        default_ns = self.namespace.get('default', '')
        if default_ns:
            term_groups.extend(lang_grp.findall(f'.//{default_ns}tig'))
            term_groups.extend(lang_grp.findall(f'.//{default_ns}termGrp'))

        term_groups = list({id(tg): tg for tg in term_groups}.values())

        terms = []
        seen_terms = set()

        for term_grp in term_groups:
            term_data = {field: '' for field in self.selected_fields if field != 'entry_id'}
            term_data['language'] = lang_code

            term_elem = term_grp.find('.//term')
            if term_elem is None:
                term_elem = term_grp.find('term')
            if term_elem is None and default_ns:
                term_elem = term_grp.find(f'.//{default_ns}term')
            if term_elem is None:
                for child in term_grp.iter():
                    if 'term' in child.tag.lower():
                        term_elem = child
                        break

            if term_elem is not None:
                term_text = (term_elem.text or '').strip()
                if not term_text or term_text in seen_terms:
                    continue
                seen_terms.add(term_text)

                if 'term' in self.selected_fields:
                    term_data['term'] = term_text

                for elem in term_grp.iter():
                    tag_name = elem.tag.lower()
                    elem_text = (elem.text or '').strip()
                    if not elem_text:
                        continue

                    if 'note' in tag_name:
                        note_type = elem.get('type', 'note')
                        field_name = f"termNote_{note_type}"
                        if field_name in self.selected_fields:
                            term_data[field_name] = elem_text

                    elif 'descrip' in tag_name:
                        descrip_type = elem.get('type', 'description')
                        field_name = f"descrip_{descrip_type}"
                        if field_name in self.selected_fields:
                            term_data[field_name] = elem_text

                    elif tag_name in self.selected_fields:
                        term_data[tag_name] = elem_text

                terms.append(term_data)

        term_info['terms'] = terms
        return term_info

    def parse_tbx(self, auto_select: bool = True) -> None:
        try:
            tree = ET.parse(self.tbx_file_path)
            root = tree.getroot()
            self._register_namespaces(root)

            default_ns = self.namespace.get('default', '')
            term_entries = root.findall('.//termEntry')
            if not term_entries and default_ns:
                term_entries = root.findall(f'.//{default_ns}termEntry')
            if not term_entries:
                for elem in root.iter():
                    if 'termentry' in elem.tag.lower():
                        term_entries.append(elem)

            if auto_select:
                self._scan_available_fields()
                self.selected_fields = sorted(list(self.available_fields))
                self.field_mappings = {field: field for field in self.selected_fields}

            for i, entry in enumerate(term_entries, start=1):
                entry_id = entry.get('id', f'entry_{i}')
                entry_data = {
                    'entry_id': entry_id,
                    'languages': {}
                }

                for elem in entry.iter():
                    if 'descrip' in elem.tag.lower():
                        descrip_type = elem.get('type', 'description')
                        field_name = f"entry_descrip_{descrip_type}"
                        if field_name in self.selected_fields and elem.text and elem.text.strip():
                            entry_data[field_name] = elem.text.strip()
                    elif 'subject' in elem.tag.lower():
                        if 'entry_subject' in self.selected_fields and elem.text and elem.text.strip():
                            entry_data['entry_subject'] = elem.text.strip()

                lang_groups = []
                lang_groups.extend(entry.findall('.//langSet'))
                lang_groups.extend(entry.findall('langSet'))
                if not lang_groups:
                    lang_groups.extend(entry.findall('.//langGrp'))
                    lang_groups.extend(entry.findall('langGrp'))
                if not lang_groups and default_ns:
                    lang_groups.extend(entry.findall(f'.//{default_ns}langSet'))
                    lang_groups.extend(entry.findall(f'.//{default_ns}langGrp'))
                if not lang_groups:
                    for elem in entry.iter():
                        if 'lang' in elem.tag.lower() and ('grp' in elem.tag.lower() or 'set' in elem.tag.lower()):
                            lang_groups.append(elem)

                for lang_grp in lang_groups:
                    lang_info = self._extract_term_info(lang_grp)
                    lang_code = lang_info['language']
                    if lang_code and lang_info['terms']:
                        entry_data['languages'][lang_code] = lang_info['terms']

                self.entries_data[entry_id] = entry_data

            self._flatten_entries_to_rows()

        except Exception as e:
            raise

    def _flatten_entries_to_rows(self) -> None:
        self.terms_data = []
        for entry_id, entry_data in self.entries_data.items():
            row = {}
            if 'entry_id' in self.selected_fields:
                row['entry_id'] = entry_id

            for field in self.selected_fields:
                if field.startswith('entry_') and field != 'entry_id':
                    row[field] = entry_data.get(field, '')

            languages = entry_data['languages']
            if not languages:
                self.terms_data.append(row)
                continue

            for lang_code, terms in languages.items():
                for term_idx, term_data in enumerate(terms):
                    for field in self.selected_fields:
                        if field.startswith('entry_') or field == 'entry_id':
                            continue
                        if term_idx == 0:
                            col_name = f"{lang_code}_{field}"
                        else:
                            col_name = f"{lang_code}_{field}_{term_idx + 1}"
                        value = term_data.get(field, '')
                        row[col_name] = value

            self.terms_data.append(row)

    def to_excel(self, output_path: Optional[str] = None) -> str:
        if not self.terms_data:
            return ""

        df = pd.DataFrame(self.terms_data)

        if self.field_mappings:
            rename_dict = {}
            known_languages = self.languages_detected

            for current_col in df.columns:
                new_name = None
                if current_col.startswith('entry_') or current_col == 'entry_id':
                    new_name = self.field_mappings.get(current_col, current_col)
                elif '_' in current_col:
                    parts = current_col.split('_')
                    candidate_lang = parts[0]
                    if candidate_lang in known_languages:
                        term_number = ""
                        if len(parts) >= 3 and parts[-1].isdigit():
                            term_number = f"_{parts[-1]}"
                            base_field = '_'.join(parts[1:-1])
                        else:
                            base_field = '_'.join(parts[1:])
                        if base_field in self.field_mappings:
                            new_name = f"{candidate_lang}_{self.field_mappings[base_field]}{term_number}"
                        else:
                            new_name = current_col
                    else:
                        new_name = self.field_mappings.get(current_col, current_col)
                else:
                    new_name = self.field_mappings.get(current_col, current_col)

                rename_dict[current_col] = new_name

            df = df.rename(columns=rename_dict)

        if not output_path:
            output_path = self.tbx_file_path.with_suffix('.xlsx')
        else:
            output_path = Path(output_path)

        output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            with pd.ExcelWriter(str(output_path), engine='xlsxwriter') as writer:
                df.to_excel(writer, sheet_name='Terminology', index=False)
                workbook = writer.book
                worksheet = writer.sheets['Terminology']
                for i, column in enumerate(df.columns):
                    max_length = len(str(column))
                    for value in df[column].astype(str):
                        max_length = max(max_length, len(value))
                    adjusted_width = min(max_length + 2, 50)
                    worksheet.set_column(i, i, adjusted_width)

            if output_path.exists():
                return str(output_path)
            return ""

        except Exception:
            try:
                with pd.ExcelWriter(str(output_path), engine='openpyxl') as writer:
                    df.to_excel(writer, sheet_name='Terminology', index=False)
                if output_path.exists():
                    return str(output_path)
                return ""
            except Exception:
                return ""

    def get_summary(self) -> Dict[str, Any]:
        if not self.terms_data:
            return {}
        df = pd.DataFrame(self.terms_data)
        languages = set()
        for col in df.columns:
            if '_' in col and not col.startswith('entry_'):
                lang = col.split('_')[0]
                languages.add(lang)
        return {
            'total_entries': len(df),
            'columns': list(df.columns),
            'languages_detected': sorted(languages),
        }


class ExcelToTBXConverter:
    """Convert Excel files to TBX format"""

    def __init__(self, excel_file_path: str):
        self.excel_file_path = Path(excel_file_path)
        self.df = None
        self.languages = []
        self.fields = []
        self.column_info = {}
        self.entry_fields = []

    def parse_excel(self) -> bool:
        try:
            self.df = pd.read_excel(self.excel_file_path)
            self._detect_languages_and_fields()
            return True
        except Exception:
            return False

    def _detect_languages_and_fields(self):
        if self.df is None:
            return
        languages_set = set()
        fields_set = set()
        entry_fields_list = []
        self.column_info = {}

        for col in self.df.columns:
            col_str = str(col).strip()
            if col_str.startswith('entry_'):
                entry_fields_list.append(col_str)
                self.column_info[col_str] = (None, None, col_str, True)
                fields_set.add(col_str)
                continue

            if '_' not in col_str:
                continue

            parts = col_str.split('_')
            candidate_lang = parts[0]
            if not (candidate_lang.isalpha() and 2 <= len(candidate_lang) <= 5):
                self.column_info[col_str] = (None, None, col_str, False)
                continue

            term_index = 0
            if len(parts) >= 3 and parts[-1].isdigit():
                try:
                    term_index = int(parts[-1]) - 1
                    field_parts = parts[1:-1]
                except ValueError:
                    field_parts = parts[1:]
                    term_index = 0
            else:
                field_parts = parts[1:]

            field_name = '_'.join(field_parts)
            if not field_name:
                field_name = 'term'

            languages_set.add(candidate_lang)
            fields_set.add(field_name)
            self.column_info[col_str] = (candidate_lang, term_index, field_name, False)

        if not languages_set:
            cols = list(self.df.columns)
            if len(cols) >= 2:
                for i, col in enumerate(cols):
                    col_str = str(col)
                    if i == 0:
                        lang = 'en'
                    elif i == 1:
                        lang = 'zh'
                    else:
                        lang = f'lang{i+1}'
                    languages_set.add(lang)
                    fields_set.add('term')
                    self.column_info[col_str] = (lang, 0, 'term', False)

        self.languages = sorted(languages_set)
        self.fields = sorted(fields_set)
        self.entry_fields = entry_fields_list

    def to_tbx(self, output_path: Optional[str] = None) -> str:
        if self.df is None:
            return ""

        if not output_path:
            output_path = self.excel_file_path.with_suffix('.tbx')
        else:
            output_path = Path(output_path)

        output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            root = ET.Element('martif', {
                'type': 'TBX-Basic',
                'xml:lang': 'en'
            })

            martifHeader = ET.SubElement(root, 'martifHeader')
            fileDesc = ET.SubElement(martifHeader, 'fileDesc')
            titleStmt = ET.SubElement(fileDesc, 'titleStmt')
            title = ET.SubElement(titleStmt, 'title')
            title.text = 'Terminology Database'
            sourceDesc = ET.SubElement(fileDesc, 'sourceDesc')
            p = ET.SubElement(sourceDesc, 'p')
            p.text = 'Converted from Excel'
            
            encodingDesc = ET.SubElement(martifHeader, 'encodingDesc')
            p_encoding = ET.SubElement(encodingDesc, 'p', {'type': 'DCSName'})
            p_encoding.text = 'TBXBasicXCSV02.xcs'

            text = ET.SubElement(root, 'text')
            body = ET.SubElement(text, 'body')

            for idx, row in self.df.iterrows():
                term_groups = defaultdict(list)
                for col_name, (lang, term_index, field, is_entry) in self.column_info.items():
                    if is_entry:
                        continue
                    if col_name not in row.index:
                        continue
                    value = row[col_name]
                    if pd.isna(value) or str(value).strip() == '':
                        continue
                    term_groups[(lang, term_index)].append((field, str(value).strip()))

                if not term_groups:
                    continue

                termEntry = ET.SubElement(body, 'termEntry', {'id': f'TE-{idx + 1:03d}'})

                for entry_field in self.entry_fields:
                    if entry_field in row and pd.notna(row[entry_field]):
                        value = str(row[entry_field]).strip()
                        if value:
                            if entry_field.startswith('entry_descrip_'):
                                descrip_type = entry_field[len('entry_descrip_'):]
                                ET.SubElement(termEntry, 'descrip', {'type': descrip_type}).text = value
                            elif entry_field.startswith('entry_'):
                                field_type = entry_field[len('entry_'):]
                                ET.SubElement(termEntry, 'descrip', {'type': field_type}).text = value

                has_any_valid_lang = False
                for lang in self.languages:
                    lang_terms = {idx for l, idx in term_groups if l == lang}
                    if not lang_terms:
                        continue

                    lang_code = lang
                    if lang == 'en':
                        lang_code = 'en-US'
                    elif lang == 'zh':
                        lang_code = 'zh-CN'
                    
                    langSet = ET.SubElement(termEntry, 'langSet', {'xml:lang': lang_code})
                    lang_has_term = False

                    for t_idx in sorted(lang_terms):
                        fields_for_term = term_groups[(lang, t_idx)]
                        
                        ntig = ET.SubElement(langSet, 'ntig')
                        termGrp = ET.SubElement(ntig, 'termGrp')

                        term_text_value = None
                        other_elements = []

                        for field, value in fields_for_term:
                            if field == 'term':
                                term_text_value = value
                            else:
                                other_elements.append((field, value))

                        if term_text_value:
                            ET.SubElement(termGrp, 'term').text = term_text_value
                            lang_has_term = True

                        for field, value in other_elements:
                            if field.startswith('termNote_'):
                                note_type = field[len('termNote_'):]
                                ET.SubElement(termGrp, 'termNote', {'type': note_type}).text = value
                            elif field.startswith('descrip_'):
                                descrip_type = field[len('descrip_'):]
                                ET.SubElement(termGrp, 'descrip', {'type': descrip_type}).text = value
                            else:
                                ET.SubElement(termGrp, field).text = value

                    if not lang_has_term:
                        termEntry.remove(langSet)
                    else:
                        has_any_valid_lang = True

                if not has_any_valid_lang:
                    body.remove(termEntry)

            doctype_str = '<!DOCTYPE martif SYSTEM "TBXBasiccoreStructV02.dtd">\n'
            
            tree = ET.ElementTree(root)
            
            with open(str(output_path), 'wb') as f:
                f.write('<?xml version="1.0" encoding="UTF-8"?>\n'.encode('utf-8'))
                f.write(doctype_str.encode('utf-8'))
                tree.write(f, encoding='utf-8', method='xml')

            if output_path.exists():
                return str(output_path)
            return ""

        except Exception as e:
            print(f"to_tbx error: {type(e).__name__}: {str(e)}")
            import traceback
            traceback.print_exc()
            return ""


class TBXConverterGUI:
    def __init__(self, master):
        self.master = master
        master.title("TBX ↔ Excel 双向转换器")
        master.geometry("700x550")
        master.resizable(True, True)

        self.input_file = ""
        self.output_file = ""

        self.create_widgets()

    def create_widgets(self):
        main_frame = ttk.Frame(self.master, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.master.columnconfigure(0, weight=1)
        self.master.rowconfigure(0, weight=1)

        ttk.Label(main_frame, text="转换方向:", font=('Helvetica', 10, 'bold')).grid(
            row=0, column=0, sticky=tk.W, pady=5)
        self.convert_direction = tk.StringVar(value="tbx_to_excel")
        ttk.Radiobutton(main_frame, text="TBX → Excel", variable=self.convert_direction,
                        value="tbx_to_excel", command=self.update_file_types).grid(
            row=1, column=0, sticky=tk.W, padx=10)
        ttk.Radiobutton(main_frame, text="Excel → TBX", variable=self.convert_direction,
                        value="excel_to_tbx", command=self.update_file_types).grid(
            row=2, column=0, sticky=tk.W, padx=10)

        ttk.Label(main_frame, text="输入文件:", font=('Helvetica', 10, 'bold')).grid(
            row=3, column=0, sticky=tk.W, pady=5)
        self.input_entry = ttk.Entry(main_frame, width=60)
        self.input_entry.grid(row=4, column=0, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="浏览...", command=self.browse_input).grid(
            row=4, column=1, padx=5)

        ttk.Label(main_frame, text="输出文件:", font=('Helvetica', 10, 'bold')).grid(
            row=5, column=0, sticky=tk.W, pady=5)
        self.output_entry = ttk.Entry(main_frame, width=60)
        self.output_entry.grid(row=6, column=0, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="浏览...", command=self.browse_output).grid(
            row=6, column=1, padx=5)

        self.convert_btn = ttk.Button(main_frame, text="开始转换", command=self.convert)
        self.convert_btn.grid(row=7, column=0, columnspan=2, pady=15)

        self.progress_bar = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress_bar.grid(row=8, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        self.status_label = ttk.Label(main_frame, text="准备就绪", foreground='green')
        self.status_label.grid(row=9, column=0, columnspan=2, sticky=tk.W)

        self.log_text = scrolledtext.ScrolledText(main_frame, width=80, height=15, state='disabled')
        self.log_text.grid(row=10, column=0, columnspan=2, pady=10)

        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=11, column=0, columnspan=2, pady=5)
        ttk.Button(button_frame, text="帮助", command=self.show_help).grid(
            row=0, column=0, padx=5)
        ttk.Button(button_frame, text="清空日志", command=self.clear_log).grid(
            row=0, column=1, padx=5)
        ttk.Button(button_frame, text="退出", command=self.master.quit).grid(
            row=0, column=2, padx=5)

        main_frame.columnconfigure(0, weight=1)

    def update_file_types(self):
        self.input_entry.delete(0, tk.END)
        self.output_entry.delete(0, tk.END)
        self.status_label.config(text="准备就绪", foreground='green')

    def browse_input(self):
        direction = self.convert_direction.get()
        if direction == "tbx_to_excel":
            filetypes = [("TBX文件", "*.tbx"), ("所有文件", "*.*")]
        else:
            filetypes = [("Excel文件", "*.xlsx"), ("Excel文件", "*.xls"), ("所有文件", "*.*")]
        file_path = filedialog.askopenfilename(filetypes=filetypes)
        if file_path:
            self.input_file = file_path
            self.input_entry.delete(0, tk.END)
            self.input_entry.insert(0, file_path)
            self.auto_set_output()

    def browse_output(self):
        direction = self.convert_direction.get()
        if direction == "tbx_to_excel":
            filetypes = [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
            default_ext = ".xlsx"
        else:
            filetypes = [("TBX文件", "*.tbx"), ("所有文件", "*.*")]
            default_ext = ".tbx"
        file_path = filedialog.asksaveasfilename(filetypes=filetypes, defaultextension=default_ext)
        if file_path:
            self.output_file = file_path
            self.output_entry.delete(0, tk.END)
            self.output_entry.insert(0, file_path)

    def auto_set_output(self):
        if self.input_file:
            input_path = Path(self.input_file)
            if self.convert_direction.get() == "tbx_to_excel":
                output_path = input_path.with_suffix('.xlsx')
            else:
                output_path = input_path.with_suffix('.tbx')
            self.output_file = str(output_path)
            self.output_entry.delete(0, tk.END)
            self.output_entry.insert(0, str(output_path))

    def log(self, message, color='black'):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, message + '\n')
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')

    def clear_log(self):
        self.log_text.config(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state='disabled')

    def convert(self):
        input_path = self.input_entry.get().strip()
        output_path = self.output_entry.get().strip()
        if not input_path:
            messagebox.showerror("错误", "请选择输入文件")
            return
        if not output_path:
            messagebox.showerror("错误", "请选择输出文件")
            return
        if not Path(input_path).exists():
            messagebox.showerror("错误", "输入文件不存在")
            return

        self.progress_bar.start()
        self.convert_btn.config(state='disabled')
        self.status_label.config(text="转换中...", foreground='blue')
        self.clear_log()

        try:
            direction = self.convert_direction.get()
            if direction == "tbx_to_excel":
                self.log("正在解析TBX文件...")
                converter = TBXConverter(input_path)
                converter.parse_tbx(auto_select=True)
                if not converter.terms_data:
                    self.log("错误：未能从TBX文件中提取数据", 'red')
                    messagebox.showerror("错误", "未能从TBX文件中提取数据")
                    return
                self.log("正在转换为Excel格式...")
                result = converter.to_excel(output_path)
                if result:
                    summary = converter.get_summary()
                    self.log(f"✓ 转换成功！")
                    self.log(f"✓ 输出文件: {result}")
                    self.log(f"✓ 条目数量: {summary.get('total_entries', 0)}")
                    self.log(f"✓ 检测到语言: {', '.join(summary.get('languages_detected', []))}")
                    self.status_label.config(text="转换成功！", foreground='green')
                    messagebox.showinfo("成功", f"转换成功！\n输出文件: {result}")
                else:
                    self.log("错误：生成Excel文件失败", 'red')
                    messagebox.showerror("错误", "生成Excel文件失败")
            else:
                self.log("正在解析Excel文件...")
                converter = ExcelToTBXConverter(input_path)
                if not converter.parse_excel():
                    self.log("错误：解析Excel文件失败", 'red')
                    messagebox.showerror("错误", "解析Excel文件失败")
                    return
                self.log(f"检测到语言: {', '.join(converter.languages)}")
                self.log(f"检测到字段: {', '.join(converter.fields)}")
                if converter.entry_fields:
                    self.log(f"条目级字段: {', '.join(converter.entry_fields)}")
                self.log("正在转换为TBX格式...")
                result = converter.to_tbx(output_path)
                if result:
                    self.log(f"✓ 转换成功！")
                    self.log(f"✓ 输出文件: {result}")
                    self.status_label.config(text="转换成功！", foreground='green')
                    messagebox.showinfo("成功", f"转换成功！\n输出文件: {result}")
                else:
                    self.log("错误：生成TBX文件失败", 'red')
                    messagebox.showerror("错误", "生成TBX文件失败")
        except Exception as e:
            self.log(f"错误: {str(e)}", 'red')
            messagebox.showerror("错误", f"转换过程中发生错误:\n{str(e)}")
        finally:
            self.progress_bar.stop()
            self.convert_btn.config(state='normal')

    def show_help(self):
        help_text = """
TBX ↔ Excel 双向转换器帮助说明

一、功能简介
本工具支持TBX术语库文件与Excel文件之间的双向转换：
- TBX → Excel：将TermBase eXchange格式转换为Excel格式
- Excel → TBX：将Excel格式转换回TBX格式

二、TBX规范说明

本工具生成的TBX文件符合以下国际标准：
- TBX-Basic规范 (TBXBasiccoreStructV02.dtd)
- 类型：TBX-Basic
- 编码：UTF-8
- 语言代码标准化：en → en-US, zh → zh-CN
- 术语条目ID格式：TE-001, TE-002, ...

结构层次：
<martif type="TBX-Basic">
  <martifHeader>
    <fileDesc> - 文件描述
    <encodingDesc> - 编码描述
  </martifHeader>
  <text>
    <body>
      <termEntry id="TE-XXX">
        <langSet xml:lang="en-US">
          <ntig>
            <termGrp>
              <term>术语</term>
            </termGrp>
          </ntig>
        </langSet>
        <langSet xml:lang="zh-CN">
          <ntig>
            <termGrp>
              <term>术语</term>
            </termGrp>
          </ntig>
        </langSet>
      </termEntry>
    </body>
  </text>
</martif>

三、使用方法

1. TBX转Excel：
   - 选择"TBX → Excel"转换方向
   - 点击"浏览..."选择输入的TBX文件
   - 输出文件会自动生成（同目录下同名xlsx文件）
   - 点击"开始转换"按钮

2. Excel转TBX：
   - 选择"Excel → TBX"转换方向
   - 点击"浏览..."选择输入的Excel文件
   - 输出文件会自动生成（同目录下同名tbx文件）
   - 点击"开始转换"按钮

四、Excel文件格式要求

【格式一：标准格式（推荐）】
列名格式：语言代码_字段名
示例：
- en_term          （英文术语）
- zh_term          （中文术语）
- en_termNote_status    （英文术语状态）
- zh_descrip_definition  （中文术语定义）

多术语支持：
- en_term_2        （英文第二个术语）
- zh_term_2        （中文第二个术语）

条目级描述：
- entry_descrip_definition  （条目级定义）
- entry_subject            （主题/领域）

【格式二：简单格式（两列）】
Excel包含两列，无列名前缀：
- 第一列：英文术语（列名包含"en"或"EN"）
- 第二列：中文术语（列名包含"zh"、"cn"或"中文"）

示例列名：
- EN, 中文
- English, Chinese
- English_Terms, Chinese_Terms

【自动检测规则】
- 列名包含"en/EN/english" → 英文语言
- 列名包含"zh/ZH/cn/CN/chinese/中文" → 中文语言
- 第一列默认为英文，第二列默认为中文
- 列名中下划线前的部分识别为语言代码

五、支持的字段类型

术语级字段：
- term                    （术语文本）
- termNote_*              （术语注释，*为类型如status, source）
- descrip_*               （术语描述，*为类型如definition, context）

条目级字段：
- entry_descrip_*         （条目级描述）
- entry_subject           （主题/领域）
- entry_id                （条目ID）

六、注意事项

1. TBX文件：
   - 确保符合TBX-Basic规范
   - 包含正确的XML声明和DOCTYPE

2. Excel文件：
   - 确保列名格式正确
   - 避免使用特殊字符作为列名
   - 保持数据格式一致

3. 路径要求：
   - 确保输入文件路径不包含特殊字符
   - 输出目录需要有写入权限

七、常见问题

Q: Excel转TBX失败怎么办？
A: 检查Excel列名格式是否正确，参考本帮助的格式要求

Q: 中文显示乱码怎么办？
A: 确保Excel文件编码为UTF-8或GBK

Q: 如何添加更多语言？
A: 在Excel中添加新列，使用"语言代码_term"格式

八、技术支持
如有问题，请检查输入文件格式是否正确。
"""
        help_window = tk.Toplevel(self.master)
        help_window.title("帮助说明")
        help_window.geometry("600x500")
        text = scrolledtext.ScrolledText(help_window, width=70, height=25)
        text.pack(padx=10, pady=10)
        text.insert(tk.END, help_text)
        text.config(state='disabled')
        ttk.Button(help_window, text="关闭", command=help_window.destroy).pack(pady=5)


def main():
    root = tk.Tk()
    app = TBXConverterGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()