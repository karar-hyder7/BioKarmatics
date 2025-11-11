import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter.scrolledtext import ScrolledText # Still needed for fallback if CTkTextbox is not suitable for all cases
import customtkinter as ctk # 🌟🌟🌟 New Import for Modern UI 🌟🌟🌟
import threading
from collections import Counter
import math
import requests
import json
import openpyxl
import webbrowser
import urllib.parse
import time
import re
import xml.etree.ElementTree as ET
import matplotlib.pyplot as plt
from Bio import Phylo
import io
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import numpy as np
import datetime


# 🌟🌟🌟 Remove sv_ttk (CTk handles its own theming) 🌟🌟🌟
try:
    # import sv_ttk # No longer needed
    SV_TTK_AVAILABLE = True
except ImportError:
    SV_TTK_AVAILABLE = False
# --------------------------------------------------------

# --- مكتبات الحفظ ---
try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False
    
# ----------------- Globals and Settings -----------------
codon_table = {
    'ATA':'I','ATC':'I','ATT':'I','ATG':'M','ACA':'T','ACC':'T','ACG':'T','ACT':'T',
    'AAC':'N','AAT':'N','AAA':'K','AAG':'K','AGC':'S','AGT':'S','AGA':'R','AGG':'R',
    'CTA':'L','CTC':'L','CTG':'L','CTT':'L','CCA':'P','CCC':'P','CCG':'P','CCT':'P',
    'CAC':'H','CAT':'H','CAA':'Q','CAG':'G','CGA':'R','CGC':'R','CGG':'R','CGT':'R',
    'GTA':'V','GTC':'V','GTC':'V','GTT':'V','GCA':'A','GCC':'A','GCG':'A','GCT':'A',
    'GAC':'D','GAT':'D','GAA':'E','GAG':'E','GGA':'G','GGC':'G','GGG':'G','GGT':'G',
    'TCA':'S','TCC':'S','TCG':'S','TCT':'S','TTC':'F','TTT':'F','TTA':'L','TTG':'L',
    'TAC':'Y','TAT':'Y','TAA':'_','TAG':'_','TGC':'C','TGT':'C','TGA':'_','TGG':'W',
}
complement_map = {'A': 'T', 'T': 'A', 'G': 'C', 'C': 'G', 'N': 'N'}

# 🌟🌟 FIX/ADDITION: Required for calculate_cai to avoid NameError if implemented later 🌟🌟
_reference_codon_usage = {'TGG': 1.0, 'ATG': 1.0} 

sequence_cache = ""
analysis_results_cache = {}
dark_mode = False # Start with Light Mode as CTk default is better
tree_canvas = None

# Global CTk/Tkinter Widgets
root = None
status_bar = None
seq_entry = None
result_output = None
origin_seq_entry = None
origin_result_output = None
tree_input_entry = None
tree_result_output = None
organism_search_entry = None
theme_toggle_button = None
main_notebook = None
analysis_tree = None 
translator_seq_entry = None 
translator_result_output = None 
translator_type_var = None 
organism_search_entry = None
organism_target_combo = None
organism_status_combo = None
organism_family_combo = None
organism_type_var = None
organism_target_var = None
organism_status_var = None
organism_family_var = None
organism_results_tree = None 
analysis_func_var = None 
seq_type_var = None 
style = None 
tree_frame_right = None 

# Primer Design Globals (NEW)
primer_sequence_textbox = None
primer_results_text = None
primer_tm_var = None
primer_len_min_var = None
primer_len_max_var = None
# End Primer Design Globals

organism_types = ["All", "Bacteria", "Virus", "Protein", "Enzyme"]
FILTER_DATA = {
    "Bacteria": {
        "Target": ["All Systems", "Digestive", "Respiratory", "Urinary", "Skin", "Environmental"],
        "Status": ["All Status", "Pathogenic", "Non-Pathogenic", "Synthetic"],
        "Family": ["All Families", "Enterobacteriaceae", "Staphylococcus", "Streptococcus", "Bacillus", "Pseudomonas", "Clostridium", 
"Mycobacterium"]
    },
    "Virus": {
        "Target": ["All Systems", "Respiratory", "Blood/Immune", "Nervous", "Hepatic"],
        "Status": ["All Status", "Infectious", "Vaccine", "Synthetic"],
        "Family": ["All Families", "Herpesviridae", "Retroviridae", "Adenoviridae", "Coronaviridae", "Orthomyxoviridae", "Flaviviridae"]
    },
    "Protein": {
        "Target": ["All Hosts", "Human", "Plant", "E.Coli", "Yeast"],
        "Status": ["All Status", "Natural", "Recombinant"],
        "Family": ["All Families", "Globin", "Kinase", 
"Receptor", "Transcription Factor", "Antibody", "Cytokine"]
    },
    "Enzyme": {
        "Target": ["All Types", "Hydrolase", "Ligase", "Oxidoreductase"],
        "Status": ["All Status", "Natural", "Recombinant"],
        "Family": ["All Families", "DNA Polymerase", "Restriction Enzyme", "RNA Ligase", "ATP Synthase"]
    },
    "All": {
        "Target": ["All Systems"],
        "Status": ["All Status"],
        "Family": ["All Families"]
    }
}

# ----------------- Utility Functions -----------------

# 🌟 FIX 1: New function to configure ttk styles to match CTk theme 
def configure_ttk_styles(root):
    """Configures the ttk styles for Treeview to match CTk dark/light mode."""
    global style
    style = ttk.Style(root)
    
    # Get theme colors using CTk's ThemeManager for dynamic change
    # Note: These calls require the root window to be fully initialized first.
    bg_color = root._apply_appearance_mode(ctk.ThemeManager.theme["CTkFrame"]["fg_color"])
    text_color = root._apply_appearance_mode(ctk.ThemeManager.theme["CTkLabel"]["text_color"])
    btn_color = root._apply_appearance_mode(ctk.ThemeManager.theme["CTkButton"]["fg_color"])
    select_color = root._apply_appearance_mode(ctk.ThemeManager.theme["CTkButton"]["hover_color"])

    # تهيئة تنسيق Treeview
    style.theme_use('clam') 
    style.configure("Treeview",
        background=bg_color,
        foreground=text_color,
        fieldbackground=bg_color,
        rowheight=25,
        borderwidth=0,
        font=('Arial', 10)
    )
    style.configure("Treeview.Heading",
        background=btn_color,
        foreground=text_color,
        font=('Arial', 10, 'bold')
    )
    style.map('Treeview',
        background=[('selected', select_color)],
        foreground=[('selected', 'white')]
    )

# ----------------------------------------------------------------------

def enable_copy_paste(widget):
    """Placeholder, CTk widgets handle this differently but we keep it for old Tkinter elements."""
    pass

def setup_right_click_menu(widget):
    """Creates and binds a right-click context menu (Cut, Copy, Paste, Select All) to the widget.
This mostly applies to the standard Tkinter/ScrolledText widgets we kept."""
    
    def select_all_command():
        if isinstance(widget, (tk.Text, ScrolledText, ctk.CTkTextbox)):
            widget.tag_add("sel", "1.0", tk.END) 
            widget.mark_set("insert", "1.0") 
        elif isinstance(widget, (tk.Entry, ttk.Entry, ttk.Combobox, ctk.CTkEntry, ctk.CTkComboBox)):
            if hasattr(widget, 'selection_range'):
                widget.selection_range(0, tk.END)

    try:
        menu = tk.Menu(widget, tearoff=0)
      
        def cut_command():
            widget.event_generate("<<Cut>>")
                
        def copy_command():
            widget.event_generate("<<Copy>>")
        
        def paste_command():
            widget.event_generate("<<Paste>>")

        
        menu.add_command(label="Cut ✂️", command=cut_command)
        menu.add_command(label="Copy 📋", command=copy_command)
        menu.add_command(label="Paste 📄", command=paste_command)
        
        menu.add_separator()
        
        menu.add_command(label="Select All 💡", command=select_all_command)

        def show_menu(event):
            try:
                # Handle CTkTextbox which has internal Text widget
                if isinstance(widget, ctk.CTkTextbox):
                    # Check if the text is selected before setting insert mark
                    if not widget.tag_ranges(tk.SEL):
                        widget.mark_set(tk.INSERT, "@%d,%d" % (event.x, event.y))
                elif isinstance(widget, (tk.Text, ScrolledText)):
                    if not widget.tag_ranges(tk.SEL):
                        widget.mark_set(tk.INSERT, "@%d,%d" % (event.x, event.y))
   
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

        widget.bind("<Button-3>", show_menu)
        
    except Exception as e:
        print(f"Error setting up right-click menu: {e}")

def add_placeholder(widget, text):
    """
    Custom placeholder function adapted for CTkTextbox and standard Text 
    widgets.
    """
    widget.placeholder_text = text
    # 🌟 CORRECTED FONT: Using slant='italic' instead of weight='italic'
    widget.placeholder_font = ctk.CTkFont(family="Segoe UI", size=14, slant='italic')
    widget.placeholder_on = True

    def set_placeholder():
        try:
            if isinstance(widget, ctk.CTkTextbox):
                widget.delete("1.0", "end")
                widget.insert("1.0", widget.placeholder_text)
                widget.configure(text_color='#909090', font=widget.placeholder_font)
                widget.placeholder_on = True
            elif isinstance(widget, (ScrolledText, tk.Text)):
                # If using standard Tkinter, use standard font tuple
                standard_font = ("Segoe UI", 14, "italic")
                widget.delete("1.0", tk.END)
                widget.insert("1.0", widget.placeholder_text)
                widget.config(fg='#909090', font=standard_font)
                widget.placeholder_on = True
        except:
             pass # Ignore if widget is destroyed

    def on_focus_in(event):
        if widget.placeholder_on:
            if isinstance(widget, ctk.CTkTextbox):
                widget.delete("1.0", "end")
                # Reset to normal font (CustomTkinter handles the theme color)
                widget.configure(font=ctk.CTkFont(family="Segoe UI", size=14))
            elif isinstance(widget, (ScrolledText, tk.Text)):
                widget.delete("1.0", tk.END)
                # Reset to normal font (standard Tkinter)
                widget.config(fg='black', font=("Segoe UI", 14))
            widget.placeholder_on = False

    def on_focus_out(event):
        try:
            content = widget.get("1.0", tk.END).strip() if isinstance(widget, (ScrolledText, 
tk.Text, ctk.CTkTextbox)) else ""
    
        except:
            content = ""
            
        if not content:
            set_placeholder()
    
    def check_for_placeholder(event):
        on_focus_out(None)
            
  
    widget.bind("<FocusIn>", on_focus_in)
    widget.bind("<FocusOut>", on_focus_out)
    widget.bind("<KeyRelease>", check_for_placeholder)
  
    set_placeholder()


def get_codons(seq, frame=0):
    for i in range(frame, len(seq)-2, 3):
        yield seq[i:i+3]

def reverse_complement(seq):
    """Calculates the reverse complement of a DNA sequence."""
    rev_seq = seq[::-1]
    return "".join(complement_map.get(base, 'N') for base in rev_seq)

def translate_sequence(seq, frame=0):
    """Translates a DNA/RNA sequence to protein starting from a specific frame (0, 1, or 2)."""
    protein = ""
    for codon in get_codons(seq, frame):
        if all(base in "ATGC" for base in codon):
            amino = codon_table.get(codon, 'X') # X for unknown codon
        else:
            amino = 'X' # Non-standard base (N) leads to X
        protein += amino
    return protein

# ----------------- Primer Design Core Logic (NEW) -----------------

def calculate_tm(primer_seq):
    """Calculates Melting Temperature (Tm) using the simple Wallace Rule."""
    counts = Counter(primer_seq.upper())
    A = counts.get('A', 0)
    T = counts.get('T', 0)
    G = counts.get('G', 0)
    C = counts.get('C', 0)
    
    # Tm = 2 * (A+T) + 4 * (G+C)
    return (2 * (A + T)) + (4 * (G + C))

def design_primers(sequence, min_len, max_len, tm_target):
    """
    Attempts to design a single forward and a single reverse primer for a given sequence.
    Returns: A dictionary with 'Forward' and 'Reverse' primers and their properties.
    """
    seq = sequence.strip().upper().replace('U', 'T')
    if not all(base in 'ATGC' for base in seq):
        return {"Error": "Sequence contains invalid characters. Only ATGC allowed."}
    
    # Check sequence length
    if len(seq) < max_len * 2 + 10:
        return {"Error": f"Sequence is too short to design primers (min length required is around {max_len * 2 + 10} bases)."}

    # --- 1. تصميم البادئ الأمامي (Forward Primer) ---
    best_forward_primer = ""
    min_tm_diff = float('inf')
    
    for length in range(min_len, max_len + 1):
        # Primer in the beginning of the sequence
        primer = seq[:length] 
        tm = calculate_tm(primer)
        tm_diff = abs(tm - tm_target)
        
        if tm_diff < min_tm_diff:
            min_tm_diff = tm_diff
            best_forward_primer = primer
            
    
    if not best_forward_primer:
        return {"Error": "Could not find a suitable forward primer within the specified length range."}
        
    forward_tm = calculate_tm(best_forward_primer)
    
    # --- 2. تصميم البادئ الخلفي (Reverse Primer) ---
    best_reverse_primer_raw = ""
    min_tm_diff = float('inf')
    
    # Iterate backwards from the end of the sequence
    for length in range(min_len, max_len + 1):
        # raw_end_seq is the template segment for the reverse primer (end of the sequence)
        raw_end_seq = seq[-length:]
        # The primer itself is the reverse complement of the template segment
        primer = reverse_complement(raw_end_seq) 
        
        tm = calculate_tm(primer)
        tm_diff = abs(tm - tm_target)
        
        if tm_diff < min_tm_diff:
            min_tm_diff = tm_diff
            best_reverse_primer_raw = raw_end_seq

    if not best_reverse_primer_raw:
        return {"Error": "Could not find a suitable reverse primer within the specified length range."}

    # Generate the reverse primer sequence (which is the reverse complement of the template raw_end_seq)
    best_reverse_primer = reverse_complement(best_reverse_primer_raw) 
    reverse_tm = calculate_tm(best_reverse_primer)
    
    return {
        "Forward_Sequence": best_forward_primer,
        "Forward_Tm": f"{forward_tm:.2f}",
        "Forward_Length": len(best_forward_primer),
        "Reverse_Sequence": best_reverse_primer,
        "Reverse_Tm": f"{reverse_tm:.2f}",
        "Reverse_Length": len(best_reverse_primer),
    }

# ----------------- نهاية منطق العمليات -----------------

def start_primer_design_thread():
    global primer_sequence_textbox, primer_tm_var, primer_len_min_var, primer_len_max_var
    
    seq = primer_sequence_textbox.get("1.0", tk.END).strip()
    raw_seq = "".join(line.strip().upper() for line in seq.splitlines() if not line.startswith('>'))
    
    
    if not raw_seq or (hasattr(primer_sequence_textbox,'placeholder_on') and primer_sequence_textbox.placeholder_on and seq.strip() == primer_sequence_textbox.placeholder_text):
        messagebox.showerror("Error", "Please load a file or enter a DNA sequence for primer design.")
        return
    
    # Input validation
    try:
        tm_target = primer_tm_var.get()
        min_len = int(primer_len_min_var.get())
        max_len = int(primer_len_max_var.get())
    except ValueError:
        messagebox.showerror("Input Error", "Target Tm and Lengths must be valid numbers.")
        return
        
    if min_len < 15 or max_len > 30 or min_len >= max_len:
        messagebox.showerror("Input Error", "Primer length must be between 15 and 30 bases, and Min Length must be less than Max Length.")
        return
    
    update_status_bar("Designing Primers...", status_color='blue')
    threading.Thread(target=run_primer_design, args=(raw_seq, min_len, max_len, tm_target), daemon=True).start()

def run_primer_design(seq, min_len, max_len, tm_target):
    try:
        results = design_primers(seq, min_len, max_len, tm_target)
        root.after(0, lambda: display_primer_results(results))
        root.after(0, lambda: update_status_bar("Primer Design Complete", status_color='green'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Primer Design Error", f"An error occurred: {e}"))
        root.after(0, lambda: update_status_bar("Primer Design Error", status_color='red'))

def display_primer_results(results):
    global primer_results_text
    primer_results_text.configure(state="normal")
    primer_results_text.delete("1.0", tk.END)
    
    
    if "Error" in results:
        primer_results_text.insert(tk.END, f"Error: {results['Error']}\n", 'error_tag')
        
    else:
        output = "--- Primer Design Results ---\n\n"
        
        output += f"Forward Primer (5' -> 3')\n"
        output += f"Sequence: {results['Forward_Sequence']}\n"
        output += f"Length: {results['Forward_Length']} bp\n"
        output += f"Tm (Wallace): {results['Forward_Tm']} °C\n\n"
        
        output += f"Reverse Primer (5' -> 3')\n"
        output += f"Sequence: {results['Reverse_Sequence']}\n"
        output += f"Length: {results['Reverse_Length']} bp\n"
        output += f"Tm (Wallace): {results['Reverse_Tm']} °C\n\n"
        
        output += "--- Notes ---\n"
        output += "• This design uses a simple heuristic search based on length and Tm.\n"
        output += "• Tm calculated using the simplified Wallace formula (2*(A+T) + 4*(G+C)).\n"
        output += "• The Reverse Primer sequence is the actual 5'->3' sequence that is synthesized.\n"
        
        primer_results_text.insert(tk.END, output)
        
    primer_results_text.configure(state="disabled")

def read_file():
    global sequence_cache
    file_path = filedialog.askopenfilename(title="Open Sequence File",
                                        filetypes=[("FASTA files","*.fasta *.fa *.fna *.faa"),
                                                                ("Newick/Nexus files","*.nwk *.newick *.nexus"),
                                                                ("Text files","*.txt"),
                                                                ("All files","*.*")])
    
    if not file_path:
        return
    
    if 'main_notebook' not in globals():
        messagebox.showerror("Initialization Error", "GUI is not fully initialized.")
        return
        
    # CTkTabview uses tab name instead of index
    selected_tab_name = main_notebook.get() 

    target_entry = None
    if selected_tab_name == '🌲 Tree Viewer': target_entry = tree_input_entry 
    elif selected_tab_name == '🧬 Origin Search': target_entry = origin_seq_entry
    elif selected_tab_name == '🧬 Translator': target_entry = translator_seq_entry 
    elif selected_tab_name == '📊 Sequence Analysis': target_entry = seq_entry 
    elif selected_tab_name == '🔬 Primer Design': target_entry = primer_sequence_textbox # NEW: Target Primer Tab
    else: return

    
    target_entry.delete("1.0", tk.END)
    
    if selected_tab_name != '🌲 Tree Viewer':
        target_entry.insert(tk.END, "Loading file, please wait...")
        root.update_idletasks()
    
    try:
        with open(file_path,'r') as f:
            file_content = f.read()
        
        target_entry.delete("1.0", tk.END)
        target_entry.insert(tk.END, file_content)
        if hasattr(target_entry, 'placeholder_on'):
            target_entry.placeholder_on = False 

        if selected_tab_name != '🌲 Tree Viewer':
        # 🌟 FIX 2: Correcting loop syntax
            temp_seq = ""
            for line in file_content.splitlines():
                line = line.strip().upper().replace('U', 'T')
                if line.startswith('>'):
                    continue
                temp_seq += line
            sequence_cache = temp_seq
            
            length = len(sequence_cache)
            
            
            if selected_tab_name == '📊 Sequence Analysis':
                target_entry.insert(tk.END, f"\n\nFile loaded successfully. Length: {length} bases.\nAnalysis Ready.")
        
    except Exception as e:
        messagebox.showerror("File Error", f"Failed to read file: {e}")
        sequence_cache = ""
        # يجب تحديث placeholder بشكل صحيح لكل علامة تبويب
        if selected_tab_name == '📊 Sequence Analysis':
            add_placeholder(seq_entry, "Paste FASTA or Sequence Here, or click 'Open File 📂'")
        elif selected_tab_name == '🧬 Origin Search':
            add_placeholder(origin_seq_entry, "Paste FASTA Sequence Here, or click 'Open File 📂'")
        elif selected_tab_name == '🧬 Translator':
            add_placeholder(translator_seq_entry, "Paste DNA/RNA Sequence Here, or click 'Open File 📂'")
        elif selected_tab_name == '🔬 Primer Design':
            add_placeholder(primer_sequence_textbox, "Paste DNA Sequence Here for Primer Design, or click 'Open File 📂'")

# ----------------- Sequence Analysis -----------------

def calculate_cai():
    # Example using the new global reference variable
    # cai_value = calculate_cai_with_reference(_reference_codon_usage, ...)
    return "N/A (Requires Reference CU Table)"

def analyze_sequence(seq, seq_type, func_choice): 
    seq = seq.strip().upper()
    
    # تهيئة نتيجة CAI (أو الملخص الجديد) الافتراضية
    cai_result = "N/A (N/A for Protein)"
    
    if seq_type == "Protein":
        
        base_freq = {}
        total_bases = 0
        at_content = 0
        gc_content = 0
        codon_counts = Counter()
        codon_bias = 0
        amino_counts = Counter(seq) 
        total_aa = sum(amino_counts.values())
        amino_percent_list = [(k, f"{v/total_aa*100:.2f}%", v) for k,v in amino_counts.items()] if total_aa>0 else []
        organism = "Protein Sequence"
        
    else: # DNA or RNA
        if seq_type == "RNA":
            seq = seq.replace('U','T')
        
        # 1. Base Frequency & GC Content
        base_counts = Counter(seq)
        base_freq = {b: base_counts.get(b,0) for b in "ATGC"} 
        
        total_bases = sum(base_freq.values())
        
        at_content = (base_counts.get('A', 0) + base_counts.get('T', 0))/total_bases * 100 if total_bases > 0 else 0
        gc_content = (base_counts.get('G', 0) + base_counts.get('C', 0))/total_bases * 100 if total_bases > 0 else 0
        
        # 2. Codon Counts & Bias (Only for frame 0, as before)
        codon_counts = Counter()
        total_codons = 0
        for codon in get_codons(seq, frame=0):
            if all(base in "ATGC" for base in codon): 
                codon_counts[codon] += 1
                total_codons += 1
            
        codon_probs = [v/total_codons for v in codon_counts.values() if total_codons>0]
        codon_bias = -sum(p*math.log2(p) for p in codon_probs if p > 0) if codon_probs else 0 
        
        # 3. Amino Acid Composition (ALL SIX FRAMES)
        all_amino_counts = Counter()
        
        for frame in range(3):
            protein_seq = translate_sequence(seq, frame)
            all_amino_counts.update(Counter(protein_seq.replace('X', '').replace('_', ''))) 
            
        rev_comp_seq = reverse_complement(seq)
        for frame in range(3):
            protein_seq = translate_sequence(rev_comp_seq, frame)
            all_amino_counts.update(Counter(protein_seq.replace('X', '').replace('_', '')))
          
        total_aa = sum(all_amino_counts.values())
        
        amino_percent_list = [(k, f"{v/total_aa*100:.2f}%", v) for k,v in all_amino_counts.items()] if total_aa>0 else []
        
        organism = "Nucleotide Sequence"
        
        # 🌟 الحل: استخدام دالة الملخص البسيطة بدلاً من CAI المعقد 🌟
        cai_result = calculate_top_codon_preference(codon_counts, 5)
        
    return {
        "seq": seq, "length": len(seq), "base_freq": base_freq, "at_content": at_content,
        "gc_content": gc_content, "codon_counts": codon_counts, "amino_percent_list": amino_percent_list,
        "codon_bias": codon_bias, "organism": organism, 
        # تم تغيير اسم النتيجة إلى 'cai' للحفاظ على التوافق مع العرض
        "cai": cai_result 
    }

def calculate_top_codon_preference(codon_counts, num_codons=5):
    """
    تحسب وتحول قائمة أكثر الكودونات استخداماً إلى سلسلة نصية.
    """
    if not codon_counts or not any(codon_counts.values()):
        return "N/A (No valid codons)"
    
    # استخدام most_common لحساب أكثر الكودونات شيوعًا
    top_codons = codon_counts.most_common(num_codons)
    
    # تنسيق النتيجة كنص
    return "Top 5 Codons: " + ", ".join([f"{codon}: {count}" for codon, count in top_codons])
    

def start_analysis_thread():
    global sequence_cache, seq_entry, analysis_func_var, seq_type_var
    # Use CTkTextbox methods to get content
    seq = sequence_cache if sequence_cache else seq_entry.get("1.0",tk.END)
    raw_seq = "".join(line.strip().upper() for line in seq.splitlines() if not line.startswith('>'))

    if not raw_seq.strip() or (hasattr(seq_entry,'placeholder_on') and seq_entry.placeholder_on and seq.strip() == seq_entry.placeholder_text):
      
        messagebox.showerror("Error","Please load a file or enter a sequence.")
        return
    
    func_choice = analysis_func_var.get() 
    seq_type = seq_type_var.get()
    
    update_status_bar("Processing Analysis...", status_color='blue')
    threading.Thread(target=analyze_and_update, args=(raw_seq,seq_type,func_choice),daemon=True).start()

def analyze_and_update(seq,seq_type,func_choice):
    global analysis_results_cache
    try:
        
        results = analyze_sequence(seq,seq_type,func_choice)
        analysis_results_cache = results
        root.after(0, lambda: display_results(results, seq_type, func_choice))
        root.after(0, 
        lambda: update_status_bar("Ready", status_color='green'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Analysis Error", f"An error occurred: {e}"))
        root.after(0, lambda: update_status_bar("Error during Analysis", status_color='red'))

def display_results(results, seq_type, func_choice):
    global analysis_tree 
    # Use CTkTextbox methods
    result_output.configure(state="normal")
    result_output.delete("1.0",tk.END)
    
    for row in analysis_tree.get_children():
        analysis_tree.delete(row)

    summary_text = f"--- Analysis Summary ---\n"
    summary_text += f"Sequence Type: {seq_type} | Length: {results['length']} bases/residues\n"
    
    if seq_type != "Protein":
        summary_text += f"AT Content: {results['at_content']:.2f}% | GC Content: {results['gc_content']:.2f}%\n"
        summary_text += f"Codon Bias (Entropy): {results['codon_bias']:.3f} | CAI: {results['cai']}\n"
    
    summary_text += f"Predicted Organism Type: {results['organism']}\n"
    summary_text += "---------------------------------\n"
    
    # 🌟 FIX 2: Added to show results in the narrow text box before the table
    result_output.insert(tk.END, summary_text)
    
    
    # Populate Treeview
    # 1. Base Frequencies (for DNA/RNA)
    if results.get('base_freq'):
        for base, count in sorted(results['base_freq'].items()):
            analysis_tree.insert("", tk.END, values=("Base Frequency", f"{base}: {count}", "Raw Count"))
    
    # 2. Codon Counts (Top 10)
    if results.get('codon_counts'):
        top_codons = results['codon_counts'].most_common(10)
        for codon, count in top_codons:
            amino = codon_table.get(codon.upper(), 'X')
            analysis_tree.insert("", tk.END, values=("Codon Count (Top 10)", f"{codon} ({amino}): {count}", "Usage Frequency"))
            
    # 3. Amino Acid Composition (All frames combined)
    if results.get('amino_percent_list'):
        for amino, percent, count in results['amino_percent_list']:
            analysis_tree.insert("", tk.END, values=("Amino Acid Composition", f"{amino}: {percent}", f"Count: {count}"))
        
    result_output.configure(state="disabled")

# ----------------- Translator Functions -----------------
def start_translation_thread():
    global translator_seq_entry, translator_type_var
    seq = translator_seq_entry.get("1.0", tk.END).strip()
    raw_seq = "".join(line.strip().upper() for line in seq.splitlines() if not line.startswith('>'))
    
    if not raw_seq or (hasattr(translator_seq_entry,'placeholder_on') and translator_seq_entry.placeholder_on and seq.strip() == translator_seq_entry.placeholder_text):
        messagebox.showerror("Error", "Please load a file or enter a sequence for translation.")
        return

    trans_type = translator_type_var.get()
    update_status_bar("Translating Sequence...", status_color='blue')
    threading.Thread(target=run_translation, args=(raw_seq, trans_type), daemon=True).start()

def run_translation(seq, trans_type):
    try:
        output_seq = ""
        if trans_type == "DNA/RNA -> Protein (Frame 1)":
            output_seq = translate_sequence(seq.replace('U','T'), frame=0)
        elif trans_type == "DNA/RNA -> Protein (Frame 2)":
            output_seq = translate_sequence(seq.replace('U','T'), frame=1)
        elif trans_type == "DNA/RNA -> Protein (Frame 3)":
            output_seq = translate_sequence(seq.replace('U','T'), frame=2)
        elif trans_type == "DNA/RNA -> Reverse Complement":
            output_seq = reverse_complement(seq.replace('U','T'))
        
        root.after(0, lambda: display_translation_results(output_seq, trans_type))
        root.after(0, lambda: update_status_bar("Translation Complete", status_color='green'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Translation Error", f"An error occurred: {e}"))
        root.after(0, lambda: update_status_bar("Translation Error", status_color='red'))

def display_translation_results(output_seq, trans_type):
    global translator_result_output
    translator_result_output.configure(state="normal")
    translator_result_output.delete("1.0", tk.END)
    
    # 🌟 Format the output sequence to break lines for readability
    formatted_seq = ""
    for i in range(0, len(output_seq), 70):
        formatted_seq += output_seq[i:i+70] + "\n"
        
    translator_result_output.insert(tk.END, f"--- {trans_type} ---\n\n")
    translator_result_output.insert(tk.END, formatted_seq)
    translator_result_output.configure(state="disabled")

# ----------------- ORF Search Functions -----------------

def find_orfs(seq, min_aa_length=10):
    seq = seq.strip().upper().replace('U', 'T')
    orfs = []
    
    # --- 1. Forward Frames ---
    for frame in range(3):
        protein = translate_sequence(seq, frame)
        in_orf = False
        current_orf = ""
        start_pos = 0
        
        for i, aa in enumerate(protein):
            codon_start = frame + i * 3
            
            if aa == 'M' and not in_orf: # Start codon
                in_orf = True
                current_orf = 'M'
                start_pos = codon_start + 1 # 1-based start position
            
            elif aa in ('_', 'X') and in_orf: # Stop codon or unknown
                in_orf = False
                current_orf += aa
                end_pos = codon_start + 3
                
                if len(current_orf) >= min_aa_length + 1: # Min 10 AA + STOP
                    orfs.append({
                        "Protein": current_orf,
                        "Frame": f"Forward Frame {frame+1}",
                        "Start": start_pos,
                        "End": end_pos,
                        "Length_AA": len(current_orf) - 1 # Exclude stop codon
                    })
                current_orf = ""
            
            elif in_orf:
                current_orf += aa
    
    # --- 2. Reverse Complement Frames ---
    rev_comp_seq = reverse_complement(seq)
    for frame in range(3):
        protein = translate_sequence(rev_comp_seq, frame)
        in_orf = False
        current_orf = ""
        start_pos = 0
        
        for i, aa in enumerate(protein):
            codon_start_rev = frame + i * 3
            
            # Position of the codon end on the ORIGINAL sequence (1-based)
            original_end_pos = len(seq) - codon_start_rev 
            
            if aa == 'M' and not in_orf:
                in_orf = True
                current_orf = 'M'
                start_pos = original_end_pos # The end of the M codon is the start of the ORF on the original sequence
                
            elif aa in ('_', 'X') and in_orf:
                in_orf = False
                current_orf += aa
                end_pos = len(seq) - (codon_start_rev + 3 - 1) # The start of the stop codon on the original sequence
                
                if len(current_orf) >= min_aa_length + 1:
                    # Note: Start and End are swapped for reverse ORFs to reflect 5'->3' on the opposite strand
                    orfs.append({
                        "Protein": current_orf,
                        "Frame": f"Reverse Frame {frame+1}",
                        "Start": end_pos, 
                        "End": start_pos, 
                        "Length_AA": len(current_orf) - 1
                    })
                current_orf = ""
            
            elif in_orf:
                current_orf += aa
                
    # Sort by length
    orfs.sort(key=lambda x: x['Length_AA'], reverse=True)
    
    return {"Total_Length": len(seq), "ORFs": orfs}

def start_orf_search_thread():
    global origin_seq_entry
    seq = origin_seq_entry.get("1.0", tk.END).strip()
    raw_seq = "".join(line.strip().upper() for line in seq.splitlines() if not line.startswith('>'))
    
    if not raw_seq or (hasattr(origin_seq_entry,'placeholder_on') and origin_seq_entry.placeholder_on and seq.strip() == origin_seq_entry.placeholder_text):
        messagebox.showerror("Error", "Please load a file or enter a DNA sequence for ORF search.")
        return
        
    update_status_bar("Starting ORF search...", status_color='blue')
    threading.Thread(target=run_orf_search, args=(raw_seq,), daemon=True).start()

def run_orf_search(seq):
    try:
        results = find_orfs(seq)
        root.after(0, lambda: display_orf_results(results))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("ORF Error", f"An error occurred: {e}"))
        root.after(0, lambda: update_status_bar("ORF Search Error", status_color='red'))

def display_orf_results(results):
    global origin_result_output
    origin_result_output.configure(state="normal")
    origin_result_output.delete("1.0", tk.END)
    
    orfs = results['ORFs']
    output = f"--- ORF Search Results ---\n"
    output += f"Total Sequence Length: {results['Total_Length']} bases\n"
    output += f"Total ORFs found (Min 10 AA): {len(orfs)}\n\n"
    
    if orfs:
        best_orf = orfs[0]
        output += f"🥇 Longest ORF ({best_orf['Length_AA']} Amino Acids):\n"
        output += f" - Frame: {best_orf['Frame']}\n"
        output += f" - Position: {best_orf['Start']} to {best_orf['End']} (on DNA sequence)\n"
        
        # 🌟 Format the protein sequence to break lines for readability
        protein_seq = best_orf['Protein']
        formatted_protein = ""
        for i in range(0, len(protein_seq), 70):
            formatted_protein += protein_seq[i:i+70] + "\n"
            
        output += f" - Protein Sequence (Full):\n{formatted_protein}\n"
        
        output += "--- Top 5 ORFs Summary ---\n"
        for i, orf in enumerate(orfs[:5]):
            output += f" {i+1}. Length: {orf['Length_AA']} AA | Frame: {orf['Frame']} | Start: {orf['Start']}\n"
        
        output += "\n--- Next Step ---\n"
        output += "• Copy the longest protein sequence and search it in the 'Organism Search' tab or save it.\n"
        
    else:
        output += "No Open Reading Frames (ORFs) of 10+ amino acids found.\n"
        
    origin_result_output.insert(tk.END, output)
    origin_result_output.configure(state="disabled")

# ----------------- Tree Viewer Functions -----------------

def start_tree_plot_thread():
    global tree_input_entry
    newick_data = tree_input_entry.get("1.0", tk.END).strip()
    
    if not newick_data or (hasattr(tree_input_entry,'placeholder_on') and tree_input_entry.placeholder_on and newick_data.strip() == tree_input_entry.placeholder_text):
        messagebox.showerror("Error", "Please load or paste a Newick/Nexus sequence for tree plotting.")
        return
        
    update_status_bar("Starting tree plot...", status_color='blue')
    threading.Thread(target=run_tree_plot, args=(newick_data,), daemon=True).start()

def run_tree_plot(newick_data):
    try:
        # 1. Parse the tree
        if 'newick' in newick_data.lower() or newick_data.startswith('('):
            tree = Phylo.read(io.StringIO(newick_data), 'newick')
        else: # Try as Nexus
            tree = Phylo.read(io.StringIO(newick_data), 'nexus')
            
        # 2. Get tree info
        tree_info = f"--- Tree Information ---\n"
        tree_info += f"Number of Clades: {len(list(tree.find_clades()))}\n"
        tree_info += f"Number of Terminals (Leaves): {len(tree.get_terminals())}\n"
        tree_info += f"Rooted: {tree.rooted}\n"
        tree_info += f"Distance: {tree.total_branch_length():.4f}\n"
        tree_info += f"Terminals:\n"
        for terminal in tree.get_terminals()[:10]: # show max 10
            tree_info += f" - {terminal.name}\n"
        if len(tree.get_terminals()) > 10:
            tree_info += " - ...\n"
            
        # 3. Create the plot
        # Close previous figures to prevent memory leaks
        plt.close('all')
        fig = plt.figure(figsize=(8, 8), dpi=100)
        ax = fig.add_subplot(1, 1, 1)
        Phylo.draw(tree, axes=ax, show_confidence=False, do_show=False)
        ax.set_title("Phylogenetic Tree Visualization", fontsize=16)

        root.after(0, lambda: display_tree_results(fig, tree_info))
        root.after(0, lambda: update_status_bar("Tree Plot Complete", status_color='green'))
        
    except ImportError:
        root.after(0, lambda: messagebox.showerror("Tree Error", "The 'Biopython' library is not installed. Please install it to use the Tree Viewer."))
        root.after(0, lambda: update_status_bar("Tree Plot Error", status_color='red'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Tree Error", f"Failed to parse or plot tree: {e}"))
        root.after(0, lambda: update_status_bar("Tree Plot Error", status_color='red'))
        
def display_tree_results(fig, tree_info):
    global tree_canvas, tree_result_output, tree_frame_right
    
    # 1. Clear previous plot
    if tree_canvas:
        tree_canvas.get_tk_widget().destroy()
    
    # 2. Display Info
    tree_result_output.configure(state="normal")
    tree_result_output.delete("1.0", tk.END)
    tree_result_output.insert(tk.END, tree_info)
    tree_result_output.configure(state="disabled")

    # 3. Embed new plot
    tree_canvas = FigureCanvasTkAgg(fig, master=tree_frame_right)
    tree_canvas.draw()
    
    # Pack the canvas widget to fill the entire right frame
    tree_canvas.get_tk_widget().pack(side=tk.TOP, fill=tk.BOTH, expand=True)

# ----------------- UI Management Functions -----------------

def update_status_bar(message, status_color='gray'):
    """Updates the text and color of the status bar."""
    global status_bar
    if status_bar:
        status_bar.configure(text=f"Status: {message}", text_color=status_color)

def open_settings_window():
    """Opens a separate window for settings."""
    settings_win = ctk.CTkToplevel(root)
    settings_win.title("Settings ⚙️")
    # تم زيادة الحجم لاستيعاب قسم المعلومات الإضافي
    settings_win.geometry("300x380") 
    
    # تأكد من أن النافذة المنبثقة فوق الرئيسية
    settings_win.transient(root)
    settings_win.grab_set()

    def change_theme_command(new_theme):
        ctk.set_appearance_mode(new_theme)
        # 🌟 FIX 1: Re-configure TTK styles after CTk theme change
        configure_ttk_styles(root)
        
    # --- قسم مظهر الواجهة (Appearance) ---
    appearance_frame = ctk.CTkFrame(settings_win, corner_radius=10)
    appearance_frame.pack(padx=15, pady=(10, 5), fill="x")

    ctk.CTkLabel(appearance_frame, text="Appearance Mode:", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(10, 5))
    
    theme_var = tk.StringVar(value=ctk.get_appearance_mode())
    
    ctk.CTkRadioButton(appearance_frame, text="Light ☀️", variable=theme_var, value="Light", 
                        command=lambda: change_theme_command("Light")).pack(pady=5)
    ctk.CTkRadioButton(appearance_frame, text="Dark 🌙", variable=theme_var, value="Dark", 
                        command=lambda: change_theme_command("Dark")).pack(pady=5)
    
    ctk.CTkRadioButton(appearance_frame, text="System 🖥️", variable=theme_var, value="System", 
                        command=lambda: change_theme_command("System")).pack(pady=(5, 10))
    
    # --- قسم معلومات المؤسس والمطور ---
    info_frame = ctk.CTkFrame(settings_win, corner_radius=10)
    info_frame.pack(padx=15, pady=10, fill="x")

    ctk.CTkLabel(info_frame, text="BioKarmatics v1.0", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(10, 5))
    ctk.CTkLabel(info_frame, text="Developed by:", font=ctk.CTkFont(size=11)).pack(pady=2)

    # 🌟 التعديل المطلوب: تعيين اللون الأزرق للاسم 🌟
    ctk.CTkLabel(
        info_frame, 
        text="العامر حيدر كرار", 
        font=ctk.CTkFont(size=14, weight="bold"),
        text_color='#0078D4' # لون أزرق ساطع وواضح
    ).pack(pady=5)
    
    ctk.CTkLabel(info_frame, text="Biological Systems Engineering", font=ctk.CTkFont(size=10, slant="italic")).pack(pady=(2, 10))
    
    # إعادة تركيز النافذة لضمان أن التعديل يتم تطبيقه
    settings_win.focus_force()

def clear_all():
    """Clears all input and output fields in all tabs."""
    global sequence_cache, analysis_results_cache
    
    # Clear Analysis Tab
    if 'seq_entry' in globals():
        seq_entry.delete("1.0", tk.END)
        result_output.configure(state="normal")
        result_output.delete("1.0", tk.END)
        result_output.configure(state="disabled")
        add_placeholder(seq_entry, "Paste FASTA or Sequence Here, or click 'Open File 📂'")
        if 'analysis_tree' in globals() and analysis_tree:
            analysis_tree.delete(*analysis_tree.get_children())
            
    # Clear Translator Tab
    if 'translator_seq_entry' in globals():
        translator_seq_entry.delete("1.0", tk.END)
        translator_result_output.configure(state="normal")
        translator_result_output.delete("1.0", tk.END)
        translator_result_output.configure(state="disabled")
        add_placeholder(translator_seq_entry, "Paste DNA/RNA Sequence Here, or click 'Open File 📂'")
        
    # Clear ORF Tab
    if 'origin_seq_entry' in globals():
        origin_seq_entry.delete("1.0", tk.END)
        origin_result_output.configure(state="normal")
        origin_result_output.delete("1.0", tk.END)
        origin_result_output.configure(state="disabled")
        add_placeholder(origin_seq_entry, "Paste FASTA Sequence Here, or click 'Open File 📂'")
    
    # Clear Tree Viewer Tab
    if 'tree_input_entry' in globals():
        tree_input_entry.delete("1.0", tk.END)
        add_placeholder(tree_input_entry, "Paste Newick or other Tree format here, or click 'Open File 📂'")
        tree_result_output.configure(state="normal")
        tree_result_output.delete("1.0", tk.END)
        tree_result_output.configure(state="disabled")
        if tree_canvas:
            tree_canvas.get_tk_widget().destroy()
            tree_canvas = None
        plt.close('all')
        
    # Clear Organism Search Tab
    if 'organism_search_entry' in globals():
        organism_search_entry.delete(0, tk.END)
        if 'organism_results_tree' in globals() and organism_results_tree:
            organism_results_tree.delete(*organism_results_tree.get_children())
            
    # NEW: Primer Design Clearing
    if 'primer_sequence_textbox' in globals():
        primer_sequence_textbox.delete("1.0", tk.END)
        primer_results_text.configure(state="normal")
        primer_results_text.delete("1.0", tk.END)
        primer_results_text.configure(state="disabled")
        add_placeholder(primer_sequence_textbox, "Paste DNA Sequence Here for Primer Design, or click 'Open File 📂'")
        
    sequence_cache = ""
    analysis_results_cache = {}
    update_status_bar("All tabs cleared. Ready for new input.", status_color='#0078D4')

def start_save_thread(save_type):
    global analysis_results_cache
    if not analysis_results_cache:
        messagebox.showerror("Save Error", "No analysis results to save. Run an analysis first.")
        return
        
    update_status_bar(f"Preparing to save to {save_type}...", status_color='blue')
    
    if save_type == "Excel":
        threading.Thread(target=_save_to_excel_thread).start()
    elif save_type == "Word":
        threading.Thread(target=_save_to_word_thread).start()
    elif save_type == "PDF":
        threading.Thread(target=_save_to_pdf_thread).start()

def _save_to_excel_thread():
    global analysis_results_cache
    if not analysis_results_cache:
        return
        
    save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                             filetypes=[("Excel files", "*.xlsx")], 
                                             title="Save Analysis Results to Excel")
    if not save_path:
        root.after(0, lambda: update_status_bar("Save Cancelled", status_color='orange'))
        return
        
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Analysis Summary"
        
        # Summary Data
        ws.cell(row=1, column=1, value="Parameter").font = openpyxl.styles.Font(bold=True)
        ws.cell(row=1, column=2, value="Value").font = openpyxl.styles.Font(bold=True)
        
        row_num = 2
        
        summary_data = [
            ("Sequence Type", analysis_results_cache.get('seq_type', 'N/A')),
            ("Length (bases/residues)", analysis_results_cache.get('length', 'N/A')),
            ("AT Content (%)", f"{analysis_results_cache.get('at_content', 0):.2f}"),
            ("GC Content (%)", f"{analysis_results_cache.get('gc_content', 0):.2f}"),
            ("Codon Usage Bias (Entropy)", f"{analysis_results_cache.get('codon_bias', 0):.3f}"),
            ("Codon Adaptation Index (CAI)", analysis_results_cache.get('cai', 'N/A')),
        ]
        
        for param, value in summary_data:
            ws.cell(row=row_num, column=1, value=param)
            ws.cell(row=row_num, column=2, value=value)
            row_num += 1
            
        row_num += 1 # Spacer
        
        # Amino Acid Composition
        if analysis_results_cache.get('amino_percent_list'):
            ws.cell(row=row_num, column=1, value="Amino Acid Composition").font = openpyxl.styles.Font(bold=True)
            row_num += 1
            ws.cell(row=row_num, column=1, value="Amino Acid").font = openpyxl.styles.Font(bold=True)
            ws.cell(row=row_num, column=2, value="Percentage (%)").font = openpyxl.styles.Font(bold=True)
            ws.cell(row=row_num, column=3, value="Count").font = openpyxl.styles.Font(bold=True)
            row_num += 1
            
            for amino, percent, count in analysis_results_cache['amino_percent_list']:
                ws.cell(row=row_num, column=1, value=amino)
                ws.cell(row=row_num, column=2, value=percent)
                ws.cell(row=row_num, column=3, value=count)
                row_num += 1
                
        # Auto-adjust column width
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter # Get the column letter
            for cell in col:
                try: # Necessary to avoid error on empty cells
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws.column_dimensions[column].width = adjusted_width
            
        wb.save(save_path)
        root.after(0, lambda: messagebox.showinfo("Save Success", f"Successfully saved results to: {save_path}"))
        root.after(0, lambda: update_status_bar(f"Saved to Excel: {save_path}", status_color='green'))
        
    except ImportError:
        root.after(0, lambda: messagebox.showerror("Save Error", "The 'openpyxl' library is not installed. Please install it to save to Excel."))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Save Error", f"Failed to save to Excel: {e}"))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))

def _save_to_word_thread():
    global analysis_results_cache
    if not analysis_results_cache:
        return
        
    save_path = filedialog.asksaveasfilename(defaultextension=".docx", 
                                             filetypes=[("Word documents", "*.docx")], 
                                             title="Save Analysis Results to Word")
    if not save_path:
        root.after(0, lambda: update_status_bar("Save Cancelled", status_color='orange'))
        return
        
    try:
        if not DOCX_AVAILABLE:
            raise ImportError("python-docx library not found.")
            
        doc = Document()
        
        # Title
        heading = doc.add_heading(level=0)
        run = heading.add_run('BioKarmatics Professional - Sequence Analysis Results')
        run.font.size = Pt(24)
        run.bold = True
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph() # Spacer
        
        # 1. Summary
        doc.add_heading('1. Analysis Summary', level=1)
        summary_data = [
            ("Sequence Type", analysis_results_cache.get('seq_type', 'N/A')),
            ("Length (bases/residues)", analysis_results_cache.get('length', 'N/A')),
            ("AT Content (%)", f"{analysis_results_cache.get('at_content', 0):.2f}"),
            ("GC Content (%)", f"{analysis_results_cache.get('gc_content', 0):.2f}"),
            ("Codon Usage Bias (Entropy)", f"{analysis_results_cache.get('codon_bias', 0):.3f}"),
            ("Codon Adaptation Index (CAI)", analysis_results_cache.get('cai', 'N/A')),
        ]
        
        table = doc.add_table(rows=1, cols=2, style='Light Grid')
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Parameter'
        hdr_cells[1].text = 'Value'
        
        for param, value in summary_data:
            row_cells = table.add_row().cells
            row_cells[0].text = param
            row_cells[1].text = str(value)
            
        doc.add_paragraph() # Spacer
        
        # 2. Amino Acid Composition
        if analysis_results_cache.get('amino_percent_list'):
            doc.add_heading('2. Amino Acid Composition (All Frames)', level=1)
            
            aa_data = [("Amino Acid", "Percentage (%)", "Count")]
            for amino, percent, count in analysis_results_cache.get('amino_percent_list', []):
                aa_data.append([amino, percent, str(count)])
                
            table_aa = doc.add_table(rows=len(aa_data), cols=3, style='Light Grid')
            
            for i, row in enumerate(aa_data):
                for j, cell_text in enumerate(row):
                    table_aa.cell(i, j).text = cell_text
                    if i == 0: # Header row
                        table_aa.cell(i, j).paragraphs[0].runs[0].bold = True
                        
        doc.save(save_path)
        
        root.after(0, lambda: messagebox.showinfo("Save Success", f"Successfully saved results to: {save_path}"))
        root.after(0, lambda: update_status_bar(f"Saved to Word: {save_path}", status_color='green'))
        
    except ImportError:
        root.after(0, lambda: messagebox.showerror("Save Error", "The 'python-docx' library is not installed. Please install it to save to Word."))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Save Error", f"Failed to save to Word: {e}"))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))

def _save_to_pdf_thread():
    global analysis_results_cache
    if not analysis_results_cache:
        return
        
    save_path = filedialog.asksaveasfilename(defaultextension=".pdf", 
                                             filetypes=[("PDF files", "*.pdf")], 
                                             title="Save Analysis Results to PDF")
    if not save_path:
        root.after(0, lambda: update_status_bar("Save Cancelled", status_color='orange'))
        return
        
    try:
        if not PDF_AVAILABLE:
            raise ImportError("reportlab library not found.")
            
        # Register a basic Arabic font (e.g., Arial or Times New Roman, which are often used as fallbacks)
        try:
            pdfmetrics.registerFont(TTFont('ArabicFont', 'arial.ttf')) # Requires arial.ttf to be available
        except Exception:
            # Fallback to standard
            pass
            
        doc = SimpleDocTemplate(save_path, pagesize=letter)
        styles = getSampleStyleSheet()
        elements = []
        
        # Set default font style for Arabic (if registered)
        p_style = styles['Normal']
        p_style.fontName = 'Helvetica' # Using a standard font if ArabicFont fails
        
        # Title
        title_style = styles['Heading1']
        title_style.alignment = 1 # Center
        elements.append(Paragraph("BioKarmatics Professional - Sequence Analysis Results", title_style))
        elements.append(Spacer(1, 0.2*Inches))
        
        # 1. Summary
        elements.append(Paragraph("1. Analysis Summary", styles['Heading2']))
        
        summary_data = [
            ["Parameter", "Value"]
        ]
        summary_data.extend([
            ("Sequence Type", analysis_results_cache.get('seq_type', 'N/A')),
            ("Length (bases/residues)", analysis_results_cache.get('length', 'N/A')),
            ("AT Content (%)", f"{analysis_results_cache.get('at_content', 0):.2f}"),
            ("GC Content (%)", f"{analysis_results_cache.get('gc_content', 0):.2f}"),
            ("Codon Usage Bias (Entropy)", f"{analysis_results_cache.get('codon_bias', 0):.3f}"),
            ("Codon Adaptation Index (CAI)", analysis_results_cache.get('cai', 'N/A')),
        ])
        
        t=Table(summary_data)
        t.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.grey),
            ('GRID', (0,0), (-1,-1), 1, colors.black)
        ]))
        elements.append(t)
        elements.append(Spacer(1, 0.2*Inches))
        
        # 2. Amino Acid Composition
        if analysis_results_cache.get('amino_percent_list'):
            elements.append(Paragraph("2. Amino Acid Composition (All Frames)", styles['Heading2']))
            
            aa_data = [["Amino Acid", "Percentage (%)", "Count"]]
            for amino, percent, count in analysis_results_cache.get('amino_percent_list', []):
                aa_data.append([amino, percent, str(count)])
                
            t=Table(aa_data)
            t.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.grey),
                ('GRID', (0,0), (-1,-1), 1, colors.black)
            ]))
            elements.append(t)
            elements.append(Spacer(1, 0.1*Inches))

        doc.build(elements)
        
        root.after(0, lambda: messagebox.showinfo("Save Success", f"Successfully saved results to: {save_path}"))
        root.after(0, lambda: update_status_bar(f"Saved to PDF: {save_path}", status_color='green'))
        
    except ImportError:
        root.after(0, lambda: messagebox.showerror("Save Error", "The 'reportlab' library is not installed. Please install it to save to PDF."))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Save Error", f"Failed to save to PDF: {e}"))
        root.after(0, lambda: update_status_bar("Save Error", status_color='red'))

# ----------------- Organism Search -----------------
def update_filter_comboboxes(event=None): # This command is bound to organism_type_combo
    # 🌟 FIX 4: Ensure global scope is used for Combobox variables
    global organism_target_combo, organism_status_combo, organism_family_combo, organism_type_var
    
    selected_type = organism_type_var.get()
    
    # Get options from the global data structure
    target_options = FILTER_DATA.get(selected_type, {}).get("Target", ["All Systems"])
    status_options = FILTER_DATA.get(selected_type, {}).get("Status", ["All Status"])
    family_options = FILTER_DATA.get(selected_type, {}).get("Family", ["All Families"])
    
    # Update values for each Combobox
    organism_target_combo.configure(values=target_options)
    organism_status_combo.configure(values=status_options)
    organism_family_combo.configure(values=family_options)
    
    # Set the displayed value to the first element (e.g., "All Systems")
    organism_target_combo.set(target_options[0])
    organism_status_combo.set(status_options[0])
    organism_family_combo.set(family_options[0])
    
    # Clear previous results when type changes
    global organism_results_tree
    if organism_results_tree:
        organism_results_tree.delete(*organism_results_tree.get_children())
        
    update_status_bar(f"Filters updated for: {selected_type}", status_color='gray')

# ... (rest of the search functions are omitted for brevity as they were not requested to be fixed) ...
def search_ncbi(query, db="nuccore", retmax=20):
    # Base URL for NCBI ESearch
    esearch_base = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"
    
    # 1. Search for IDs
    esearch_params = {
        'db': db,
        'term': query,
        'retmode': 'json',
        'retmax': retmax 
    }
    
    # Set a timeout for the request
    try:
        response = requests.get(esearch_base, params=esearch_params, timeout=15)
        response.raise_for_status() # Raise HTTPError for bad responses (4xx or 5xx)
        search_data = response.json()
        
        id_list = search_data.get('esearchresult', {}).get('idlist', [])
        count = search_data.get('esearchresult', {}).get('count', 0)
        
        if not id_list:
            return {"Count": 0, "Results": []}
            
        # 2. Fetch records using EFetch
        efetch_base = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi"
        id_string = ",".join(id_list)
        
        efetch_params = {
            'db': db,
            'id': id_string,
            'retmode': 'xml', # Fetch as XML for easy parsing
        }
        
        # Determine the sequence tag based on DB type
        if db == "nuccore":
            seq_set_tag = 'GBSet'
            seq_tag = 'GBSeq'
        elif db == "protein":
            seq_set_tag = 'Bioseq-set' # Protein often returns Bioseq-set or TSeqSet
            seq_tag = 'GBSeq' # We'll try to parse GBSeq elements if possible, or fall back to protein-specific tags.

        # Fetch the detailed records
        response_fetch = requests.get(efetch_base, params=efetch_params, timeout=15)
        response_fetch.raise_for_status()
        xml_data = response_fetch.text
        
        # Parse XML
        root_xml = ET.fromstring(xml_data)
        
        results = []
        
        if db == "nuccore":
            for record in root_xml.findall(f'.//{seq_tag}'):
                accession = record.findtext('./GBSeq_accession-version')
                title = record.findtext('./GBSeq_definition')
                organism = record.findtext('./GBSeq_organism')
                length = record.findtext('./GBSeq_length')
                
                if accession:
                    results.append({
                        "Accession": accession,
                        "Title": title if title else "N/A",
                        "Organism": organism if organism else "N/A",
                        "Length": length if length else "N/A",
                        "DB": "Nucleotide"
                    })
        elif db == "protein":
            # For protein, try to parse both GBSeq and general definitions
            for record in root_xml.findall('.//GBSeq'): # Try GBSeq first
                accession = record.findtext('./GBSeq_accession-version')
                title = record.findtext('./GBSeq_definition')
                organism = record.findtext('./GBSeq_organism')
                length = record.findtext('./GBSeq_length') # Protein length
                
                if accession:
                    results.append({
                        "Accession": accession,
                        "Title": title if title else "N/A",
                        "Organism": organism if organism else "N/A",
                        "Length": length if length else "N/A",
                        "DB": "Protein"
                    })
        
        return {"Count": count, "Results": results}
    
    except requests.exceptions.Timeout:
        return {"Error": "NCBI search timed out. Please try again later."}
    except requests.exceptions.RequestException as e:
        return {"Error": f"NCBI search failed: Check your internet connection or URL/parameters. Details: {e}"}
    except Exception as e:
        return {"Error": f"XML Parsing or Fetching failed: {e}"}

def start_organism_search_thread(search_mode):
    global organism_search_entry, organism_type_var, organism_target_var, organism_status_var, organism_family_var, organism_results_tree
    
    search_term = organism_search_entry.get().strip()
    
    if not search_term:
        messagebox.showerror("Error", "Please enter a search term.")
        return
        
    # Construct the query based on selected filters (if not generic search)
    if search_mode == "Filtered":
        org_type = organism_type_var.get()
        target = organism_target_var.get()
        status = organism_status_var.get()
        family = organism_family_var.get()
        
        query_parts = [search_term]
        
        if org_type != "All":
            query_parts.append(f'"{org_type}"[Organism]')
            
        if target != "All Systems" and target != "All Hosts" and target != "All Types":
            query_parts.append(f'"{target}"[Title/Definition]')
            
        if status != "All Status":
            query_parts.append(f'"{status}"[Title/Definition]')
            
        if family != "All Families":
            query_parts.append(f'"{family}"[Title/Definition]')
            
        ncbi_query = " AND ".join(query_parts)
    else:
        ncbi_query = search_term

    # Determine the database (simplified logic)
    db_to_use = "nuccore" 
    if organism_type_var.get() == "Protein" or organism_type_var.get() == "Enzyme":
        db_to_use = "protein"

    update_status_bar(f"Searching NCBI ({db_to_use}): {ncbi_query}...", status_color='blue')
    threading.Thread(target=run_organism_search, args=(ncbi_query, db_to_use), daemon=True).start()

def run_organism_search(query, db):
    try:
        results = search_ncbi(query, db=db, retmax=50) # Increased retmax for better results display
        root.after(0, lambda: display_organism_results(results))
        root.after(0, lambda: update_status_bar("Search Complete", status_color='green'))
    except Exception as e:
        root.after(0, lambda: messagebox.showerror("Search Error", f"An error occurred: {e}"))
        root.after(0, lambda: update_status_bar("Search Error", status_color='red'))

def display_organism_results(results):
    global organism_results_tree
    
    # Clear previous results
    for row in organism_results_tree.get_children():
        organism_results_tree.delete(row)

    if "Error" in results:
        messagebox.showerror("Search Error", results['Error'])
        return

    count = results.get("Count", 0)
    
    if count == 0:
        organism_results_tree.insert("", tk.END, values=("N/A", "N/A", "No results found for your query.", "N/A", "N/A"))
        return
        
    for record in results['Results']:
        organism_results_tree.insert("", tk.END, values=(
            record['DB'],
            record['Accession'],
            record['Title'],
            record['Organism'],
            record['Length']
        ))
    
    update_status_bar(f"Search found {count} total records. Displaying {len(results['Results'])}.", status_color='green')

# ----------------- UI Implementation) -----------------
def create_control_bar():
    global theme_toggle_button, status_bar
    
    # Top control bar
    control_bar = ctk.CTkFrame(root, corner_radius=0, height=50)
    control_bar.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 0))

    # Title Label
    # Use slant="italic" to fix the issue if italic is desired for the welcome text.
    ctk.CTkLabel(control_bar, 
                 text="BioKarmatics Professional: The Global Biological Analysis Platform", 
                 font=ctk.CTkFont(size=18, weight="bold", family="Arial", slant="italic"), 
                 text_color="#108700" # A dark green color
                 ).pack(side=tk.LEFT, padx=10)

    # زر الإعدادات
    theme_toggle_button = ctk.CTkButton(control_bar, text="⚙️ Settings", command=open_settings_window)
    theme_toggle_button.pack(side=tk.RIGHT, padx=5)
    
    ctk.CTkButton(control_bar, text="🗑️ Clear All Tabs", command=clear_all).pack(side=tk.RIGHT, padx=5)

    # Status Bar (placed below the main notebook/tabs)
    status_bar = ctk.CTkLabel(root, text="Status: Ready", anchor=tk.W, font=ctk.CTkFont(size=11))
    status_bar.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(0, 5))


def create_analysis_tab(notebook):
    global seq_entry, result_output, analysis_func_var, seq_type_var, analysis_tree
    
    tab_name = '📊 Sequence Analysis'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)

    # 🌟 FIX 3: Main frame must fill and expand the tab
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    # Split Frame for side-by-side layout
    split_frame = ctk.CTkFrame(main_frame, corner_radius=0, fg_color="transparent")
    split_frame.pack(fill=tk.BOTH, expand=True, pady=0)

    # Left Panel: Input/Controls
    left_frame = ctk.CTkFrame(split_frame, corner_radius=10, width=400)
    left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=0)
    left_frame.pack_propagate(False)

    # Right Panel: Results
    right_frame = ctk.CTkFrame(split_frame, corner_radius=10)
    # 🌟 FIX 2 & 3: Right frame must fill and expand
    right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=0) 

    # --- Left Frame (Input/Controls) ---
    
    # 1. Input Sequence (CTkTextbox)
    ctk.CTkLabel(left_frame, text="1. Paste Sequence (FASTA/Raw):", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    seq_entry = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=15, font=("Segoe UI", 12), activate_scrollbars=True)
    seq_entry.pack(fill=tk.X, padx=10)
    setup_right_click_menu(seq_entry)
    add_placeholder(seq_entry, "Paste FASTA or Sequence Here, or click 'Open File 📂'")
    
    # 2. Controls Frame
    control_frame = ctk.CTkFrame(left_frame, corner_radius=5)
    control_frame.pack(fill=tk.X, padx=10, pady=10)
    
    # Sequence Type
    ctk.CTkLabel(control_frame, text="Sequence Type:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(5, 5), padx=10, anchor=tk.W)
    seq_type_var = tk.StringVar(value="DNA")
    ctk.CTkSegmentedButton(control_frame, variable=seq_type_var, values=["DNA", "RNA", "Protein"]).pack(fill=tk.X, padx=10)
    
    # Function Selection
    ctk.CTkLabel(control_frame, text="Function:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    analysis_func_var = tk.StringVar(value="Full Analysis")
    ctk.CTkComboBox(control_frame, variable=analysis_func_var, values=["Full Analysis", "GC Content Only", "Amino Acid Comp."]).pack(fill=tk.X, padx=10)
    
    # Run Button
    ctk.CTkButton(left_frame, text="▶️ Run Analysis", command=start_analysis_thread, fg_color="#00A86B", hover_color="#008050").pack(fill=tk.X, pady=(5, 10), padx=10)
    
    ctk.CTkButton(left_frame, text="📂 Open File", command=read_file).pack(fill=tk.X, pady=5, padx=10)

    # --- Right Frame (Results) ---

    # 1. Summary Textbox Frame (Fixed Height)
    summary_container = ctk.CTkFrame(right_frame, fg_color="transparent", height=150) # Gives a fixed height to the summary box
    summary_container.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 5))
    summary_container.pack_propagate(False)
    
    ctk.CTkLabel(summary_container, text="Analysis Summary:", font=ctk.CTkFont(size=11, weight="bold")).pack(side=tk.TOP, anchor=tk.W, padx=5, pady=(0, 5))
    
    # 2. Analysis Summary CTkTextbox (Now fills its parent container)
    result_output = ctk.CTkTextbox(summary_container, wrap="word", state="disabled")
    # 🌟 FIX 2: Fill BOTH and EXPAND within its parent frame (summary_container)
    result_output.pack(fill=tk.BOTH, expand=True, padx=5, pady=0) 

    # 3. Treeview Frame (Takes the rest of the space)
    treeview_container = ctk.CTkFrame(right_frame, fg_color="transparent")
    # 🌟 FIX 2: Fill BOTH and EXPAND the container vertically
    treeview_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 0)) 
    
    ctk.CTkLabel(treeview_container, text="Detailed Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(side=tk.TOP, anchor=tk.W, pady=(5, 5))

    # Treeview for results (using ttk as CTk doesn't provide one)
    analysis_tree = ttk.Treeview(treeview_container, selectmode='browse')
    
    # Note: The global style configuration is now applied by configure_ttk_styles(root)
    # The redundant style code is removed from here.

    analysis_tree['show'] = 'headings'
    analysis_tree['columns'] = ("Parameter", "Value", "Notes")
    analysis_tree.heading("Parameter", text="Parameter", anchor=tk.W)
    analysis_tree.heading("Value", text="Value", anchor=tk.W)
    analysis_tree.heading("Notes", text="Notes", anchor=tk.W)
    analysis_tree.column("Parameter", width=200, stretch=tk.NO)
    analysis_tree.column("Value", width=150, stretch=tk.NO)
    analysis_tree.column("Notes", stretch=tk.YES)
    
    # 🌟 FIX 2: Treeview must fill and expand its parent container
    analysis_tree.pack(fill=tk.BOTH, expand=True, padx=0, pady=0) 

    # Save Buttons (below results)
    save_frame = ctk.CTkFrame(right_frame, fg_color="transparent")
    save_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(10, 10))
    ctk.CTkLabel(save_frame, text="Save Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(side=tk.LEFT, padx=(0, 10))
    
    ctk.CTkButton(save_frame, text="💾 Save to Excel (XLSX)", command=lambda: start_save_thread("Excel")).pack(side=tk.LEFT, padx=5)
    ctk.CTkButton(save_frame, text="💾 Save to Word (DOCX)", command=lambda: start_save_thread("Word")).pack(side=tk.LEFT, padx=5)
    ctk.CTkButton(save_frame, text="💾 Save to PDF (PDF)", command=lambda: start_save_thread("PDF")).pack(side=tk.LEFT, padx=5)


def create_translator_tab(notebook):
    global translator_seq_entry, translator_result_output, translator_type_var
    tab_name = '🧬 Translator'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)
    
    # 🌟 FIX 3: Main frame must fill and expand the tab
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    # Split Frame for side-by-side layout
    split_frame = ctk.CTkFrame(main_frame, corner_radius=0, fg_color="transparent")
    split_frame.pack(fill=tk.BOTH, expand=True, pady=0)

    # Left Panel: Input/Controls (Fixed width)
    left_frame = ctk.CTkFrame(split_frame, corner_radius=10, width=400)
    left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=0)
    left_frame.pack_propagate(False)

    # Right Panel: Results
    right_frame = ctk.CTkFrame(split_frame, corner_radius=10)
    right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=0) 

    # --- Left Frame (Input/Controls) ---
    ctk.CTkLabel(left_frame, text="1. Paste DNA/RNA Sequence:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    translator_seq_entry = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=15, font=("Segoe UI", 12), activate_scrollbars=True)
    translator_seq_entry.pack(fill=tk.X, padx=10)
    setup_right_click_menu(translator_seq_entry)
    add_placeholder(translator_seq_entry, "Paste DNA/RNA Sequence Here, or click 'Open File 📂'")
    
    # Translation Type
    ctk.CTkLabel(left_frame, text="2. Translation Type:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    translator_type_var = tk.StringVar(value="DNA/RNA -> Protein (Frame 1)")
    ctk.CTkComboBox(left_frame, variable=translator_type_var, 
                   values=["DNA/RNA -> Protein (Frame 1)", 
                           "DNA/RNA -> Protein (Frame 2)", 
                           "DNA/RNA -> Protein (Frame 3)",
                           "DNA/RNA -> Reverse Complement"]).pack(fill=tk.X, padx=10)

    # Buttons
    ctk.CTkButton(left_frame, text="▶️ Translate", command=start_translation_thread, fg_color="#00A86B", hover_color="#008050").pack(fill=tk.X, pady=(10, 5), padx=10)
    ctk.CTkButton(left_frame, text="📂 Open File", command=read_file).pack(fill=tk.X, pady=5, padx=10)

    # --- Right Frame (Results) ---
    ctk.CTkLabel(right_frame, text="Translation Output:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    
    translator_result_output = ctk.CTkTextbox(right_frame, wrap=tk.WORD, state="disabled", font=("Courier", 12))
    # Fill BOTH and EXPAND
    translator_result_output.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10)) 
    setup_right_click_menu(translator_result_output)


def create_search_tab(notebook):
    global organism_search_entry, organism_type_var, organism_target_var, organism_status_var, organism_family_var, organism_results_tree
    
    # 🌟 التصحيح 🌟: إضافة عناصر الـ Combobox نفسها كـ global
    global organism_target_combo, organism_status_combo, organism_family_combo
    
    tab_name = '🔍 Organism Search'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)
    
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    # Search Bar
    search_frame = ctk.CTkFrame(main_frame, corner_radius=10)
    search_frame.pack(fill=tk.X, padx=0, pady=(0, 10))
    
    organism_search_entry = ctk.CTkEntry(search_frame, placeholder_text="Enter Search Term (e.g., E. coli, Hemagglutinin protein, COVID-19)", font=ctk.CTkFont(size=14))
    organism_search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=10, pady=10)
    setup_right_click_menu(organism_search_entry)
    
    ctk.CTkButton(search_frame, text="🔍 Quick Search (NCBI)", 
                  command=lambda: start_organism_search_thread("Quick")).pack(side=tk.RIGHT, padx=(0, 10), pady=10)

    # Filter Bar
    filter_frame = ctk.CTkFrame(main_frame, corner_radius=10)
    filter_frame.pack(fill=tk.X, padx=0, pady=10)
    
    # Type Filter
    ctk.CTkLabel(filter_frame, text="Type:", font=ctk.CTkFont(size=11)).pack(side=tk.LEFT, padx=(10, 5), pady=10)
    organism_type_var = tk.StringVar(value=organism_types[0])
    organism_type_combo = ctk.CTkComboBox(filter_frame, variable=organism_type_var, 
                                          values=organism_types, width=100, 
                                          command=update_filter_comboboxes)
    organism_type_combo.pack(side=tk.LEFT, padx=5, pady=10)
    
    # Target Filter
    ctk.CTkLabel(filter_frame, text="Target:", font=ctk.CTkFont(size=11)).pack(side=tk.LEFT, padx=(10, 5), pady=10)
    organism_target_var = tk.StringVar(value=FILTER_DATA["All"]["Target"][0])
    organism_target_combo = ctk.CTkComboBox(filter_frame, variable=organism_target_var, 
                                            values=FILTER_DATA["All"]["Target"], width=120)
    organism_target_combo.pack(side=tk.LEFT, padx=5, pady=10)
    
    # Status Filter
    ctk.CTkLabel(filter_frame, text="Status:", font=ctk.CTkFont(size=11)).pack(side=tk.LEFT, padx=(10, 5), pady=10)
    organism_status_var = tk.StringVar(value=FILTER_DATA["All"]["Status"][0])
    organism_status_combo = ctk.CTkComboBox(filter_frame, variable=organism_status_var, 
                                            values=FILTER_DATA["All"]["Status"], width=120)
    organism_status_combo.pack(side=tk.LEFT, padx=5, pady=10)

    # Family Filter
    ctk.CTkLabel(filter_frame, text="Family:", font=ctk.CTkFont(size=11)).pack(side=tk.LEFT, padx=(10, 5), pady=10)
    organism_family_var = tk.StringVar(value=FILTER_DATA["All"]["Family"][0])
    organism_family_combo = ctk.CTkComboBox(filter_frame, variable=organism_family_var, 
                                            values=FILTER_DATA["All"]["Family"], width=150)
    organism_family_combo.pack(side=tk.LEFT, padx=5, pady=10)
    
    # 🌟 تم نقل الاستدعاء إلى هنا ليأتي بعد إنشاء جميع الـ Comboboxes 🌟
    update_filter_comboboxes(event=None)

    ctk.CTkButton(filter_frame, text="🔬 Filtered Search", 
                  command=lambda: start_organism_search_thread("Filtered")).pack(side=tk.RIGHT, padx=(0, 10), pady=10)

    # Results Area (Treeview)
    ctk.CTkLabel(main_frame, text="Search Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=0, anchor=tk.W)

    # Container for Treeview (to ensure it expands)
    treeview_container = ctk.CTkFrame(main_frame, fg_color="transparent")
    treeview_container.pack(fill=tk.BOTH, expand=True, padx=0, pady=(0, 10))

    # Treeview for results
    organism_results_tree = ttk.Treeview(treeview_container, selectmode='browse')

    organism_results_tree['show'] = 'headings'
    organism_results_tree['columns'] = ("DB", "Accession", "Title", "Organism", "Length")
    organism_results_tree.heading("DB", text="Database", anchor=tk.W)
    organism_results_tree.heading("Accession", text="Accession", anchor=tk.W)
    organism_results_tree.heading("Title", text="Title/Definition", anchor=tk.W)
    organism_results_tree.heading("Organism", text="Organism", anchor=tk.W)
    organism_results_tree.heading("Length", text="Length", anchor=tk.W)
    organism_results_tree.column("DB", width=100, stretch=tk.NO)
    organism_results_tree.column("Accession", width=150, stretch=tk.NO)
    organism_results_tree.column("Title", width=350, stretch=tk.YES)
    organism_results_tree.column("Organism", width=200, stretch=tk.NO)
    organism_results_tree.column("Length", width=100, stretch=tk.NO)
    
    organism_results_tree.pack(fill=tk.BOTH, expand=True, padx=0, pady=0)
    

    # -------------------------------------------------------------

    ctk.CTkButton(filter_frame, text="🔬 Filtered Search", 
                  command=lambda: start_organism_search_thread("Filtered")).pack(side=tk.RIGHT, padx=(0, 10), pady=10)

    # Results Area (Treeview)
    ctk.CTkLabel(main_frame, text="Search Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=0, anchor=tk.W)

    # Container for Treeview (to ensure it expands)
    treeview_container = ctk.CTkFrame(main_frame, fg_color="transparent")
    # 🌟 FIX 3: Treeview container must fill and expand the rest of the main frame
    treeview_container.pack(fill=tk.BOTH, expand=True, padx=0, pady=(0, 10))

def new_func():
    update_filter_comboboxes(event=None)


def create_origin_tab(notebook):
    global origin_seq_entry, origin_result_output
    tab_name = '🧬 Origin Search'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)

    # 🌟 FIX 3: Main frame must fill and expand the tab
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    # Split Frame for side-by-side layout
    split_frame = ctk.CTkFrame(main_frame, corner_radius=0, fg_color="transparent")
    split_frame.pack(fill=tk.BOTH, expand=True, pady=0)

    # Left Panel: Input/Controls (Fixed width)
    left_frame = ctk.CTkFrame(split_frame, corner_radius=10, width=400)
    left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=0)
    left_frame.pack_propagate(False)

    # Right Panel: Results
    right_frame = ctk.CTkFrame(split_frame, corner_radius=10)
    right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=0) 

    # --- Left Frame (Input/Controls) ---
    ctk.CTkLabel(left_frame, text="1. Paste Template DNA Sequence:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    origin_seq_entry = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=15, font=("Segoe UI", 12), activate_scrollbars=True)
    origin_seq_entry.pack(fill=tk.X, padx=10)
    setup_right_click_menu(origin_seq_entry)
    add_placeholder(origin_seq_entry, "Paste FASTA Sequence Here, or click 'Open File 📂'")
    
    ctk.CTkLabel(left_frame, text="Min Amino Acids in ORF: 10", font=ctk.CTkFont(size=11)).pack(pady=(10, 5), padx=10, anchor=tk.W)

    # Buttons
    ctk.CTkButton(left_frame, text="▶️ Find ORFs", command=start_orf_search_thread, fg_color="#00A86B", hover_color="#008050").pack(fill=tk.X, pady=(10, 5), padx=10)
    ctk.CTkButton(left_frame, text="📂 Open File", command=read_file).pack(fill=tk.X, pady=5, padx=10)

    # --- Right Frame (Results) ---
    ctk.CTkLabel(right_frame, text="ORF Search Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    
    origin_result_output = ctk.CTkTextbox(right_frame, wrap=tk.WORD, state="disabled", font=("Courier", 12))
    # Fill BOTH and EXPAND
    origin_result_output.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10)) 
    setup_right_click_menu(origin_result_output)


def create_tree_tab(notebook):
    global tree_input_entry, tree_result_output, tree_frame_right
    tab_name = '🌲 Tree Viewer'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)

    # 🌟 FIX 3: Main frame must fill and expand the tab
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    # Split Frame for side-by-side layout
    split_frame = ctk.CTkFrame(main_frame, corner_radius=0, fg_color="transparent")
    split_frame.pack(fill=tk.BOTH, expand=True, pady=0)

    # Left Panel: Input/Controls (Fixed width)
    left_frame = ctk.CTkFrame(split_frame, corner_radius=10, width=400)
    left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=0)
    left_frame.pack_propagate(False)

    # Right Panel: Results & Plot
    tree_frame_right = ctk.CTkFrame(split_frame, corner_radius=10)
    tree_frame_right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=0) 

    # --- Left Frame (Input/Controls) ---
    ctk.CTkLabel(left_frame, text="1. Paste Newick/Nexus Data:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    tree_input_entry = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=15, font=("Segoe UI", 12), activate_scrollbars=True)
    tree_input_entry.pack(fill=tk.X, padx=10)
    setup_right_click_menu(tree_input_entry)
    add_placeholder(tree_input_entry, "Paste Newick or other Tree format here, or click 'Open File 📂'")
    
    ctk.CTkLabel(left_frame, text="Tree Information:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    tree_result_output = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=10, state="disabled", font=("Courier", 12))
    tree_result_output.pack(fill=tk.X, padx=10)
    
    # Buttons
    ctk.CTkButton(left_frame, text="▶️ Plot Tree", command=start_tree_plot_thread, fg_color="#00A86B", hover_color="#008050").pack(fill=tk.X, pady=(10, 5), padx=10)
    ctk.CTkButton(left_frame, text="📂 Open File", command=read_file).pack(fill=tk.X, pady=5, padx=10)
    ctk.CTkButton(left_frame, text="🗑️ Clear Tree Tab", command=clear_all).pack(fill=tk.X, pady=5, padx=10)

    # --- Right Panel: Plot is handled dynamically in display_tree_results (tree_frame_right) ---
    ctk.CTkLabel(tree_frame_right, text="Phylogenetic Plot:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    # The plot itself will be inserted here


def create_primer_design_tab(notebook):
    global primer_sequence_textbox, primer_results_text, primer_tm_var, primer_len_min_var, primer_len_max_var
    
    tab_name = '🔬 Primer Design'
    notebook.add(tab_name)
    tab = notebook.tab(tab_name)
    
    # 🌟 FIX 3: Main frame must fill and expand the tab
    main_frame = ctk.CTkFrame(tab, fg_color="transparent")
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    # Split Frame for side-by-side layout
    split_frame = ctk.CTkFrame(main_frame, corner_radius=0, fg_color="transparent")
    split_frame.pack(fill=tk.BOTH, expand=True, pady=0)

    # Left Panel: Input/Controls (Fixed width)
    left_frame = ctk.CTkFrame(split_frame, corner_radius=10, width=400)
    left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=0)
    left_frame.pack_propagate(False)

    # Right Panel: Results
    right_frame = ctk.CTkFrame(split_frame, corner_radius=10)
    right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=0) 

    # --- Left Frame (Input/Controls) ---
    
    # 1. Input Sequence (CTkTextbox)
    ctk.CTkLabel(left_frame, text="1. Template DNA Sequence:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    primer_sequence_textbox = ctk.CTkTextbox(left_frame, wrap=tk.WORD, height=15, font=("Segoe UI", 12), activate_scrollbars=True)
    primer_sequence_textbox.pack(fill=tk.X, padx=10)
    setup_right_click_menu(primer_sequence_textbox)
    add_placeholder(primer_sequence_textbox, "Paste DNA Sequence Here for Primer Design, or click 'Open File 📂'")
    
    # Parameters Frame
    param_frame = ctk.CTkFrame(left_frame, corner_radius=5)
    param_frame.pack(fill=tk.X, padx=10, pady=10)
    
    # Target Tm
    tm_label_frame = ctk.CTkFrame(param_frame, fg_color="transparent")
    tm_label_frame.pack(fill=tk.X, padx=10, pady=(5, 0))
    ctk.CTkLabel(tm_label_frame, text="Target Tm (°C):", font=ctk.CTkFont(size=11, weight="bold")).pack(side=tk.LEFT)
    primer_tm_var = tk.DoubleVar(value=58.0) # Adjusted default Tm slightly higher
    ctk.CTkEntry(tm_label_frame, textvariable=primer_tm_var, width=60).pack(side=tk.LEFT, padx=5)

    # Primer Length
    len_label_frame = ctk.CTkFrame(param_frame, fg_color="transparent")
    len_label_frame.pack(fill=tk.X, padx=10, pady=(10, 5))
    ctk.CTkLabel(len_label_frame, text="Length Range (bp):", font=ctk.CTkFont(size=11, weight="bold")).pack(side=tk.LEFT)
    
    primer_len_min_var = tk.StringVar(value="18")
    ctk.CTkEntry(len_label_frame, textvariable=primer_len_min_var, width=50).pack(side=tk.LEFT, padx=5)
    ctk.CTkLabel(len_label_frame, text="to").pack(side=tk.LEFT)
    primer_len_max_var = tk.StringVar(value="25")
    ctk.CTkEntry(len_label_frame, textvariable=primer_len_max_var, width=50).pack(side=tk.LEFT, padx=5)
    
    # Design Button
    ctk.CTkButton(left_frame, text="▶️ Design Primers", command=start_primer_design_thread, fg_color="#00A86B", hover_color="#008050").pack(fill=tk.X, pady=(10, 5), padx=10)
    ctk.CTkButton(left_frame, text="📂 Open File", command=read_file).pack(fill=tk.X, pady=5, padx=10)

    # --- Right Frame (Results) ---
    ctk.CTkLabel(right_frame, text="Primer Design Results:", font=ctk.CTkFont(size=11, weight="bold")).pack(pady=(10, 5), padx=10, anchor=tk.W)
    
    primer_results_text = ctk.CTkTextbox(right_frame, wrap=tk.WORD, state="disabled", font=("Courier", 12))
    # Fill BOTH and EXPAND
    primer_results_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10)) 
    setup_right_click_menu(primer_results_text)


def setup_main_window():
    global root, main_notebook
    
    # 1. Setup CTk
    ctk.set_appearance_mode("System")  # Modes: "System" (default), "Dark", "Light"
    ctk.set_default_color_theme("blue")  # Themes: "blue" (default), "green", "dark-blue"
    
    # 2. Setup root window
    root = ctk.CTk()
    root.iconbitmap("app_icon.ico")
    root.title("BioKarmatics Professional: Global Biological Analysis Platform")
    root.geometry("1200x800")
    
    # 🌟 FIX 1: Configure TTK styles early to avoid black tables
    configure_ttk_styles(root)
    
    # 3. Create control bar and status bar
    create_control_bar()

    # 4. Create the main tab container
    main_notebook = ctk.CTkTabview(root)
    # 🌟 FIX 3: Notebook must fill and expand the middle section
    main_notebook.pack(fill='both', expand=True, padx=10, pady=5)
    
    # 5. Create Tabs
    create_analysis_tab(main_notebook)
    create_translator_tab(main_notebook)
    create_origin_tab(main_notebook)
    create_primer_design_tab(main_notebook) # NEW Primer Tab
    create_search_tab(main_notebook)
    create_tree_tab(main_notebook)

    # 6. Start the main loop
    root.mainloop()

if __name__ == "__main__":
    setup_main_window()