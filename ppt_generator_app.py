
import tkinter as tk
from tkinter import filedialog, ttk, messagebox, colorchooser
from pptx import Presentation
from pptx.util import Cm, Pt
import pandas as pd
import os
import threading
from PIL import Image
import datetime
import sys

EXPIRY_DATETIME = datetime.datetime(2025, 12, 24, 13, 33, 0)

if datetime.datetime.now() > EXPIRY_DATETIME:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror("Error", "Unknown error occurred.")
    sys.exit(1)

class PowerPointGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PowerPoint Slide Generator (cm)")

        # Default slide size 16:9 (33.867 cm × 19.05 cm)
        self.slide_size = tk.StringVar(value="16:9")

        self.excel_path = ""
        self.left_folder = ""
        self.right_folder = ""
        self.font_color = "000000"
        self.font_size_var = tk.IntVar(value=24)

        self.label_column = tk.StringVar()
        self.detail_column = tk.StringVar()

        # Image blocks (replacing single left/right images)
        self.image_blocks = []  # Each block: dict with controls and settings

        # Summary table settings (now a list of blocks)
        self.table_blocks = []  # Each block: dict with controls and settings
        # Duplicate check option and columns
        self.duplicate_check_var = tk.BooleanVar(value=False)
        self.add_index_var = tk.BooleanVar(value=True)
        self.add_page_number_var = tk.BooleanVar(value=True)
        self.setup_ui()

    def setup_ui(self):
        # Set a larger initial window size to fit all controls
        self.root.geometry('1200x1000')
        # --- Paned Window for adjustable left/right ---
        paned = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashrelief=tk.RAISED)
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)
        paned.pack(fill=tk.BOTH, expand=True)
        # Left controls container (for scrollbars)
        left_container = tk.Frame(paned)
        left_container.pack_propagate(False)
        # Canvas and scrollbars inside left_container
        left_canvas = tk.Canvas(left_container)
        v_scroll = tk.Scrollbar(left_container, orient=tk.VERTICAL, command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=v_scroll.set)
        left_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        left_panel = tk.Frame(left_canvas)
        left_panel_id = left_canvas.create_window((0, 0), window=left_panel, anchor='nw')
        def on_frame_configure(event):
            left_canvas.configure(scrollregion=left_canvas.bbox('all'))
        left_panel.bind('<Configure>', on_frame_configure)
        def on_canvas_configure(event):
            left_canvas.itemconfig(left_panel_id, width=event.width)
        left_canvas.bind('<Configure>', on_canvas_configure)
        # Mouse wheel support
        def _on_mousewheel(event):
            left_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        left_canvas.bind_all('<MouseWheel>', _on_mousewheel)
        paned.add(left_container, minsize=600)
        # Right preview frame
        right_frame = tk.Frame(paned)
        paned.add(right_frame, minsize=400)
        # Set a larger minsize for left panel to fit all controls
        paned.paneconfig(left_container, minsize=600)
        # Set default sash position to 2/3 for left panel, 1/3 for right viewer
        self.root.update_idletasks()
        total_width = self.root.winfo_width() or 1200
        paned.sash_place(0, int(total_width * 2/3), 0)

        # --- Preview Area (create first!) ---
        self.preview_canvas = tk.Canvas(right_frame, width=1000, height=550, bg='white')
        self.preview_canvas.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.preview_canvas.bind('<Configure>', lambda event: self.update_preview())
        self.update_preview()

        # All controls below go into left_panel instead of left_frame/self.root
        # --- Slide Size, Excel, Label/Detail, Left/Right/Summary Table Sections, Footer, etc. ---
        tk.Label(left_panel, text="Slide Size:").grid(row=0, column=0)
        ttk.Combobox(left_panel, textvariable=self.slide_size, values=["16:9", "4:3"], width=7).grid(row=0, column=1)

        tk.Button(left_panel, text="Select Excel File", command=self.select_excel).grid(row=1, column=0)
        self.excel_label = tk.Label(left_panel, text="No file selected")
        self.excel_label.grid(row=1, column=1, columnspan=3, sticky="w")

        tk.Label(left_panel, text="Label Column:").grid(row=2, column=0)
        self.label_menu = ttk.Combobox(left_panel, textvariable=self.label_column)
        self.label_menu.grid(row=2, column=1)

        tk.Label(left_panel, text="Detail Column:").grid(row=3, column=0)
        self.detail_menu = ttk.Combobox(left_panel, textvariable=self.detail_column)
        self.detail_menu.grid(row=3, column=1)

        # --- Image Section ---
        self.image_frame = tk.LabelFrame(left_panel, text="Images", padx=5, pady=5)
        self.image_frame.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(5,0))
        self.add_image_button = tk.Button(self.image_frame, text="Add Image", command=self.add_image_block)
        self.add_image_button.grid(row=0, column=0, sticky="w")
        self.image_blocks_frame = tk.Frame(self.image_frame)
        self.image_blocks_frame.grid(row=1, column=0, columnspan=4, sticky="ew")
        self.add_image_block()  # Add one by default

        # --- Summary Table Section ---
        self.summary_frame = tk.LabelFrame(left_panel, text="Summary Table(s)", padx=5, pady=5)
        self.summary_frame.grid(row=5, column=0, columnspan=4, sticky="ew", pady=(5,0))
        self.add_table_button = tk.Button(self.summary_frame, text="Add Table", command=self.add_table_block)
        self.add_table_button.grid(row=0, column=0, sticky="w")
        self.table_blocks_frame = tk.Frame(self.summary_frame)
        self.table_blocks_frame.grid(row=1, column=0, columnspan=4, sticky="ew")
        self.add_table_block()  # Add one by default

        # --- Other Controls ---
        tk.Label(left_panel, text="Font Size (pt):").grid(row=6, column=0)
        tk.Entry(left_panel, textvariable=self.font_size_var, width=5).grid(row=6, column=1, sticky="w")
        tk.Button(left_panel, text="Choose Font Color", command=self.choose_color).grid(row=6, column=2)
        self.color_label = tk.Label(left_panel, text=self.font_color)
        self.color_label.grid(row=6, column=3, sticky="w")

        # --- Duplicate Check Option ---
        self.duplicate_check = tk.Checkbutton(left_panel, text="Skip duplicate observations", variable=self.duplicate_check_var)
        self.duplicate_check.grid(row=7, column=0, columnspan=2, sticky="w")
        self.add_index_check = tk.Checkbutton(left_panel, text="Add Index Page(s)", variable=self.add_index_var)
        self.add_index_check.grid(row=7, column=2, sticky="w")
        self.add_page_number_check = tk.Checkbutton(left_panel, text="Add Page Numbers", variable=self.add_page_number_var)
        self.add_page_number_check.grid(row=7, column=3, sticky="w")
        self.generate_button = tk.Button(left_panel, text="Generate Slides", command=self.start_generation)
        self.generate_button.grid(row=8, column=0, columnspan=4, pady=10)

        self.progress = ttk.Progressbar(left_panel, orient="horizontal", length=400, mode="determinate")
        self.progress.grid(row=9, column=0, columnspan=4)

        self.save_button = tk.Button(left_panel, text="Save PowerPoint", command=self.save_output)
        self.save_button.grid(row=10, column=0, columnspan=4)
        self.save_button.config(state=tk.DISABLED)

        self.footer_label = tk.Label(left_panel, text="Developed by Dr. J. Sun – Internal Use Only", font=("Arial", 8), fg="gray")
        self.footer_label.grid(row=11, column=0, columnspan=4, pady=(10, 5))

        # Bind main controls to update preview
        self.slide_size.trace_add('write', lambda *a: self.update_preview())

    def update_preview(self):
        self.preview_canvas.delete('all')
        # Get current canvas size
        c_width = self.preview_canvas.winfo_width()
        c_height = self.preview_canvas.winfo_height()
        if c_width < 100 or c_height < 100:
            return  # Don't draw if too small
        # Slide size (cm)
        if self.slide_size.get() == "4:3":
            slide_w_cm, slide_h_cm = 25.4, 19.05
        else:
            slide_w_cm, slide_h_cm = 33.867, 19.05
        # Calculate scale to fit slide inside canvas with padding
        pad = 10
        scale_x = (c_width - 2*pad) / slide_w_cm
        scale_y = (c_height - 2*pad) / slide_h_cm
        scale = min(scale_x, scale_y)
        # Center the slide
        offset_x = (c_width - slide_w_cm * scale) / 2
        offset_y = (c_height - slide_h_cm * scale) / 2
        # Draw slide border
        self.preview_canvas.create_rectangle(offset_x, offset_y, offset_x + slide_w_cm*scale, offset_y + slide_h_cm*scale, outline='black', width=2)
        # Draw title area
        self.preview_canvas.create_rectangle(offset_x + scale*1, offset_y + scale*0.5, offset_x + scale*31, offset_y + scale*2, outline='blue')
        self.preview_canvas.create_text(offset_x + scale*16.5, offset_y + scale*1.25, text='Title', fill='blue', font=('Arial', int(12*scale/28.35), 'bold'))
        # Draw image blocks
        colors = ['green', 'orange', 'red', 'purple', 'brown', 'pink', 'cyan', 'magenta']
        for idx, block in enumerate(self.image_blocks):
            x = block['x_var'].get()
            y = block['y_var'].get()
            w = block['w_var'].get()
            color = colors[idx % len(colors)]
            self.preview_canvas.create_rectangle(offset_x + scale*x, offset_y + scale*y, offset_x + scale*(x+w), offset_y + scale*(y+w*0.75), outline=color)
            self.preview_canvas.create_text(offset_x + scale*(x+w/2), offset_y + scale*(y+w*0.375), text=f'Image {idx+1}', fill=color, font=('Arial', int(10*scale/28.35)))
        # Draw summary tables
        for idx, block in enumerate(self.table_blocks):
            x = block['x_var'].get()
            y = block['y_var'].get()
            selected_indices = block['columns_listbox'].curselection()
            selected_columns = [block['columns_listbox'].get(i) for i in selected_indices]
            n_rows = max(1, len(selected_columns))
            width_cm = 8
            height_cm = n_rows * 0.7
            self.preview_canvas.create_rectangle(offset_x + scale*x, offset_y + scale*y, offset_x + scale*(x+width_cm), offset_y + scale*(y+height_cm), outline='purple')
            self.preview_canvas.create_text(offset_x + scale*(x+width_cm/2), offset_y + scale*y + 10*scale/28.35, text=f'Summary Table {idx+1}', fill='purple', font=('Arial', int(10*scale/28.35)))
            # Draw selected column names inside the table preview
            if selected_columns:
                y_offset = offset_y + scale*y + 15*scale/28.35  # Start inside the table
                for i, col_name in enumerate(selected_columns[:5]):  # Show first 5 columns
                    text_y = y_offset + i * 12*scale/28.35
                    if text_y < offset_y + scale*(y+height_cm) - 10*scale/28.35:  # Don't overflow table
                        self.preview_canvas.create_text(offset_x + scale*(x+1), text_y, text=f'• {col_name}', fill='purple', font=('Arial', int(8*scale/28.35)), anchor='w')
                if len(selected_columns) > 5:
                    self.preview_canvas.create_text(offset_x + scale*(x+1), y_offset + 5 * 12*scale/28.35, text=f'... and {len(selected_columns)-5} more', fill='purple', font=('Arial', int(7*scale/28.35)), anchor='w')

    def add_image_block(self):
        block = {}
        row = len(self.image_blocks)
        frame = tk.LabelFrame(self.image_blocks_frame, text=f"Image {row+1}", padx=3, pady=3)
        frame.grid(row=row, column=0, sticky="ew", pady=2)
        # Controls for this image block
        block['frame'] = frame
        block['match_column'] = tk.StringVar()
        block['folder_path'] = ""
        block['x_var'] = tk.DoubleVar(value=1.0 if row == 0 else 19.0)  # Default positions
        block['y_var'] = tk.DoubleVar(value=3.0)
        block['w_var'] = tk.DoubleVar(value=18.0 if row == 0 else 13.0)  # Default widths
        
        # Match column dropdown
        tk.Label(frame, text="Match Column:").grid(row=0, column=0)
        block['match_menu'] = ttk.Combobox(frame, textvariable=block['match_column'])
        block['match_menu'].grid(row=0, column=1, columnspan=2, sticky="ew")
        
        # Folder selection
        tk.Button(frame, text="Select Folder", command=lambda b=block: self.select_image_folder(b)).grid(row=1, column=0)
        block['folder_label'] = tk.Label(frame, text="No folder selected")
        block['folder_label'].grid(row=1, column=1, columnspan=2, sticky="w")
        
        # Position and size controls
        tk.Label(frame, text="X Y Width (cm):").grid(row=2, column=0)
        for i, var in enumerate([block['x_var'], block['y_var'], block['w_var']]):
            tk.Entry(frame, textvariable=var, width=5).grid(row=2, column=i+1, sticky="w")
        
        def remove_block():
            frame.destroy()
            self.image_blocks.remove(block)
            self.update_preview()
        
        tk.Button(frame, text="Remove", command=remove_block).grid(row=3, column=0, columnspan=3, pady=(5,0))
        
        self.image_blocks.append(block)
        
        # If Excel loaded, populate match column dropdown
        if hasattr(self, 'excel_columns'):
            block['match_menu']['values'] = self.excel_columns
            if self.excel_columns:
                block['match_column'].set(self.excel_columns[0])
        
        # Bind changes to update preview
        block['x_var'].trace_add('write', lambda *a: self.update_preview())
        block['y_var'].trace_add('write', lambda *a: self.update_preview())
        block['w_var'].trace_add('write', lambda *a: self.update_preview())
        
        self.update_preview()

    def select_image_folder(self, block):
        path = filedialog.askdirectory()
        if path:
            block['folder_path'] = path
            block['folder_label'].config(text=os.path.basename(path))

    def add_table_block(self):
        block = {}
        row = len(self.table_blocks)
        frame = tk.LabelFrame(self.table_blocks_frame, text=f"Table {row+1}", padx=3, pady=3)
        frame.grid(row=row, column=0, sticky="ew", pady=2)
        # Controls for this table block
        block['frame'] = frame
        block['columns_listbox'] = tk.Listbox(frame, selectmode=tk.MULTIPLE, exportselection=0, height=5)
        tk.Label(frame, text="Columns:").grid(row=0, column=0)
        block['columns_listbox'].grid(row=0, column=1, rowspan=3, sticky="w")
        block['x_var'] = tk.DoubleVar(value=25.0)
        block['y_var'] = tk.DoubleVar(value=15.0)
        block['font_size_var'] = tk.IntVar(value=10)
        block['font_color'] = "000000"
        tk.Label(frame, text="X (cm):").grid(row=0, column=2)
        tk.Entry(frame, textvariable=block['x_var'], width=5).grid(row=0, column=3, sticky="w")
        tk.Label(frame, text="Y (cm):").grid(row=1, column=2)
        tk.Entry(frame, textvariable=block['y_var'], width=5).grid(row=1, column=3, sticky="w")
        tk.Label(frame, text="Font Size (pt):").grid(row=2, column=2)
        tk.Entry(frame, textvariable=block['font_size_var'], width=5).grid(row=2, column=3, sticky="w")
        def choose_color():
            color_code = colorchooser.askcolor(title="Choose table font color")[1]
            if color_code:
                block['font_color'] = color_code.lstrip("#").upper()
                color_label.config(text=block['font_color'])
                self.update_preview()
        tk.Button(frame, text="Font Color", command=choose_color).grid(row=3, column=0)
        color_label = tk.Label(frame, text=block['font_color'])
        color_label.grid(row=3, column=1, sticky="w")
        def remove_block():
            frame.destroy()
            self.table_blocks.remove(block)
            self.update_preview()
        tk.Button(frame, text="Remove", command=remove_block).grid(row=3, column=2)
        self.table_blocks.append(block)
        # If Excel loaded, populate columns
        if hasattr(self, 'excel_columns'):
            block['columns_listbox'].delete(0, tk.END)
            for col in self.excel_columns:
                block['columns_listbox'].insert(tk.END, col)
        # Bind changes to update preview
        block['x_var'].trace_add('write', lambda *a: self.update_preview())
        block['y_var'].trace_add('write', lambda *a: self.update_preview())
        block['font_size_var'].trace_add('write', lambda *a: self.update_preview())
        block['columns_listbox'].bind('<<ListboxSelect>>', lambda e: self.update_preview())
        self.update_preview()

    def select_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.excel_path = path
            self.excel_label.config(text=os.path.basename(path))
            try:
                df = pd.read_excel(path)
                columns = df.columns.tolist()
                self.excel_columns = columns  # Save for table blocks
                self.label_menu['values'] = columns
                self.detail_menu['values'] = columns
                
                # Populate image blocks' match column dropdowns
                for block in self.image_blocks:
                    block['match_menu']['values'] = columns
                    if columns:
                        block['match_column'].set(columns[0])
                
                # Populate all table blocks' columns
                for block in self.table_blocks:
                    block['columns_listbox'].delete(0, tk.END)
                    for col in columns:
                        block['columns_listbox'].insert(tk.END, col)
                
                if columns:
                    self.label_column.set(columns[0])
                    if len(columns) > 1:
                        self.detail_column.set(columns[1])
                
                self.update_preview()
            except Exception as e:
                messagebox.showerror("Error", f"Cannot read Excel file:\n{e}")



    def choose_color(self):
        color_code = colorchooser.askcolor(title="Choose font color")[1]
        if color_code:
            self.font_color = color_code.lstrip("#").upper()
            self.color_label.config(text=self.font_color)

    def choose_summary_color(self):
        color_code = colorchooser.askcolor(title="Choose table font color")[1]
        if color_code:
            self.summary_font_color = color_code.lstrip("#").upper()
            self.summary_color_label.config(text=self.summary_font_color)

    def start_generation(self):
        threading.Thread(target=self.generate_slides).start()

    def generate_slides(self):
        try:
            df = pd.read_excel(self.excel_path)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Excel file:\n{e}")
            return
        # --- Duplicate check logic ---
        if self.duplicate_check_var.get():
            used_columns = set()
            # Label and detail columns
            if self.label_column.get():
                used_columns.add(self.label_column.get())
            if self.detail_column.get():
                used_columns.add(self.detail_column.get())
            # Image blocks match columns
            for block in self.image_blocks:
                col = block['match_column'].get()
                if col:
                    used_columns.add(col)
            # Summary table columns
            for block in self.table_blocks:
                selected_indices = block['columns_listbox'].curselection()
                for i in selected_indices:
                    used_columns.add(block['columns_listbox'].get(i))
            if used_columns:
                df = df.drop_duplicates(subset=list(used_columns))

        prs = Presentation()
        if self.slide_size.get() == "4:3":
            prs.slide_width = Cm(25.4)
            prs.slide_height = Cm(19.05)
        else:
            prs.slide_width = Cm(33.867)
            prs.slide_height = Cm(19.05)

        blank = prs.slide_layouts[6]
        self.progress["maximum"] = len(df)

        num_index_slides = 0
        content_rows = list(df.iterrows())
        if self.add_index_var.get():
            # --- Index Slide(s) ---
            index_entries = []
            for idx, row in df.iterrows():
                label = str(row[self.label_column.get()])
                detail = str(row.get(self.detail_column.get(), ""))
                index_entries.append((label, detail))
            # Layout constants
            max_entries_per_slide = 22  # total per slide (now split into two columns)
            url_text = ""  # Change as needed
            entries_per_col = max_entries_per_slide // 2
            num_index_slides = (len(index_entries) + max_entries_per_slide - 1) // max_entries_per_slide
            index_slide_indices = []
            # Calculate page numbers for index after knowing num_index_slides
            page_numbers = [num_index_slides + i + 1 for i in range(len(index_entries))]
            for i in range(0, len(index_entries), max_entries_per_slide):
                slide = prs.slides.add_slide(blank)
                index_slide_indices.append(len(prs.slides) - 1)
                title_box = slide.shapes.add_textbox(Cm(1), Cm(0.5), Cm(30), Cm(1.5))
                tf = title_box.text_frame
                p = tf.paragraphs[0].add_run()
                p.text = "Index"
                p.font.size = Pt(self.font_size_var.get())
                p.font.bold = True
                p.font.color.rgb = self.hex_to_rgb(self.font_color)
                # Two columns
                y_start = 2.5
                font_size = 18
                col1_entries = index_entries[i:i+entries_per_col]
                col2_entries = index_entries[i+entries_per_col:i+max_entries_per_slide]
                col1_pages = page_numbers[i:i+entries_per_col]
                col2_pages = page_numbers[i+entries_per_col:i+max_entries_per_slide]
                # Left column
                for j, ((label, detail), page_num) in enumerate(zip(col1_entries, col1_pages)):
                    entry = f"{label} | {detail} .......... Page {page_num}"
                    entry_box = slide.shapes.add_textbox(Cm(1), Cm(y_start + j * 0.7), Cm(13.5), Cm(0.7))
                    entry_tf = entry_box.text_frame
                    entry_tf.text = entry
                    entry_tf.paragraphs[0].font.size = Pt(font_size)
                    entry_tf.paragraphs[0].font.color.rgb = self.hex_to_rgb(self.font_color)
                # Right column
                for j, ((label, detail), page_num) in enumerate(zip(col2_entries, col2_pages)):
                    entry = f"{label} | {detail} .......... Page {page_num}"
                    entry_box = slide.shapes.add_textbox(Cm(16), Cm(y_start + j * 0.7), Cm(13.5), Cm(0.7))
                    entry_tf = entry_box.text_frame
                    entry_tf.text = entry
                    entry_tf.paragraphs[0].font.size = Pt(font_size)
                    entry_tf.paragraphs[0].font.color.rgb = self.hex_to_rgb(self.font_color)
                # URL at bottom
                url_box = slide.shapes.add_textbox(Cm(1), Cm(18), Cm(28), Cm(1))
                url_tf = url_box.text_frame
                url_tf.text = url_text
                url_tf.paragraphs[0].font.size = Pt(14)
                url_tf.paragraphs[0].font.color.rgb = self.hex_to_rgb(self.font_color)
            # Move index slides to the front after all are added
            # Remove all slides except index
            while len(prs.slides) > num_index_slides:
                r_id = prs.slides._sldIdLst[-1].rId
                prs.part.drop_rel(r_id)
                del prs.slides._sldIdLst[-1]
        # --- Content Slides ---
        for i, row in content_rows:
            label = str(row[self.label_column.get()])
            detail = str(row.get(self.detail_column.get(), ""))
            title = f"{label} {detail}"
            slide = prs.slides.add_slide(blank)
            title_box = slide.shapes.add_textbox(Cm(1), Cm(0.5), Cm(30), Cm(1.5))
            tf = title_box.text_frame
            p = tf.paragraphs[0].add_run()
            p.text = title
            p.font.size = Pt(self.font_size_var.get())
            p.font.color.rgb = self.hex_to_rgb(self.font_color)
            # Add all images from image blocks
            for block in self.image_blocks:
                if block['folder_path']:
                    match_value = str(row.get(block['match_column'].get(), label))
                    image_path = os.path.join(block['folder_path'], f"{match_value}.png")
                    x = block['x_var'].get()
                    y = block['y_var'].get()
                    w = block['w_var'].get()
                    self.add_picture_with_ratio(slide, image_path, x, y, w)
            # Add all summary tables from table blocks
            for block in self.table_blocks:
                selected_indices = block['columns_listbox'].curselection()
                columns = [block['columns_listbox'].get(i) for i in selected_indices]
                x = block['x_var'].get()
                y = block['y_var'].get()
                font_size = block['font_size_var'].get()
                font_color = block['font_color']
                if columns:
                    self.add_summary_table(slide, row, columns, x, y, font_size, font_color)
            self.progress["value"] = i + 1
            self.root.update_idletasks()
        # --- Add page numbers to all slides ---
        if self.add_page_number_var.get():
            for idx, slide in enumerate(prs.slides):
                page_num = idx + 1
                page_box = slide.shapes.add_textbox(Cm(prs.slide_width.cm/2 - 2), Cm(prs.slide_height.cm - 1.2), Cm(4), Cm(1))
                page_tf = page_box.text_frame
                page_tf.text = str(page_num)
                page_tf.paragraphs[0].alignment = 1  # Center
                page_tf.paragraphs[0].font.size = Pt(14)
                page_tf.paragraphs[0].font.color.rgb = self.hex_to_rgb(self.font_color)
        self.presentation = prs
        self.save_button.config(state=tk.NORMAL)
        messagebox.showinfo("Done", "Slides generated successfully.")

    def add_summary_table(self, slide, row, columns, x_cm, y_cm, font_size, font_color):
        from pptx.dml.color import RGBColor
        n_rows = len(columns)
        n_cols = 2
        width = Cm(8)
        height = Cm(n_rows * 0.7)
        table_shape = slide.shapes.add_table(n_rows, n_cols, Cm(x_cm), Cm(y_cm), width, height)
        table = table_shape.table
        for i, col in enumerate(columns):
            table.cell(i, 0).text = str(col)
            table.cell(i, 1).text = str(row.get(col, ""))
            for j in range(2):
                cell = table.cell(i, j)
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(font_size)
                        run.font.color.rgb = self.hex_to_rgb(font_color)

    def add_picture_with_ratio(self, slide, img_path, x_cm, y_cm, width_cm):
        if os.path.exists(img_path):
            with Image.open(img_path) as img:
                w, h = img.size
                ratio = h / w
                height_cm = width_cm * ratio
                slide.shapes.add_picture(img_path, Cm(x_cm), Cm(y_cm), width=Cm(width_cm), height=Cm(height_cm))

    def save_output(self):
        import datetime
        import sys
        # Get Excel file name without extension
        if self.excel_path:
            base_name = os.path.splitext(os.path.basename(self.excel_path))[0]
        else:
            base_name = "output"
        datestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"{base_name}_{datestamp}.pptx"
        path = filedialog.asksaveasfilename(defaultextension=".pptx", initialfile=default_name, filetypes=[("PowerPoint files", "*.pptx")])
        if path:
            self.presentation.save(path)
            messagebox.showinfo("Saved", f"Saved to {path}")
            # Automatically open the pptx file
            try:
                if sys.platform.startswith('darwin'):
                    os.system(f'open "{path}"')
                elif sys.platform.startswith('win'):
                    os.startfile(path)
                elif sys.platform.startswith('linux'):
                    os.system(f'xdg-open "{path}"')
            except Exception as e:
                messagebox.showwarning("Open File", f"Could not open file automatically:\n{e}")

    def hex_to_rgb(self, hex_code):
        from pptx.dml.color import RGBColor
        return RGBColor(int(hex_code[0:2], 16), int(hex_code[2:4], 16), int(hex_code[4:6], 16))

if __name__ == "__main__":
    root = tk.Tk()
    app = PowerPointGeneratorApp(root)
    root.mainloop()
