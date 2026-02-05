import os
import json
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import subprocess

import pandas as pd
from openpyxl import load_workbook

# Try to import PDF viewing libraries
try:
    import fitz  # PyMuPDF
    from PIL import Image, ImageTk
    PDF_VIEWER_AVAILABLE = True
except ImportError:
    PDF_VIEWER_AVAILABLE = False
    print("PyMuPDF not available. PDF will open externally.")

DEFAULT_EXCEL_PATH = r"C:\Users\E1547548\Desktop\ESSA Database_Updated.xlsx"
EXCEL_SHEET = "Sheet2"
TEMPLATE_PATH_DEFAULT = r"C:\Users\E1547548\Desktop\Incoming\Checklists\Incoming Inspection Checklist.xlsx"
TEMPLATE_PATH_SS_CAB = r"C:\Users\E1547548\Desktop\Incoming\Checklists\Visual Inspection checklist for SS JB_30.11.23.xlsx"
TEMPLATE_PATH_SJB = r"C:\Users\E1547548\Desktop\Incoming\Checklists\SJB Mkit inspection checksheet.xlsx"
OUTPUT_DIR = r"C:\Users\E1547548\Desktop\Incoming\Checklists"


def fill_excel_template(
    template_path: str,
    output_path: str,
    supplier_name: str,
    part_numbers: str,
    description: str,
    part_number_labels: tuple[str, ...] = ("Part Number", "Part Numbers"),
    description_labels: tuple[str, ...] = ("Description",),
) -> None:
    """Fill the Excel template with the provided details."""

    def matches_label(cell_text: str, labels: tuple[str, ...]) -> bool:
        normalized = cell_text.lower()
        return any(label.lower() in normalized for label in labels)

    wb = load_workbook(template_path)
    ws = wb.active

    # Search through cells to find labels and fill the adjacent cells
    for row in ws.iter_rows(): # type: ignore
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                cell_text = cell.value.strip()

                # Find and fill next to "Supplier Name & PO No.:"
                if "Supplier Name" in cell_text:
                    # Fill the cell to the right
                    ws.cell(row=cell.row, column=cell.column + 1, value=supplier_name) # type: ignore

                # Find and fill next to description label(s)
                elif matches_label(cell_text, description_labels):
                    ws.cell(row=cell.row, column=cell.column + 1, value=description) # type: ignore

                # Find and fill next to part number label(s)
                elif matches_label(cell_text, part_number_labels):
                    ws.cell(row=cell.row, column=cell.column + 1, value=part_numbers) # type: ignore

                # Find and fill next to "Date:"
                elif "Date" in cell_text:
                    ws.cell(row=cell.row, column=cell.column + 1, value=datetime.now().strftime("%d-%m-%Y"))# type: ignore

    wb.save(output_path)


def normalize_column(name: str) -> str:
    return name.strip().upper().replace(" ", "_")

def resolve_columns(df: pd.DataFrame) -> dict:
    normalized = {normalize_column(col): col for col in df.columns}

    def pick(*candidates: str) -> str | None:
        for cand in candidates:
            if cand in normalized:
                return normalized[cand]
        return None

    return {
        "ITEM": pick("ITEM"),
        "DESCRIPTION": pick("DESCRIPTION"),
        "MANUFACTURER_PART": pick("MANUFACTURER_PART"),
        "MANUFACTURER": pick("MANUFACTURER"),
        "DRAWING_FILE_PATH": pick("DRAWING_FILE_PATH"),
    }


class EssaLookupApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("ESSA Drawing Viewer")
        self.root.geometry("1200x800")

        self.excel_path = tk.StringVar(value=DEFAULT_EXCEL_PATH)
        self.item_input = tk.StringVar()

        self.df: pd.DataFrame | None = None
        self.columns: dict | None = None
        self.pdf_document = None  # PyMuPDF document
        self.current_page = 0
        self.current_row = None
        self.zoom_level = 1.0
        self.manual_zoom = False  # Track if user manually zoomed
        self.current_page_image = None
        
        # Annotation and session management
        self.annotations = []
        self.current_pdf_path = None
        self.session_folder = None
        
        # Highlighter state - 2 colors (green=OK, yellow=Error)
        self.active_highlighter = None
        self.highlighter_colors = {
            'green': {'rgb': (0, 255, 0), 'rgba': (0, 255, 0, 100), 'name': 'OK'},
            'yellow': {'rgb': (255, 255, 0), 'rgba': (255, 255, 0, 80), 'name': 'Error'}
        }
        self.current_color_key = 'yellow'  # Default color
        self.highlight_points = []
        
        # Drawing state
        self.drawing = False
        self.drawing_type = None
        self.temp_line_ids = []
        
        self._build_ui()
        self._load_excel_on_startup()

    def _build_ui(self) -> None:
        # Top toolbar with modern styling
        toolbar = tk.Frame(self.root, bg='#1e293b', height=60)
        toolbar.pack(fill="x", side="top")
        toolbar.pack_propagate(False)
        
        # Search frame
        search_frame = tk.Frame(toolbar, bg='#1e293b')
        search_frame.pack(side="left", fill="y", padx=10, pady=10)
        
        tk.Label(search_frame, text="ESA Number:", font=("Arial", 11, "bold"), 
                bg='#1e293b', fg='white').pack(side="left", padx=5)
        search_entry = tk.Entry(search_frame, textvariable=self.item_input, 
                               width=25, font=("Arial", 11), bg='white')
        search_entry.pack(side="left", padx=5)
        search_entry.bind("<Return>", lambda e: self._search())
        
        tk.Button(search_frame, text="Search", command=self._search,
                 bg='#3b82f6', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=15, pady=5).pack(side="left", padx=5)
        
        # Highlighter controls
        highlight_frame = tk.Frame(toolbar, bg='#1e293b')
        highlight_frame.pack(side="left", fill="y", padx=20, pady=10)
        
        tk.Label(highlight_frame, text="Highlighters:", font=("Arial", 10, "bold"),
                bg='#1e293b', fg='white').pack(side="left", padx=5)
        
        # Green highlighter (OK)
        self.green_btn = tk.Button(highlight_frame, text="✓ OK", 
                                   command=lambda: self._toggle_highlighter('green'),
                                   bg='#10b981', fg='white', font=("Arial", 9, "bold"),
                                   relief="flat", padx=10, pady=3, width=8)
        self.green_btn.pack(side="left", padx=3)
        
        # Yellow highlighter (Error)  
        self.yellow_btn = tk.Button(highlight_frame, text="⚠ Error",
                                    command=lambda: self._toggle_highlighter('yellow'),
                                    bg='#f59e0b', fg='white', font=("Arial", 9, "bold"),
                                    relief="flat", padx=10, pady=3, width=8)
        self.yellow_btn.pack(side="left", padx=3)
        
        # Action buttons
        action_frame = tk.Frame(toolbar, bg='#1e293b')
        action_frame.pack(side="right", fill="y", padx=10, pady=10)
        
        tk.Button(action_frame, text="Review Checklist", command=self._review_checklist,
                 bg='#8b5cf6', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=12, pady=5).pack(side="left", padx=3)
        
        tk.Button(action_frame, text="Save Session", command=self._save_session,
                 bg='#059669', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=12, pady=5).pack(side="left", padx=3)
        
        tk.Button(action_frame, text="Export PDF", command=self._export_pdf,
                 bg='#dc2626', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=12, pady=5).pack(side="left", padx=3)

        # Info display frame with better styling
        info_frame = tk.LabelFrame(self.root, text="Item Details", 
                                   font=("Arial", 10, "bold"), bg='#f8fafc',
                                   fg='#1e293b', padx=10, pady=5)
        info_frame.pack(fill="x", padx=10, pady=5)

        self.info_text = tk.Text(info_frame, height=4, wrap="word", 
                                font=("Arial", 10), bg='white', 
                                relief="flat", bd=1)
        self.info_text.pack(fill="x", padx=5, pady=5)
        self.info_text.config(state="disabled")

        # PDF viewer frame with better styling
        pdf_frame = tk.LabelFrame(self.root, text="Drawing Viewer",
                                 font=("Arial", 10, "bold"), bg='#f8fafc',
                                 fg='#1e293b', padx=5, pady=5)
        pdf_frame.pack(fill="both", expand=True, padx=10, pady=5)

        # Canvas for PDF display
        self.canvas = tk.Canvas(pdf_frame, bg="white", highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)
        
        # Bind mouse events for highlighters and zoom
        self.canvas.bind("<ButtonPress-1>", self._on_mouse_down)
        self.canvas.bind("<B1-Motion>", self._on_mouse_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_mouse_up)
        self.canvas.bind("<MouseWheel>", self._on_mouse_wheel)
        self.canvas.bind("<Button-4>", self._on_mouse_wheel)  # Linux scroll up
        self.canvas.bind("<Button-5>", self._on_mouse_wheel)  # Linux scroll down

        # Scrollbar for canvas
        scrollbar = tk.Scrollbar(pdf_frame, orient="vertical", command=self.canvas.yview)
        scrollbar.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=scrollbar.set)

        # Navigation buttons with better styling
        nav_frame = tk.Frame(self.root, bg='#f8fafc', height=50)
        nav_frame.pack(fill="x")
        nav_frame.pack_propagate(False)

        self.prev_btn = tk.Button(nav_frame, text="← Previous", command=self._prev_page,
                                  bg='#6366f1', fg='white', font=("Arial", 10, "bold"),
                                  relief="flat", padx=15, pady=5, state="disabled")
        self.prev_btn.pack(side="left", padx=10, pady=10)
        
        self.page_label = tk.Label(nav_frame, text="No document loaded", 
                                   font=("Arial", 10), bg='#f8fafc', fg='#1e293b')
        self.page_label.pack(side="left", padx=20)
        
        self.next_btn = tk.Button(nav_frame, text="Next →", command=self._next_page,
                                 bg='#6366f1', fg='white', font=("Arial", 10, "bold"),
                                 relief="flat", padx=15, pady=5, state="disabled")
        self.next_btn.pack(side="left", padx=10)
        
        # Zoom controls
        zoom_frame = tk.Frame(nav_frame, bg='#f8fafc')
        zoom_frame.pack(side="right", padx=20)
        
        tk.Button(zoom_frame, text="🔍-", command=self._zoom_out,
                 bg='#6366f1', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=10, pady=5).pack(side="left", padx=2)
        
        self.zoom_label = tk.Label(zoom_frame, text="100%", 
                                   font=("Arial", 9), bg='#f8fafc', fg='#1e293b',
                                   width=6)
        self.zoom_label.pack(side="left", padx=5)
        
        tk.Button(zoom_frame, text="🔍+", command=self._zoom_in,
                 bg='#6366f1', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=10, pady=5).pack(side="left", padx=2)
        
        tk.Button(zoom_frame, text="Reset", command=self._zoom_reset,
                 bg='#6b7280', fg='white', font=("Arial", 9, "bold"),
                 relief="flat", padx=8, pady=5).pack(side="left", padx=5)

        # Status bar with better styling
        self.status = tk.Label(self.root, text="Ready", bg='#1e293b', fg='white',
                              font=("Arial", 9), anchor="w", padx=10, pady=5)
        self.status.pack(fill="x", side="bottom")

    def _load_excel_on_startup(self) -> None:
        if os.path.exists(self.excel_path.get()):
            self._load_excel()
        else:
            self.status.config(text="Excel file not found. Please browse to select it.")

    def _load_excel(self) -> None:
        path = self.excel_path.get().strip()
        if not path:
            messagebox.showerror("Missing file", "Please select the Excel file.")
            return
        if not os.path.exists(path):
            messagebox.showerror("File not found", f"File not found:\n{path}")
            return

        try:
            self.df = pd.read_excel(path, sheet_name=EXCEL_SHEET)
            self.columns = resolve_columns(self.df)
        except Exception as exc:
            messagebox.showerror("Load error", f"Failed to read Excel file:\n{exc}")
            return

        if not self.columns.get("ITEM"):
            messagebox.showerror(
                "Column missing",
                "Could not find required column: ITEM",
            )
            self.df = None
            return

        self.status.config(text=f"Loaded: {os.path.basename(path)}")

    # ================================================================
    # HIGHLIGHTER METHODS
    # ================================================================
    
    def _toggle_highlighter(self, color_key: str) -> None:
        """Toggle highlighter on/off for the specified color."""
        if self.active_highlighter == color_key:
            # Deactivate
            self.active_highlighter = None
            self.root.config(cursor="")
            self._update_highlighter_buttons()
            self.status.config(text="Highlighter deactivated")
        else:
            # Activate
            self.active_highlighter = color_key
            self.current_color_key = color_key
            self.root.config(cursor="pencil")
            self._update_highlighter_buttons()
            color_name = self.highlighter_colors[color_key]['name']
            self.status.config(text=f"{color_name} Highlighter active")
    
    def _update_highlighter_buttons(self) -> None:
        """Update button appearance based on active highlighter."""
        # Reset all buttons
        self.green_btn.config(relief="flat", bd=0)
        self.yellow_btn.config(relief="flat", bd=0)
        
        # Highlight active button
        if self.active_highlighter == 'green':
            self.green_btn.config(relief="sunken", bd=2)
        elif self.active_highlighter == 'yellow':
            self.yellow_btn.config(relief="sunken", bd=2)
    
    def _on_mouse_down(self, event) -> None:
        """Handle mouse button press for highlighter drawing."""
        if not self.pdf_document or not self.active_highlighter:
            return
        
        x = self.canvas.canvasx(event.x)
        y = self.canvas.canvasy(event.y)
        
        self.drawing = True
        self.drawing_type = "highlight"
        self.highlight_points = [(x, y)]
        self.temp_line_ids = []
    
    def _on_mouse_drag(self, event) -> None:
        """Handle mouse drag for continuous highlighter drawing."""
        if not self.drawing or self.drawing_type != "highlight":
            return
        
        x = self.canvas.canvasx(event.x)
        y = self.canvas.canvasy(event.y)
        
        if self.highlight_points:
            prev_x, prev_y = self.highlight_points[-1]
            
            # Draw temporary line
            color = self.highlighter_colors[self.current_color_key]['rgb']
            line_id = self.canvas.create_line(
                prev_x, prev_y, x, y,
                fill=f'#{color[0]:02x}{color[1]:02x}{color[2]:02x}',
                width=15, capstyle=tk.ROUND, smooth=True
            )
            self.temp_line_ids.append(line_id)
        
        self.highlight_points.append((x, y))
    
    def _on_mouse_up(self, event) -> None:
        """Handle mouse button release to finalize highlighter stroke."""
        if not self.drawing or self.drawing_type != "highlight":
            return
        
        # Clear temporary lines
        for line_id in self.temp_line_ids:
            self.canvas.delete(line_id)
        self.temp_line_ids = []
        
        if len(self.highlight_points) >= 2:
            # Straighten the line
            straightened = [self.highlight_points[0], self.highlight_points[-1]]
            
            # Convert display coords to page coords
            scale = self.zoom_level
            points_page = [(x / scale, y / scale) for x, y in straightened]
            
            # Calculate bounding box
            xs = [p[0] for p in points_page]
            ys = [p[1] for p in points_page]
            bbox_page = (min(xs), min(ys), max(xs), max(ys))
            
            # Save annotation
            annotation = {
                'type': 'highlight',
                'page': self.current_page,
                'color': self.current_color_key,
                'points_page': points_page,
                'bbox_page': bbox_page
            }
            self.annotations.append(annotation)
            
            # Redraw page with annotations
            self._show_page()
            
            color_name = self.highlighter_colors[self.current_color_key]['name']
            self.status.config(text=f"{color_name} highlight added")
        
        self.drawing = False
        self.drawing_type = None
        self.highlight_points = []

    # ================================================================
    # ZOOM FUNCTIONALITY
    # ================================================================
    
    def _zoom_in(self) -> None:
        """Zoom in on the PDF."""
        if not self.pdf_document:
            return
        
        self.manual_zoom = True
        self.zoom_level = min(self.zoom_level * 1.2, 5.0)  # Max 500%
        self._update_zoom_label()
        self._show_page()
        self.status.config(text=f"Zoomed in to {int(self.zoom_level * 100)}%")
    
    def _zoom_out(self) -> None:
        """Zoom out on the PDF."""
        if not self.pdf_document:
            return
        
        self.manual_zoom = True
        self.zoom_level = max(self.zoom_level / 1.2, 0.1)  # Min 10%
        self._update_zoom_label()
        self._show_page()
        self.status.config(text=f"Zoomed out to {int(self.zoom_level * 100)}%")
    
    def _zoom_reset(self) -> None:
        """Reset zoom to fit page."""
        if not self.pdf_document:
            return
        
        self.manual_zoom = False
        self._show_page()
        self.status.config(text="Zoom reset to fit page")
    
    def _on_mouse_wheel(self, event) -> None:
        """Handle mouse wheel for zooming."""
        if not self.pdf_document:
            return
        
        # Zoom with mouse wheel
        if event.delta > 0 or event.num == 4:  # Scroll up / zoom in
            self._zoom_in()
        elif event.delta < 0 or event.num == 5:  # Scroll down / zoom out
            self._zoom_out()
    
    def _update_zoom_label(self) -> None:
        """Update zoom percentage label."""
        self.zoom_label.config(text=f"{int(self.zoom_level * 100)}%")

    # ================================================================
    # SESSION MANAGEMENT
    # ================================================================
    
    def _setup_session_folder(self) -> None:
        """Create session folder structure for the current item."""
        if self.current_row is not None and self.columns:
            item = str(self.current_row.get(self.columns.get('ITEM', ''), ''))
            safe_item = item.replace('/', '_').replace('\\', '_')
            
            base_folder = os.path.join(OUTPUT_DIR, safe_item)
            self.session_folder = os.path.join(base_folder, "sessions")
            
            os.makedirs(self.session_folder, exist_ok=True)
    
    def _get_session_path(self) -> str | None:
        """Get the path to the session file."""
        if not self.session_folder or self.current_row is None or not self.columns:
            return None
        
        item = str(self.current_row.get(self.columns.get('ITEM', ''), ''))
        safe_item = item.replace('/', '_').replace('\\', '_')
        return os.path.join(self.session_folder, f"{safe_item}_session.json")
    
    def _save_session(self) -> None:
        """Save current annotations to session file."""
        if not self.pdf_document:
            messagebox.showwarning("No PDF", "Please load a PDF first.")
            return
        
        session_path = self._get_session_path()
        if not session_path:
            messagebox.showerror("Error", "Could not determine session path.")
            return
        
        try:
            session_data = {
                'pdf_path': self.current_pdf_path,
                'current_page': self.current_page,
                'annotations': self.annotations
            }
            
            with open(session_path, 'w') as f:
                json.dump(session_data, f, indent=2)
            
            self.status.config(text=f"Session saved")
            messagebox.showinfo("Success", f"Session saved successfully!")
            
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to save session:\n{e}")
    
    def _load_session_from_path(self, session_path: str) -> None:
        """Load annotations from session file."""
        try:
            with open(session_path, 'r') as f:
                session_data = json.load(f)
            
            self.annotations = session_data.get('annotations', [])
            self.current_page = session_data.get('current_page', 0)
            
            self._show_page()
            self.status.config(text=f"Session loaded with {len(self.annotations)} annotations")
            
        except Exception as e:
            messagebox.showerror("Load Error", f"Failed to load session:\n{e}")

    # ================================================================
    # REVIEW CHECKLIST FUNCTIONALITY
    # ================================================================
    
    def _review_checklist(self) -> None:
        """Open review dialog for the current checklist."""
        if self.current_row is None or not self.columns:
            messagebox.showwarning("No Item", "Please search for an item first.")
            return
        
        item = str(self.current_row.get(self.columns.get('ITEM', ''), ''))
        safe_item = item.replace('/', '_').replace('\\', '_')
        checklist_path = os.path.join(OUTPUT_DIR, f"Checklist_{safe_item}.xlsx")
        
        if not os.path.exists(checklist_path):
            messagebox.showwarning("No Checklist", 
                f"Checklist not found. Please search the item first to generate it.")
            return
        
        # Count highlights for review
        highlight_counts = {'green': 0, 'yellow': 0}
        for ann in self.annotations:
            if ann.get('type') == 'highlight':
                color = ann.get('color', 'yellow')
                highlight_counts[color] = highlight_counts.get(color, 0) + 1
        
        self._open_review_dialog(checklist_path, highlight_counts)
    
    def _open_review_dialog(self, checklist_path: str, highlight_counts: dict) -> None:
        """Open the review dialog window."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Review Checklist")
        dialog.geometry("800x600")
        dialog.configure(bg='#f8fafc')
        
        # Header
        header = tk.Frame(dialog, bg='#1e293b', height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        
        tk.Label(header, text="Inspection Checklist Review", 
                font=("Arial", 14, "bold"), bg='#1e293b', fg='white').pack(pady=15)
        
        # Summary frame
        summary_frame = tk.LabelFrame(dialog, text="Inspection Summary", 
                                     font=("Arial", 10, "bold"), bg='#f8fafc',
                                     padx=10, pady=10)
        summary_frame.pack(fill="x", padx=10, pady=10)
        
        tk.Label(summary_frame, text=f"✓ OK Marks: {highlight_counts.get('green', 0)}", 
                font=("Arial", 11), bg='#f8fafc', fg='#10b981').pack(anchor="w", pady=2)
        tk.Label(summary_frame, text=f"⚠ Error Marks: {highlight_counts.get('yellow', 0)}", 
                font=("Arial", 11), bg='#f8fafc', fg='#f59e0b').pack(anchor="w", pady=2)
        
        # Checklist items frame
        items_frame = tk.LabelFrame(dialog, text="Checklist Items", 
                                   font=("Arial", 10, "bold"), bg='white',
                                   padx=10, pady=10)
        items_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Create scrollable frame
        canvas = tk.Canvas(items_frame, bg='white', highlightthickness=0)
        scrollbar = tk.Scrollbar(items_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg='white')
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Read checklist and create review items
        try:
            wb = load_workbook(checklist_path)
            ws = wb.active
            
            review_items = []
            row_num = 1
            
            # Find checklist items (look for common patterns)
            for row in ws.iter_rows(min_row=1, max_row=100):
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        text = str(cell.value).strip()
                        # Look for checklist item patterns
                        if any(keyword in text.lower() for keyword in 
                              ['check', 'verify', 'inspect', 'confirm', 'ensure']):
                            if len(text) > 10 and len(text) < 200:
                                review_items.append({
                                    'row': cell.row,
                                    'col': cell.column,
                                    'text': text
                                })
            
            # Create review widgets
            self.review_widgets = []
            
            for idx, item in enumerate(review_items[:15]):  # Limit to first 15 items
                item_frame = tk.Frame(scrollable_frame, bg='white', relief="solid", bd=1)
                item_frame.pack(fill="x", padx=5, pady=5)
                
                # Item text
                tk.Label(item_frame, text=f"{idx+1}. {item['text']}", 
                        font=("Arial", 9), bg='white', wraplength=500,
                        justify="left").pack(anchor="w", padx=10, pady=5)
                
                # Result selection
                result_frame = tk.Frame(item_frame, bg='white')
                result_frame.pack(fill="x", padx=10, pady=5)
                
                tk.Label(result_frame, text="Result:", 
                        font=("Arial", 9, "bold"), bg='white').pack(side="left", padx=5)
                
                result_var = tk.StringVar(value="OK")
                tk.Radiobutton(result_frame, text="OK", variable=result_var, value="OK",
                              bg='white', font=("Arial", 9)).pack(side="left", padx=5)
                tk.Radiobutton(result_frame, text="NOK", variable=result_var, value="NOK",
                              bg='white', font=("Arial", 9)).pack(side="left", padx=5)
                tk.Radiobutton(result_frame, text="N/A", variable=result_var, value="N/A",
                              bg='white', font=("Arial", 9)).pack(side="left", padx=5)
                
                # Comments
                comment_frame = tk.Frame(item_frame, bg='white')
                comment_frame.pack(fill="x", padx=10, pady=5)
                
                tk.Label(comment_frame, text="Comments:", 
                        font=("Arial", 9, "bold"), bg='white').pack(anchor="w")
                comment_entry = tk.Entry(comment_frame, font=("Arial", 9), bg='#f8fafc')
                comment_entry.pack(fill="x", pady=2)
                
                self.review_widgets.append({
                    'item': item,
                    'result_var': result_var,
                    'comment_entry': comment_entry
                })
            
        except Exception as e:
            tk.Label(scrollable_frame, text=f"Error reading checklist:\n{e}",
                    font=("Arial", 10), bg='white', fg='red').pack(pady=20)
        
        # Buttons frame
        btn_frame = tk.Frame(dialog, bg='#f8fafc')
        btn_frame.pack(fill="x", padx=10, pady=10)
        
        tk.Button(btn_frame, text="Save & Update Checklist", 
                 command=lambda: self._save_review(dialog, checklist_path),
                 bg='#059669', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=20, pady=8).pack(side="left", padx=5)
        
        tk.Button(btn_frame, text="Cancel", command=dialog.destroy,
                 bg='#6b7280', fg='white', font=("Arial", 10, "bold"),
                 relief="flat", padx=20, pady=8).pack(side="left", padx=5)
    
    def _save_review(self, dialog: tk.Toplevel, checklist_path: str) -> None:
        """Save review results back to checklist."""
        try:
            wb = load_workbook(checklist_path)
            ws = wb.active
            
            # Find or create Result and Comments columns
            result_col = None
            comment_col = None
            
            # Look for existing columns
            for col_idx in range(1, 20):
                cell_value = ws.cell(1, col_idx).value
                if cell_value:
                    if 'result' in str(cell_value).lower():
                        result_col = col_idx
                    if 'comment' in str(cell_value).lower() or 'remark' in str(cell_value).lower():
                        comment_col = col_idx
            
            # Create columns if not found
            if not result_col:
                result_col = ws.max_column + 1
                ws.cell(1, result_col, value="Result")
            if not comment_col:
                comment_col = ws.max_column + 1
                ws.cell(1, comment_col, value="Comments")
            
            # Update results
            for widget_data in self.review_widgets:
                row = widget_data['item']['row']
                result = widget_data['result_var'].get()
                comment = widget_data['comment_entry'].get()
                
                ws.cell(row, result_col, value=result)
                if comment:
                    ws.cell(row, comment_col, value=comment)
            
            wb.save(checklist_path)
            
            messagebox.showinfo("Success", "Checklist updated successfully!")
            dialog.destroy()
            self.status.config(text="Checklist review saved")
            
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to update checklist:\n{e}")

    # ================================================================
    # EXPORT PDF FUNCTIONALITY
    # ================================================================
    
    def _export_pdf(self) -> None:
        """Export PDF with annotations."""
        if not self.pdf_document or not self.current_pdf_path:
            messagebox.showwarning("No PDF", "Please load a PDF first.")
            return
        
        if self.current_row is None or not self.columns:
            messagebox.showwarning("No Item", "Please search for an item first.")
            return
        
        item = str(self.current_row.get(self.columns.get('ITEM', ''), ''))
        safe_item = item.replace('/', '_').replace('\\', '_')
        
        # Create export folder
        base_folder = os.path.join(OUTPUT_DIR, safe_item)
        export_folder = os.path.join(base_folder, "annotated_pdfs")
        os.makedirs(export_folder, exist_ok=True)
        
        output_path = os.path.join(export_folder, f"{safe_item}_annotated.pdf")
        
        try:
            # Create a copy of the PDF
            doc = fitz.open(self.current_pdf_path)
            
            # Add annotations to each page
            for ann in self.annotations:
                if ann.get('type') == 'highlight':
                    page_num = ann.get('page', 0)
                    if page_num < len(doc):
                        page = doc[page_num]
                        points_page = ann.get('points_page', [])
                        
                        if len(points_page) >= 2:
                            color_key = ann.get('color', 'yellow')
                            rgb = self.highlighter_colors[color_key]['rgb']
                            color_normalized = (rgb[0]/255, rgb[1]/255, rgb[2]/255)
                            
                            # Draw line annotation
                            for i in range(len(points_page) - 1):
                                x1, y1 = points_page[i]
                                x2, y2 = points_page[i + 1]
                                
                                # Create line annotation
                                annot = page.add_line_annot(
                                    fitz.Point(x1, y1),
                                    fitz.Point(x2, y2)
                                )
                                annot.set_colors(stroke=color_normalized)
                                annot.set_border(width=15)
                                annot.update()
            
            # Save the annotated PDF
            doc.save(output_path)
            doc.close()
            
            self.status.config(text="PDF exported successfully")
            
            # Ask if user wants to open it
            response = messagebox.askyesno("Export Complete",
                f"PDF exported successfully!\n\nDo you want to open it now?")
            if response:
                os.startfile(output_path)
            
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export PDF:\n{e}")

    def _search(self) -> None:
        if self.df is None or self.columns is None:
            messagebox.showwarning("Not loaded", "Please load the Excel file first.")
            return

        item = self.item_input.get().strip()
        if not item:
            messagebox.showwarning("Missing input", "Please enter an ESA number to search.")
            return

        item_col = self.columns["ITEM"]
        filtered = self.df[self.df[item_col].astype(str).str.contains(item, case=False, na=False)]

        if filtered.empty:
            self.status.config(text="No matching records found.")
            self._clear_info()
            self._clear_pdf()
            return

        # Get the first match
        row = filtered.iloc[0]
        self.current_row = row
        
        # Display item details
        self._display_info(row)
        
        # Generate and open the checklist in background
        self._open_checksheet()
        
        # Display the drawing
        drawing_path = row.get(self.columns.get("DRAWING_FILE_PATH", ""), "")
        if drawing_path and drawing_path != "Not Found" and os.path.exists(drawing_path):
            self._display_pdf(drawing_path)
            self.status.config(text=f"Found: {item} | Drawing loaded successfully")
        else:
            self._clear_pdf()
            self.status.config(text=f"Found: {item} | Drawing not available")

    def _display_info(self, row) -> None:
        """Display item information in the info text widget."""
        self.info_text.config(state="normal")
        self.info_text.delete("1.0", "end")
        
        info = f"ITEM: {row.get(self.columns.get('ITEM', ''), 'N/A')}\n"
        info += f"DESCRIPTION: {row.get(self.columns.get('DESCRIPTION', ''), 'N/A')}\n"
        info += f"MANUFACTURER PART: {row.get(self.columns.get('MANUFACTURER_PART', ''), 'N/A')}\n"
        info += f"MANUFACTURER: {row.get(self.columns.get('MANUFACTURER', ''), 'N/A')}"
        
        self.info_text.insert("1.0", info)
        self.info_text.config(state="disabled")

    def _clear_info(self) -> None:
        """Clear the info display."""
        self.info_text.config(state="normal")
        self.info_text.delete("1.0", "end")
        self.info_text.config(state="disabled")

    def _open_checksheet(self) -> None:
        """Generate and open the prepopulated checklist in the background."""
        if self.current_row is None or self.columns is None:
            return
        
        # Get item details
        description = str(self.current_row.get(self.columns.get('DESCRIPTION', ''), ''))
        part_number = str(self.current_row.get(self.columns.get('MANUFACTURER_PART', ''), ''))
        supplier_name = str(self.current_row.get(self.columns.get('MANUFACTURER', ''), ''))
        item = str(self.current_row.get(self.columns.get('ITEM', ''), ''))
        
        # Select template based on description
        description_lower = description.lower()
        if "ss cabi" in description_lower:
            template_path = TEMPLATE_PATH_SS_CAB
            part_labels = ("Part No",)
            description_labels = ("Part Description",)
        elif "sjb" in description_lower:
            template_path = TEMPLATE_PATH_SJB
            part_labels = ("Part Number", "Part Numbers")
            description_labels = ("Description",)
        else:
            template_path = TEMPLATE_PATH_DEFAULT
            part_labels = ("Part Number", "Part Numbers")
            description_labels = ("Description",)
        
        # Generate output filename
        output_filename = f"Checklist_{item.replace('/', '_')}.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_filename)
        
        try:
            # Generate the checklist
            fill_excel_template(
                template_path=template_path,
                output_path=output_path,
                supplier_name=supplier_name,
                part_numbers=part_number,
                description=description,
                part_number_labels=part_labels,
                description_labels=description_labels,
            )
            # Open the generated checklist
            os.startfile(output_path)
            print(f"Checklist generated and opened: {output_filename}")
        except Exception as e:
            print(f"Could not generate/open checklist: {e}")

    def _display_pdf(self, pdf_path: str) -> None:
        """Display PDF in the canvas."""
        if not PDF_VIEWER_AVAILABLE:
            # Fallback: open PDF externally
            try:
                os.startfile(pdf_path)
                self.status.config(text="PDF opened externally")
                self._show_pdf_placeholder(os.path.basename(pdf_path))
            except Exception as e:
                messagebox.showerror("PDF Error", f"Failed to open PDF:\n{e}")
            return
        
        try:
            self.status.config(text="Loading PDF...")
            self.root.update()
            
            # Open PDF with PyMuPDF
            self.pdf_document = fitz.open(pdf_path)
            self.current_pdf_path = pdf_path
            self.current_page = 0
            self.zoom_level = 1.0
            self.manual_zoom = False  # Reset manual zoom
            self.annotations = []
            
            # Setup session folder
            self._setup_session_folder()
            
            # Check for existing session
            session_path = self._get_session_path()
            if session_path and os.path.exists(session_path):
                response = messagebox.askyesno("Resume Session",
                    "Found existing session. Do you want to resume it?")
                if response:
                    self._load_session_from_path(session_path)
            
            self._show_page()
            
            # Enable navigation buttons
            page_count = len(self.pdf_document)
            self.prev_btn.config(state="normal" if page_count > 1 else "disabled")
            self.next_btn.config(state="normal" if page_count > 1 else "disabled")
            
            self.status.config(text=f"Loaded PDF with {page_count} pages")
            
        except Exception as e:
            # If PyMuPDF fails, open externally
            try:
                os.startfile(pdf_path)
                self.status.config(text=f"PDF opened externally ({str(e)})")
                self._show_pdf_placeholder(os.path.basename(pdf_path))
            except Exception as e2:
                messagebox.showerror("PDF Error", f"Failed to load/open PDF:\n{e}\n{e2}")
                self.status.config(text="Failed to load PDF")
                self._clear_pdf()

    def _show_pdf_placeholder(self, filename: str) -> None:
        """Show a placeholder when PDF is opened externally."""
        self.canvas.delete("all")
        self.canvas.create_text(
            self.canvas.winfo_width() // 2,
            self.canvas.winfo_height() // 2,
            text=f"PDF opened externally:\n{filename}\n\nTo view PDFs in this window,\ninstall PyMuPDF: pip install pymupdf",
            font=("Arial", 12),
            justify="center"
        )
        self.page_label.config(text="PDF opened externally")

    def _show_page(self) -> None:
        """Display the current page with annotations."""
        if not self.pdf_document:
            return
        
        try:
            # Get current page and render it
            page = self.pdf_document[self.current_page]
            
            # Calculate appropriate zoom to fit canvas (only if not manually zoomed)
            if not self.manual_zoom:
                canvas_width = self.canvas.winfo_width()
                canvas_height = self.canvas.winfo_height()
                
                if canvas_width > 1 and canvas_height > 1:
                    page_rect = page.rect
                    width_scale = (canvas_width - 20) / page_rect.width
                    height_scale = (canvas_height - 20) / page_rect.height
                    self.zoom_level = min(width_scale, height_scale)
            
            # Update zoom label
            self._update_zoom_label()
            
            # Render page to pixmap
            mat = fitz.Matrix(self.zoom_level, self.zoom_level)
            pix = page.get_pixmap(matrix=mat)
            
            # Convert to PIL Image
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            self.current_page_image = img
            
            # Draw annotations on the image
            from PIL import ImageDraw
            draw = ImageDraw.Draw(img, 'RGBA')
            
            for ann in self.annotations:
                if ann.get('page') != self.current_page:
                    continue
                
                if ann.get('type') == 'highlight' and 'points_page' in ann:
                    points_page = ann['points_page']
                    if len(points_page) >= 2:
                        # Convert page coords to display coords
                        scale = self.zoom_level
                        points_display = [(x * scale, y * scale) for x, y in points_page]
                        
                        color_key = ann.get('color', 'yellow')
                        rgba = self.highlighter_colors[color_key]['rgba']
                        
                        # Draw thick semi-transparent line
                        stroke_width = max(15, int(15 * self.zoom_level))
                        for i in range(len(points_display) - 1):
                            x1, y1 = points_display[i]
                            x2, y2 = points_display[i + 1]
                            draw.line([x1, y1, x2, y2], fill=rgba, width=stroke_width)
            
            # Convert to PhotoImage
            self.current_photo = ImageTk.PhotoImage(img)
            
            # Clear canvas and display image
            self.canvas.delete("all")
            self.canvas.create_image(10, 10, anchor="nw", image=self.current_photo)
            self.canvas.config(scrollregion=self.canvas.bbox("all"))
            
            # Update page label
            self.page_label.config(text=f"Page {self.current_page + 1} of {len(self.pdf_document)}")
            
        except Exception as e:
            messagebox.showerror("Display Error", f"Failed to display page:\n{e}")

    def _prev_page(self) -> None:
        """Show previous page."""
        if self.pdf_document and self.current_page > 0:
            self.current_page -= 1
            self._show_page()

    def _next_page(self) -> None:
        """Show next page."""
        if self.pdf_document and self.current_page < len(self.pdf_document) - 1:
            self.current_page += 1
            self._show_page()

    def _clear_pdf(self) -> None:
        """Clear the PDF viewer."""
        self.canvas.delete("all")
        if self.pdf_document:
            self.pdf_document.close()
        self.pdf_document = None
        self.current_page = 0
        self.page_label.config(text="No document loaded")
        self.prev_btn.config(state="disabled")
        self.next_btn.config(state="disabled")


def main() -> None:
    root = tk.Tk()
    app = EssaLookupApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
