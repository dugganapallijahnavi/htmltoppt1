#!/usr/bin/env python3
"""
HTML to PowerPoint Converter - GUI Application
Simple graphical interface for converting HTML files to PowerPoint.
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import scrolledtext
import threading
from html_to_ppt_converter import HTMLToPPTConverter


class HTMLToPPTGUI:
    """GUI application for HTML to PowerPoint conversion."""
    
    def __init__(self, root):
        self.root = root
        self.root.title("HTML to PowerPoint Converter")
        self.root.geometry("600x400")
        self.root.resizable(True, True)
        
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar()
        
        self._create_widgets()
        
    def _create_widgets(self):
        """Create GUI widgets."""
        # Title
        title_label = tk.Label(
            self.root,
            text="HTML to PowerPoint Converter",
            font=("Arial", 16, "bold"),
            pady=10
        )
        title_label.pack()
        
        # Input file frame
        input_frame = tk.Frame(self.root, pady=10)
        input_frame.pack(fill=tk.X, padx=20)
        
        tk.Label(input_frame, text="Input HTML File:", width=15, anchor='w').pack(side=tk.LEFT)
        tk.Entry(input_frame, textvariable=self.input_file, width=40).pack(side=tk.LEFT, padx=5)
        tk.Button(input_frame, text="Browse...", command=self._browse_input).pack(side=tk.LEFT)
        
        # Output file frame
        output_frame = tk.Frame(self.root, pady=10)
        output_frame.pack(fill=tk.X, padx=20)
        
        tk.Label(output_frame, text="Output PPT File:", width=15, anchor='w').pack(side=tk.LEFT)
        tk.Entry(output_frame, textvariable=self.output_file, width=40).pack(side=tk.LEFT, padx=5)
        tk.Button(output_frame, text="Browse...", command=self._browse_output).pack(side=tk.LEFT)
        
        # Convert button
        button_frame = tk.Frame(self.root, pady=20)
        button_frame.pack()
        
        self.convert_btn = tk.Button(
            button_frame,
            text="Convert to PowerPoint",
            command=self._convert,
            bg="#4472c4",
            fg="white",
            font=("Arial", 12, "bold"),
            padx=20,
            pady=10,
            cursor="hand2"
        )
        self.convert_btn.pack()
        
        # Progress bar
        self.progress = ttk.Progressbar(
            self.root,
            mode='indeterminate',
            length=400
        )
        self.progress.pack(pady=10)
        
        # Status/Log area
        log_label = tk.Label(self.root, text="Status:", font=("Arial", 10, "bold"))
        log_label.pack(anchor='w', padx=20, pady=(10, 0))
        
        self.log_text = scrolledtext.ScrolledText(
            self.root,
            height=8,
            width=70,
            state='disabled',
            wrap=tk.WORD
        )
        self.log_text.pack(padx=20, pady=5, fill=tk.BOTH, expand=True)
        
        # Footer
        footer = tk.Label(
            self.root,
            text="Supports: Text, Tables, Lists, and Images",
            font=("Arial", 8),
            fg="gray"
        )
        footer.pack(pady=5)
        
    def _browse_input(self):
        """Browse for input HTML file."""
        filename = filedialog.askopenfilename(
            title="Select HTML File",
            filetypes=[("HTML Files", "*.html *.htm"), ("All Files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            # Auto-suggest output filename
            if not self.output_file.get():
                base_name = os.path.splitext(filename)[0]
                self.output_file.set(base_name + ".pptx")
    
    def _browse_output(self):
        """Browse for output PowerPoint file."""
        filename = filedialog.asksaveasfilename(
            title="Save PowerPoint As",
            defaultextension=".pptx",
            filetypes=[("PowerPoint Files", "*.pptx"), ("All Files", "*.*")]
        )
        if filename:
            self.output_file.set(filename)
    
    def _log(self, message):
        """Add message to log."""
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        self.root.update_idletasks()
    
    def _clear_log(self):
        """Clear log."""
        self.log_text.config(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state='disabled')
    
    def _convert(self):
        """Convert HTML to PowerPoint."""
        input_path = self.input_file.get()
        output_path = self.output_file.get()
        
        # Validate inputs
        if not input_path:
            messagebox.showerror("Error", "Please select an input HTML file.")
            return
        
        if not output_path:
            messagebox.showerror("Error", "Please specify an output PowerPoint file.")
            return
        
        if not os.path.exists(input_path):
            messagebox.showerror("Error", f"Input file not found: {input_path}")
            return
        
        # Check if output exists
        if os.path.exists(output_path):
            if not messagebox.askyesno("Confirm", f"Output file already exists. Overwrite?"):
                return
        
        # Run conversion in separate thread
        thread = threading.Thread(target=self._do_conversion, args=(input_path, output_path))
        thread.daemon = True
        thread.start()
    
    def _do_conversion(self, input_path, output_path):
        """Perform the actual conversion."""
        try:
            # Disable button and start progress
            self.convert_btn.config(state='disabled')
            self.progress.start(10)
            self._clear_log()
            
            self._log("Starting conversion...")
            self._log(f"Input: {input_path}")
            self._log(f"Output: {output_path}")
            self._log("")
            
            # Convert
            converter = HTMLToPPTConverter()
            
            # Monkey-patch print to capture output
            import builtins
            original_print = builtins.print
            
            def custom_print(*args, **kwargs):
                message = ' '.join(str(arg) for arg in args)
                self._log(message)
                original_print(*args, **kwargs)
            
            builtins.print = custom_print
            
            try:
                converter.convert(input_path, output_path)
                self._log("")
                self._log("✓ Conversion completed successfully!")
                messagebox.showinfo("Success", "PowerPoint presentation created successfully!")
            finally:
                builtins.print = original_print
            
        except Exception as e:
            self._log(f"✗ Error: {str(e)}")
            messagebox.showerror("Error", f"Conversion failed: {str(e)}")
        
        finally:
            # Re-enable button and stop progress
            self.progress.stop()
            self.convert_btn.config(state='normal')


def main():
    """Main entry point for GUI application."""
    root = tk.Tk()
    app = HTMLToPPTGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
