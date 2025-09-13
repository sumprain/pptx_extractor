import os
import io
import tkinter as tk
from tkinter import filedialog, messagebox
from pptx import Presentation
from datetime import date

# --- Core Extraction Logic (Unchanged) ---

def extract_pptx_content(pptx_path):
    """
    Extracts images and tables from a .pptx file.

    Images are saved to a 'fig/' directory.
    Tables are converted to Markdown and saved in 'tables.md'.
    """
    if not os.path.exists(pptx_path):
        return "Error: File not found."

    try:
        # Create output directory for figures if it doesn't exist
        output_fig_dir = 'fig'
        os.makedirs(output_fig_dir, exist_ok=True)

        # Open the PowerPoint file
        prs = Presentation(pptx_path)

        markdown_tables = []
        image_count = 0

        # Iterate through each slide
        for i, slide in enumerate(prs.slides):
            slide_header_written = False
            
            # Iterate through each shape in the slide
            for shape in slide.shapes:
                # --- Image Extraction ---
                if hasattr(shape, 'image'):
                    image_count += 1
                    image = shape.image
                    image_bytes = image.blob
                    
                    # Construct image filename
                    image_filename = f'image_{image_count}.{image.ext}'
                    image_path = os.path.join(output_fig_dir, image_filename)
                    
                    # Save the image
                    with open(image_path, 'wb') as f:
                        f.write(image_bytes)

                # --- Table Extraction ---
                if shape.has_table:
                    if not slide_header_written:
                        markdown_tables.append(f"### Table(s) from Slide {i + 1}\n")
                        slide_header_written = True

                    table = shape.table
                    
                    # Build Markdown header
                    header = [cell.text.replace('|', '\\|') for cell in table.rows[0].cells]
                    markdown_tables.append(f"| {' | '.join(header)} |")
                    
                    # Build Markdown separator
                    separator = ['---'] * len(header)
                    markdown_tables.append(f"| {' | '.join(separator)} |")
                    
                    # Build Markdown rows
                    for row in list(table.rows)[1:]:
                        row_data = [cell.text.replace('|', '\\|').replace('\n', ' ') for cell in row.cells]
                        markdown_tables.append(f"| {' | '.join(row_data)} |")
                    
                    markdown_tables.append("\n") # Add a blank line between tables

        # Write the collected markdown tables to a file
        with open('tables.md', 'w', encoding='utf-8') as f:
            f.write('\n'.join(markdown_tables))

        # Handle cases where nothing was found
        if image_count == 0 and not any("###" in s for s in markdown_tables):
             return "Extraction Complete.\n\nNo images or tables were found in the presentation."

        return f"Extraction Complete!\n\n- Found and saved {image_count} images in the 'fig/' folder.\n- Converted tables have been saved in 'tables.md'."

    except Exception as e:
        return f"An error occurred: {e}"

# --- GUI Application ---

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("PPTX Extractor")
        self.root.geometry("400x200") # Increased height for new buttons
        
        self.filepath = None

        # Main frame for primary controls
        main_frame = tk.Frame(root, padx=10, pady=10)
        main_frame.pack(expand=True)

        # Label for instructions
        self.label = tk.Label(main_frame, text="Select a .pptx file to extract its content.")
        self.label.pack(pady=5)

        # Button to select file
        self.select_button = tk.Button(main_frame, text="Select .pptx File", command=self.select_file)
        self.select_button.pack(pady=5)

        # Button to start processing
        self.process_button = tk.Button(main_frame, text="Extract Images & Tables", command=self.process, state=tk.DISABLED)
        self.process_button.pack(pady=10)

        # Frame for secondary buttons (Help, About)
        bottom_frame = tk.Frame(root)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=5)

        # Help button
        self.help_button = tk.Button(bottom_frame, text="Help", command=self.show_help)
        self.help_button.pack(side=tk.LEFT, padx=5)

        # About button
        self.about_button = tk.Button(bottom_frame, text="About", command=self.show_about)
        self.about_button.pack(side=tk.RIGHT, padx=5)


    def select_file(self):
        # Open file dialog to select a .pptx file
        self.filepath = filedialog.askopenfilename(
            title="Select a PowerPoint Presentation",
            filetypes=(("PowerPoint files", "*.pptx"), ("All files", "*.*"))
        )
        if self.filepath:
            filename = os.path.basename(self.filepath)
            self.label.config(text=f"Selected: {filename}")
            self.process_button.config(state=tk.NORMAL) # Enable the process button
        else:
            self.label.config(text="No file selected.")
            self.process_button.config(state=tk.DISABLED)

    def process(self):
        if self.filepath:
            self.label.config(text="Processing... Please wait.")
            self.root.update_idletasks()
            result = extract_pptx_content(self.filepath)
            messagebox.showinfo("Result", result)
            self.label.config(text="Select another .pptx file to extract.")
            self.process_button.config(state=tk.DISABLED)
            self.filepath = None

    def show_help(self):
        """Displays a help message box with instructions."""
        help_text = """How to use the application:

1. Click the 'Select .pptx File' button to choose your PowerPoint presentation.

2. Once a file is selected, its name will appear. Click the 'Extract Images & Tables' button.

3. The application will process the file. A confirmation message will appear when it is done.

4. In the same folder where this application is located, you will find:
   - A 'fig' folder containing all extracted images.
   - A 'tables.md' file containing all tables in Markdown format."""
        messagebox.showinfo("Help", help_text)

    def show_about(self):
        """Displays an about message box with application info."""
        # Get today's date and format it
        today_formatted = date.today().strftime("%B %d, %Y")
        
        about_text = f"""App Name: Figure and Table extractor from PPTX
Author: Dr Suman Kumar
Version: 1.0.0
Date: {today_formatted}"""
        messagebox.showinfo("About", about_text)


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
