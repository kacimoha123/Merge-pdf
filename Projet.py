import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from PyPDF2 import PdfMerger
from pdf2docx import Converter
import comtypes.client  # Windows only (pour PowerPoint)

def merge_pdfs_in_folders():
    dossier_racine = filedialog.askdirectory(title="Choisissez le dossier contenant les sous-dossiers")
    if not dossier_racine:
        return

    combo_values = []
    combo_box['values'] = combo_values
    combo_box.set('Aucun fichier encore traité')

    total_pdfs = sum(
        len([f for f in os.listdir(os.path.join(dossier_racine, d)) if f.lower().endswith(".pdf")])
        for d in os.listdir(dossier_racine)
        if os.path.isdir(os.path.join(dossier_racine, d))
    )

    if total_pdfs == 0:
        messagebox.showinfo("Aucun PDF", "Aucun fichier PDF trouvé dans les sous-dossiers.")
        return

    current_pdf = 0
    compteur = 0

    for sous_dossier in os.listdir(dossier_racine):
        chemin_complet = os.path.join(dossier_racine, sous_dossier)
        if os.path.isdir(chemin_complet):
            fichiers_pdf = sorted([f for f in os.listdir(chemin_complet) if f.lower().endswith(".pdf")])
            if fichiers_pdf:
                merger = PdfMerger()
                for pdf_file in fichiers_pdf:
                    path_pdf = os.path.join(chemin_complet, pdf_file)
                    merger.append(path_pdf)

                    fichier_info = f"{sous_dossier}/{pdf_file}"
                    combo_values.append(fichier_info)
                    combo_box['values'] = combo_values
                    combo_box.set(fichier_info)

                    current_pdf += 1
                    progress = int((current_pdf / total_pdfs) * 100)
                    progress_var.set(progress)
                    progress_bar.update_idletasks()

                output_filename = f"{sous_dossier}.pdf"
                output_path = os.path.join(chemin_complet, output_filename)
                merger.write(output_path)
                merger.close()
                compteur += 1

    progress_var.set(100)
    progress_bar.update_idletasks()
    messagebox.showinfo("Terminé", f"Fusion terminée pour {compteur} dossier(s).")

def convertir_pdf():
    fichier_pdf = filedialog.askopenfilename(title="Choisissez un fichier PDF", filetypes=[("Fichiers PDF", "*.pdf")])
    if not fichier_pdf:
        return

    def lancer_conversion(format_choisi):
        output_path = filedialog.asksaveasfilename(defaultextension=f".{format_choisi}",
                                                   filetypes=[(f"{format_choisi.upper()} File", f"*.{format_choisi}")],
                                                   title="Enregistrer sous")
        if not output_path:
            return

        if format_choisi == "docx":
            try:
                cv = Converter(fichier_pdf)
                cv.convert(output_path, start=0, end=None)
                cv.close()
                messagebox.showinfo("Succès", f"PDF → Word terminé :\n{output_path}")
            except Exception as e:
                messagebox.showerror("Erreur", f"Erreur : {str(e)}")
        elif format_choisi == "pptx":
            try:
                powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
                powerpoint.Visible = 1
                presentation = powerpoint.Presentations.Open(fichier_pdf, WithWindow=False)
                presentation.SaveAs(output_path, FileFormat=24)
                presentation.Close()
                powerpoint.Quit()
                messagebox.showinfo("Succès", f"PDF → PowerPoint terminé :\n{output_path}")
            except Exception as e:
                messagebox.showerror("Erreur", f"Erreur : {str(e)}")

    choix_fenetre = tk.Toplevel(app)
    choix_fenetre.title("Format de conversion")
    choix_fenetre.geometry("300x120")
    choix_fenetre.resizable(False, False)

    tk.Label(choix_fenetre, text="Convertir le PDF vers :", font=("Arial", 11)).pack(pady=10)
    tk.Button(choix_fenetre, text="📝 Word (.docx)", command=lambda: [choix_fenetre.destroy(), lancer_conversion("docx")],
              bg="#2196F3", fg="white", font=("Arial", 10)).pack(pady=5)
    tk.Button(choix_fenetre, text="📊 PowerPoint (.pptx)", command=lambda: [choix_fenetre.destroy(), lancer_conversion("pptx")],
              bg="#FF5722", fg="white", font=("Arial", 10)).pack(pady=5)

# Interface principale
app = tk.Tk()
app.title("Fusion & Conversion PDF")
app.geometry("600x400")
app.resizable(False, False)

tk.Label(app, text="Fusionner les PDF par dossier ou convertir un PDF en Word/PPTX", font=("Arial", 11), pady=10).pack()
tk.Button(app, text="📁 Lancer la fusion", command=merge_pdfs_in_folders,
          bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=8).pack(pady=10)
tk.Button(app, text="🧩 Convertir un PDF", command=convertir_pdf,
          bg="#607D8B", fg="white", font=("Arial", 12), padx=20, pady=8).pack(pady=10)

tk.Label(app, text="Fichier PDF actuellement traité :", font=("Arial", 10)).pack(pady=(10, 0))
combo_box = ttk.Combobox(app, width=60, state="readonly", font=("Arial", 10))
combo_box.pack(pady=5)

tk.Label(app, text="Progression :", font=("Arial", 10)).pack(pady=(15, 0))
progress_var = tk.IntVar()
progress_bar = ttk.Progressbar(app, length=400, mode='determinate', variable=progress_var)
progress_bar.pack(pady=10)

app.mainloop()
