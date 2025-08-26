import os
from spire.xls.common import *
from spire.xls import *
from spire.pdf.common import *
from spire.pdf import *
from spire.doc.common import *
from spire.doc import *
from spire.xls import FileFormat as XLSFF
from spire.pdf import FileFormat as PDFFF
from spire.doc import FileFormat as DOCFF
import fitz
import tempfile

import tkinter as tk
from tkinter import filedialog as fd
from tkinter import ttk
from tkinter.ttk import Progressbar
from tkinter.messagebox import askokcancel,showinfo, WARNING
from tkinter import filedialog
from tkinter.simpledialog import askstring
from ttkthemes import ThemedTk


__TICK        = '\u2705'
__CROSS       = '\u274C'
_FILETYPES    = [[("Excel files", ".xlsx .xls")],
                 [("PDF files", ".pdf")],
                 [("Word files", ".doc .docx")]
                ]
_EXTENSIONS   = ['.xlsx','.pdf','.docx']
_PASSWORD     = ""

# --- Excel and WORD to PDF ---
def all_to_pdf(from_file, pdf_file,fromType):
    _error = None
    try:
        # FOR EXCEL inputs
        if fromType == 0:
            # Create a Workbook object
            workbook = Workbook()

            # Load an Excel document from file
            workbook.LoadFromFile(from_file)

            # Iterate through the worksheets in the workbook
            for sheet in workbook.Worksheets:
                # Get the PageSetup object
                pageSetup = sheet.PageSetup

                # Set page margins
                pageSetup.TopMargin = 0.3
                pageSetup.BottomMargin = 0.3
                pageSetup.LeftMargin = 0.3
                pageSetup.RightMargin = 0.3

            # Set worksheet to fit to page when converting
            workbook.ConverterSetting.SheetFitToPage = True

            # Convert all worksheets to PDF file
            workbook.SaveToFile(pdf_file, XLSFF.PDF)
            # Close the workbook
            workbook.Dispose()
        # This is for word
        elif fromType == 2:
            document = Document()
            document.LoadFromFile(from_file)
            document.SaveToFile(pdf_file, DOCFF.PDF)
            document.Close()

    except Exception as e:
        _error = e
    return _error

# --- PDF to Excel and WORD ---
def pdf_to_all(pdf_file, to_file, toType):
    global _PASSWORD
    _error = None
    try:
        # here we open the encrypted PDF and convert it to a TEMPORARY
        # DECRYPTED file for use
        doc = fitz.open(pdf_file)
        if doc.needs_pass:
            if _PASSWORD == "":
                _PASSWORD = askstring(title='Enter password',
                                prompt='Enter password:',
                                show='*')


            if doc.authenticate(_PASSWORD):
                pdf_file = 'temp__pdf.pdf'
                doc.save(pdf_file)
            else:
                raise Exception("Unable to open,wrong password!")

        # Load a PDF document
        pdf = PdfDocument()
        pdf.LoadFromFile(pdf_file)

        # toType=0 is for EXCEL xlsx
        if toType == 0:
            # Create an XlsxLineLayoutOptions object to specify the conversion options
            # Parameters: convertToMultipleSheet, rotatedText, splitCell, wrapText, overlapText
            #convertOptions = XlsxLineLayoutOptions(True, True, False, True, False)

            # Set the conversion options
            #pdf.ConvertOptions.SetPdfToXlsxOptions(convertOptions)

            # Save the PDF document to Excel XLSX format
            pdf.SaveToFile(to_file, PDFFF.XLSX)
        elif toType == 2:
            pdf.SaveToFile(to_file, PDFFF.DOCX)

        # Close the PDF document
        pdf.Close()
    except Exception as e:
        _error = e

    return _error

# --- LOCAL GUI FUNCTIONS ------
def makeTree(_root, cols):
    _tree = ttk.Treeview(_root)
    _tree.config(columns=cols, show='headings', height=20)
    for i in cols:
        _tree.heading(column=f'{i}',anchor=tk.CENTER, text=f'{i}')
        width = 250
        if i == 'Status':
            width=50
        _tree.column(column=f'{i}', width=width, anchor='w')

    scrollbar_y = ttk.Scrollbar(_root, command=_tree.yview)
    scrollbar_x = ttk.Scrollbar(_root, command=_tree.xview, orient=tk.HORIZONTAL)
    _tree.config(xscrollcommand=scrollbar_x.set, yscrollcommand=scrollbar_y.set)
    scrollbar_y.pack(fill=tk.Y, side=tk.RIGHT)
    scrollbar_x.pack(fill=tk.X, side=tk.BOTTOM)
    _tree.pack(fill=tk.BOTH)

    return _tree

def makeButtons(_root, _tree):
    btnxl2pdf  = ttk.Button(_root,style='W.TButton', text="Excel to PDF", width=15,command=lambda: convertFiles (_root,_tree,[0,1]))
    btnpdf2xl  = ttk.Button(_root, style='W.TButton',text="PDF to Excel", width=15, command=lambda: convertFiles(_root,_tree,[1,0]))
    btnpdf2word= ttk.Button(_root, style='W.TButton',text="PDF to Word", width=15, command=lambda: convertFiles(_root,_tree,[1,2]))
    btnword2pdf= ttk.Button(_root, style='W.TButton',text="Word to PDF", width=15, command=lambda: convertFiles(_root,_tree,[2,1]))

    btnxl2pdf.pack(side="left")
    btnxl2pdf.pack(padx=20, pady=10)

    btnpdf2word.pack(side="left")
    btnpdf2word.pack(padx=20, pady=10)

    btnpdf2xl.pack(side="left")
    btnpdf2xl.pack(padx=20, pady=10)

    btnword2pdf.pack(side="left")
    btnword2pdf.pack(padx=20, pady=10)


def confirm(message):
    answer = askokcancel(
        title='Confirm',
        message=message,
        icon=WARNING)
    if answer:
        return True
    else:
        showinfo(
            title='Cancelled',
            message='Operation cancelled')

    return False

def makeListBox(_root):
    scrollbarx = tk.Scrollbar(_root, orient=tk.HORIZONTAL)
    scrollbary = tk.Scrollbar(_root)
    lstObject  = tk.Listbox(_root, height = 10,
                                 width = 50,
                                 bg = "lightgrey",
                                 #activestyle = 'dotbox',
                                 fg = "red",
                                 yscrollcommand=scrollbary.set,
                                 xscrollcommand=scrollbarx.set)
    scrollbary.config(command=lstObject.yview)
    scrollbarx.config(command=lstObject.xview)
    return lstObject

def populateTree(_tree, idx,values):
    _tree.insert('', 'end', iid=f"'{idx}'", values=values)

def cleanTree(_tree):
    # clear up the Tree view
    for row in _tree.get_children():
        _tree.delete(row)

def getFiles(_root, fileTypes):
    return fd.askopenfilenames(parent=_root, title='Choose a file',filetypes=fileTypes)

def getOutFolder():
    return filedialog.askdirectory()

def checkFilesExist(__OUTPUT_PATH, tofileslist):
    filesname = os.listdir(__OUTPUT_PATH)
    for f in tofileslist:
        if f in filesname:
            return True
    return False

# CTYPE = [0,1]  is Excel to PDF
# CTYPE = [1,0] is PDF to Excel
# CTYPE = [2,1] is Word to PDF
# CTYPE = [1,2] is PDF to WORD
def convertFiles(_root,_tree, ctype):
    fromType = ctype[0]
    toType   = ctype[1]
    extFrom  = _EXTENSIONS[fromType]
    extTo    = _EXTENSIONS[toType]
    progress_var.set(0)

    cleanTree(_tree)
    # get the files you wish to process
    filez = getFiles(_root, _FILETYPES[fromType])
    if len(filez) == 0:
        return

    # put the names of selected files in the Tree
    # IDX is the item ID for the tree
    idx=1
    __input_path   = os.path.dirname(filez[0])
    to_files_list  = []
    for fileName in filez:
        from_file  = os.path.basename(fileName)
        to_file    = from_file.split('.')[0] + extTo
        to_files_list.append(to_file)
        values     = [__CROSS,from_file, to_file]
        populateTree(_tree,idx, values)
        idx = idx + 1
    _tree.pack(padx=10,pady=10)

    __OUTPUT_PATH = getOutFolder()
    if checkFilesExist(__OUTPUT_PATH,to_files_list):
        if not confirm("Output folder has similar files, will be overwritten, Ok?"):
            return

    if __OUTPUT_PATH != "":
        if confirm("Start conversion?"):
            progressbar.config(maximum=(idx-1))
            progressbar.pack()
            _root.update_idletasks()
            # create a status text widget and keep updating it in the loop
            for i in range(1,idx):
                _tree.set(f"'{i}'", column="Error", value="Working....")
                _root.update_idletasks()
                values    = _tree.item(f"'{i}'", option='values')
                from_file= f"{__input_path}\\{values[1]}"
                to_file  = f"{__OUTPUT_PATH}\\{values[2]}"

                if fromType == 1:
                    _error = pdf_to_all(from_file, to_file,toType)
                else:
                    _error = all_to_pdf(from_file, to_file, fromType)

                if _error is None:
                   progress_var.set(i)
                   _tree.set(f"'{i}'",column="Status",value=__TICK)
                   _tree.set(f"'{i}'",column="Error",value="Done")
                else:
                   _tree.set(f"'{i}'", column="Error", value=_error)
                _root.update_idletasks()
def on_closing():
    # Add any actions you want to perform before closing
    try:
        os.remove("temp__pdf.pdf")
    except Exception as e:
        pass

    _root.destroy()  # This line is crucial for closing the window

# ---- Main execution ---
if __name__ == "__main__":

    #_root = tk.Tk()
    _root = ThemedTk(theme="blue")
    _root.protocol("WM_DELETE_WINDOW", on_closing)
    _root.title("PDF Convertor v.1.1 (c) S.Sunderarajan, 2025")
    _root.geometry("960x600")
    _root.withdraw()

    frame = tk.Frame(_root, width=125, height=30)
    frame.pack(side="top")

    style = ttk.Style()
    style.configure('W.TButton', foreground='black', font=('Helvetica', 12))
    style.configure("Custom1.Treeview", font=('Helvetica', 10))
    style.map('Custom1.Treeview', background=[('selected', '#3c3737')], foreground=[('selected', 'white')])

    #pb = ttk.Progressbar(_root, orient='horizontal',mode='indeterminate',length=280)
    _tree = makeTree(_root,('Status','From','To','Error'))
    makeButtons(frame, _tree)

    progress_var = tk.IntVar()
    progressbar = ttk.Progressbar(_root, variable=progress_var)

    _root.deiconify()
    _root.mainloop()