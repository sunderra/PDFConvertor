import fitz
import tkinter as tk
from tkinter import filedialog as fd
from tkinter import ttk
from tkinter.ttk import Progressbar
from tkinter.messagebox import askokcancel,showinfo, WARNING
from tkinter import filedialog
from tkinter.simpledialog import askstring
from ttkthemes import ThemedTk


def makeTree(_root, cols):
   _tree = ttk.Treeview(_root)
   _tree.config(columns=cols, show='headings')
   for col in cols:
      _tree.column(col)
      _tree.heading(col, text=col, anchor=tk.W)

   scrollbar_y = ttk.Scrollbar(_root, command=_tree.yview)
   scrollbar_x = ttk.Scrollbar(_root, command=_tree.xview, orient=tk.HORIZONTAL)
   _tree.config(xscrollcommand=scrollbar_x.set, yscrollcommand=scrollbar_y.set)
   scrollbar_y.pack(fill=tk.Y, side=tk.RIGHT)
   scrollbar_x.pack(fill=tk.X, side=tk.BOTTOM)
   _tree.pack(fill=tk.BOTH, expand=True)

   return _tree

def populateTree(_tree):
   for idx in range(1,10):
      _tree.insert('', 'end', iid=f"'{idx}'", values=('dfjsjf fdfa sdfasdf asdf a sdfasd','fasdf asdf asdfa sdfasdf asdfa dfadf '))

if __name__ == "__main__":

    _root = ThemedTk(theme="blue")
    _root.title("PDF Convertor (c) S.Sunderarajan, 2025")
    _root.geometry("960x600")
    _root.withdraw()

    frame = tk.Frame(_root, width=125, height=30)
    frame.pack(side="top")

    style = ttk.Style()
    style.configure('W.TButton', foreground='black', font=('Helvetica', 12))
    style.configure("Custom1.Treeview", font=('Helvetica', 10))
    style.map('Custom1.Treeview', background=[('selected', '#3c3737')], foreground=[('selected', 'white')])

    #pb = ttk.Progressbar(_root, orient='horizontal',mode='indeterminate',length=280)
    _tree = makeTree(_root,('Col 1','Col 2'))
    populateTree(_tree)

    _root.deiconify()
    _root.mainloop()
'''

class Application(tk.Tk):
   def __init__(self):
      super().__init__()
      self.geometry('1280x720')
      self.tv = ttk.Treeview(self)
      columns = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H')
      self.tv.config(columns=columns, show='headings')
      for col in columns:
         self.tv.column(col)
         self.tv.heading(col, text=col, anchor=tk.W)
      scrollbar_y = ttk.Scrollbar(self, command=self.tv.yview)
      scrollbar_x = ttk.Scrollbar(self, command=self.tv.xview, orient=tk.HORIZONTAL)
      self.tv.config(xscrollcommand=scrollbar_x.set, yscrollcommand=scrollbar_y.set)
      scrollbar_y.pack(fill=tk.Y, side=tk.RIGHT)
      scrollbar_x.pack(fill=tk.X, side=tk.BOTTOM)
      self.tv.pack(fill=tk.BOTH, expand=True)


Application().mainloop()
'''