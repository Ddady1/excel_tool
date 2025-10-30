from openpyxl import load_workbook
from openpyxl.styles.builtins import hyperlink
import subprocess
import tkinter as tk
from ctypes import windll
import ttkbootstrap as ttkb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Messagebox
from tkinter import filedialog



def change_links(file_path, old_part, new_part):
    wb = load_workbook(file_path) #r'C:\Users\dady\PycharmProjects\py.xlsx')
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink and old_part in cell.hyperlink.target:
                    old_link = cell.hyperlink.target
                    new_link = old_link.replace(old_part, new_part)
                    cell.hyperlink.target = new_link
                    #print(cell.hyperlink.target)


def exit_btn():
    window.destroy()

def browse_files():
    file_fqdn = filedialog.askopenfilename(initialdir='/', title='Select a file', filetypes=(("Excel files", "*.xls*"),))
    file_path_var.set(file_fqdn)
    file_browse_en.configure(textvariable=file_path_var)


window = ttkb.Window(themename='sandstone')
window.title('Excel Tool')
window.geometry('800x300+150+150')
#window.resizable()
#window.iconbitmap(img)

windll.shcore.SetProcessDpiAwareness(1)


file_path_var = ttkb.StringVar()
old_part_var = ttkb.StringVar()
new_part_var = ttkb.StringVar()


btn_exit = ttkb.Button(window, text='Exit', command=exit_btn)
btn_exit.place(x=20, y=250, width=70)


btn_go = ttkb.Button(window, text='GO!', style='success', command=change_links)
btn_go.place(x=700, y=250, width=70)

file_browse_lbl = ttkb.Label(window, text='Chosen file:')
file_browse_lbl.place(x=20, y=45)

file_browse_en = ttkb.Entry(window, textvariable=file_browse_lbl)
file_browse_en.configure(state='readonly')
file_browse_en.place(x=100, y=42, width=500)


btn_browse = ttkb.Button(window, text='Browse Files', command=browse_files)
btn_browse.place(x=650, y=41, width=120)






if __name__ == '__main__':
    window.mainloop()