#!/usr/bin/env python3
from tkinter import *
from tkinter import filedialog
from tkinter.messagebox import showinfo

from pathlib import Path

## File and Dir open function
def OpenDir():
    home = Path.home()
    dirpath = filedialog.askdirectory(initialdir=home)
    if dirpath != "":
        selected_dir.set(dirpath)
        lab['text'] = selected_dir.get()

def OpenFile():
    home = Path.home()
    filepath = filedialog.askopenfilename(initialdir=home,
                                          filetypes=[("Excel files", ".xlsx .xls")])
    if filepath != "":
        selected_file.set(filepath)
        lab1['text'] = selected_file.get()

root = Tk()
root.title("Подготовка копий заявлений")
root.geometry("500x170")
root.resizable(0, 0)

root.columnconfigure(index=1, weight=1)

selected_dir = StringVar(value="")
selected_file = StringVar(value="")

dir_select_button = Button(text="Обзор", command=OpenDir)
dir_select_button.grid(row=0, column=0, padx=4, pady=4)

file_select_button = Button(text="Обзор", command=OpenFile)
file_select_button.grid(row=1, column=0, padx=4, pady=4)

lab = Label(text="Выберите папку с заявлениями", bg="white")
lab.grid(row=0, column=1, padx=[0, 4], pady=4, sticky=EW)

lab1 = Label(text="Выберите таблицу с ответчиками", bg="white")
lab1.grid(row=1, column=1, padx=[0, 4], pady=4, sticky=EW)

lab3 = Label(text="Укажите МЧД", justify="left")
lab3.grid(row=4, column=0, pady=4)

entry = Entry(bg="white")
entry.grid(row=4, column=1, padx=[0, 4], pady=4, sticky=EW)

### Launch button and function
def DirInfo():
    showinfo(title="Не выбрана папка с заявлениями", message="Необходимо\
 выбрать папку с заявлениями")

def FileInfo():
    showinfo(title="Не выбрана таблица с ответчиками", message="Необходимо\
 выбрать таблицу с ответчиками")

def M4DInfo():
    showinfo(title="Не указана мачиночитаемая доверенность", message="Необходимо\
 указать номер машиночитаемой доверенности")

def TestVariable():
    return_flag = 1
    if selected_dir.get() == "":
        return_flag = 0
        DirInfo()
    elif selected_file.get() == "":
        return_flag = 0
        FileInfo()
    elif entry.get() == "":
        return_flag = 0
        M4DInfo()
    return return_flag

from pochta_class import LaunchPochta

def LaunchProgramm():
    if TestVariable():
        if LaunchPochta(selected_dir.get(), selected_file.get(), entry.get(), 1):
            showinfo(title="Обработка завершена", message="Обработка завершена")
        else:
            showinfo(title="Обработка не завершена", message="ОШИБКА. Обработка не завершена")

    

launch_button = Button(text="Запуск обработки", command=LaunchProgramm)
launch_button.grid(row=6, column=0, columnspan=2, pady=15)

root.mainloop()
