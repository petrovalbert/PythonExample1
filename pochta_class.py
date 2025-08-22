import os

from my_libs import moreexcelfunction
from my_libs import ruspostcoverletter

from pathlib import Path

class Pochta():

    def __init__(self, 
                 dir_name: str = "",
                 defend_file_name: str = "",
                 m4d: str = "",
                 pack_qty: int = 1):
        arguments = [dir_name, defend_file_name,
                     m4d, pack_qty]
        ## Convert arguments to full Path
        self.dir_name: str = arguments[0]
        self.file_name: str = arguments[1]
        self.m4d: str = arguments[2]
        self.qty: int = arguments[3]
        self.files = os.listdir(self.dir_name) # Make orders.pdf list
        ## Read defendants table and collect data to list
        self.defendants = moreexcelfunction.CollectDefendants(self.file_name)
        self.defendants = moreexcelfunction.SortToWarning(self.defendants)

        ## Add CheckSelf modules


    def print_fields(self):
        print(self.dir_name,
              self.file_name,
              self.m4d,
              self.qty)

    def dump_orders(self) -> bool:
        ruspostcoverletter.MakeLetter(
            self.dir_name,
            self.files,
            self.defendants,
            "cover_lettter.xlsx",
            1,
            50,
            self.m4d)
        return True


def LaunchPochta(dir_path: str,
                 file_path: str,
                 m4d: str,
                 qty: int) -> bool:
    task=Pochta(dir_path, file_path,
                m4d, qty)
    return task.dump_orders()
    
