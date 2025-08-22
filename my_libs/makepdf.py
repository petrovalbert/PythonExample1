from pathlib import Path
import os

# Additional packages for pdf 
from pypdf import PdfReader, PdfWriter, Transformation, PageObject, PaperSize
from pypdf.generic import RectangleObject


def New_MakeSingle(dir_name: str, files: list, respond_info):
    #Recover this line
    old_file = os.path.abspath(dir_name + "/" + respond_info[0][0:27] + ".pdf")
    #new_file = os.path.abspath(dir_name + "/" + respond_info[0][0:27] + ".pdf")
    # Uncomment this line
    new_file = os.path.abspath(dir_name + "/" + respond_info[0])
    whom = respond_info[3] 
    where = respond_info[1] 

    #### Using pypdf for rotate and scale pages

    A4_w = PaperSize.A4.width
    A4_h = PaperSize.A4.height
    A5_w = PaperSize.A5.width
    A5_h = PaperSize.A5.height
    scale_factor = min(A5_h/A4_h, A5_w/A4_w)

    transform1 = Transformation().scale(scale_factor, scale_factor).translate(-A4_h, 0).rotate(-90)
    transform2 = Transformation().scale(scale_factor, scale_factor).translate(-A4_h/2, 0).rotate(-90)

    writer = PdfWriter()

    pdf = PdfReader(old_file)

    for x in range(0, len(pdf.pages), 2):
        page_A4 = PageObject.create_blank_page(width=A4_w, height=A4_h)
        page = pdf.pages[x]
        page.add_transformation(transform1)
        page.cropbox = RectangleObject((0, 0, A4_w, A4_h))  
        page.mediabox = page_A4.mediabox
        page_A4.merge_page(page)

        try:
            page = pdf.pages[x + 1]
            page.add_transformation(transform2)
            page.cropbox = RectangleObject((0, 0, A4_w, A4_h))  
            page.mediabox = page_A4.mediabox
            page_A4.merge_page(page)
        except:
            pass

        writer.add_page(page_A4)
            
    
    # Add last blank page for address block
    page_A4 = PageObject.create_blank_page(width=A4_w, height=A4_h)
    writer.add_page(page_A4)

    writer.write(new_file)

def AppendAddr(dir_name, files, common_list):
    sorted_common_list = sorted(common_list, key=lambda common_list: common_list[18], reverse=True) 
    for x in sorted_common_list:
        New_MakeSingle(dir_name, files, x)
