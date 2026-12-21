# REPLACE POLE - Enter new pole type and Pole Depth cols should BOTH be populated
# MAKE-READY - Guy and Anchor Standard: populated with Guard???? OR Afer Work is complete - Full Photo: includes insulator changed/new/spec OR guy installed/spec/add OR Before work is complete - Full Photo: suspect insulator
# NO WORK REQUIRED - After Work is complete - Full Photo: includes no work OR not/non suspect

##### MAKE SURE TO TRACK IN EXCEL POLE WORK DONE STATUS FOR DOUBLE CHECKING 


##### READ THE PDF AND ORGANIZE INSPECTION/POLE PHOTOS AND SAVE WITH FILENAME_POLE/SITE

import os  # NEW
import pymupdf
import io
from PIL import Image

file = "C:/Users/ShubhiBhoora/repositories/APEX-automation/test2.pdf"

# NEW: output folder named after the PDF, next to the PDF
output_folder = os.path.splitext(file)[0]          # .../APEX-automation/test2
os.makedirs(output_folder, exist_ok=True)

pdf_file = pymupdf.open(file)
beforeFull = False
beforeBarcode = False
afterFull = False

for page_index in range(len(pdf_file)):
    page = pdf_file.load_page(page_index)

    blocks = page.get_text("dict", sort=True)["blocks"]

    image_index = 0
    for block in blocks:
        if block["type"] == 0:  # text block
            text = "\n".join(
                "".join(span["text"] for span in line["spans"])
                for line in block["lines"]
            )
            print(text)
            t = "".join(text.split()).lower()  # remove spaces/newlines, lowercase
            if "beforeworkiscomplete-fullphoto" in t:
                beforeFull = True
            elif "beforeworkiscomplete-barcodephoto" in t:
                beforeBarcode = True
            elif "afterworkiscomplete-fullphoto" in t:
                afterFull = True
            # print( beforeFull , beforeBarcode, afterFull)

        elif block["type"] == 1:  # image block
            image_index += 1
            if page_index == 0:  # same as your original: skip page-1 images
                continue

            if beforeFull:
                beforeFull = False
                image_name = f"sitePhoto.{block['ext']}"
            elif beforeBarcode:
                beforeBarcode = False
                image_name = f"barcodePhoto.{block['ext']}"
            elif afterFull:
                afterFull = False
                image_name = f"basePole_siteDepart.{block['ext']}"
            else:
                image_name = f"image{page_index+1}_{image_index}.{block['ext']}"

            image_path = os.path.join(output_folder, image_name)  # NEW
            with open(image_path, "wb") as image_file:            # CHANGED: image_name -> image_path
                image_file.write(block["image"])

            # print(f"--------------------- [IMAGE: {image_path}]")  # marks where the image sits in the text