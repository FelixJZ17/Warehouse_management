README for Warehouse_management

*****************************************
The app needs the following libraries: 
- pymupdf (preview pdfs)
- Pillow (images)
- pillow-heif (images from .heic (iPhone format)
- pandas (to read excel)
- openpyxl (excel work)
- reportlab (for pdf reports)

---------------------------------------------
Instructions
    1. Someone comes in the morning and collects the products. They leave a list in the 
    drawer of what the customers have requested, so that we can process it. They highlight
    every line for each product they take. 
    2. The warehouse place an asterisk (*) on the phisical sheets they left. That's records 
    which one require a PO (our retail stock). And it records that are from their (DIRECT STOCK)
    own stock (DIRECT) are left highlighted with nothing written. Products that do not have 
    stock are marked as N/A.
    3. We manually deduct DIRECT STOCK from Direct-stocktake-sheet (to have a quick idea).
    4. We scan the papersheets, and send them to Thiago (direct), and he does the POs for the 
    item mark with *
    5. We receive the POs and double check with the original papersheets we got in step 2.
    6. If everything is ok, the POs are sent to Administration to be invoced. 
    7. They pay the INVOICE. 

----------------------------------------------
AÑADIDOS: 
v1.00:


-------------------
Future improvements:

