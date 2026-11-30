# Footwear declarations

Keep `Footwear_Declaration.ipynb`, `footwear_declaration.py`, `missing_check.py` and `sent_log.csv` in the same folder, on the work laptop
(it needs desktop Excel, Edge and your work sign-in). Open the notebook and run the cells in order.

Settings (email addresses, folders, button text, file-name rule) are at the top of `footwear_declaration.py`.

## Raw data from Looker
`run` starts by opening the Looker report (look 12870), setting Manifest Date to yesterday, running it and downloading
all results as `Moonboot-Alohas Footwear Declaration_yyyymmdd` into Downloads. It then uploads that file to the Raw Data
folder in SharePoint (a file with the same name is replaced) and only then runs the macro.
`python footwear_declaration.py looker` does only this step, which is useful for testing.

## "An earlier send was NOT confirmed"
Send was pressed, but the email could not be found in Sent Items. Look in Outlook:
- **It was sent:** move the PDF to the Sent folder in SharePoint yourself.
- **It was not sent:** delete the draft, then delete that file's SENDING line from `sent_log.csv` and run again.

## Sending a declaration again on purpose
Move the PDF from Sent back to the main folder and run again. Files that are still in Sent are never emailed again.

## FedEx's footwear requests
Cell 4 ends by searching Central OPS for FedEx emails asking for footwear information. Numbers not in Sent are emailed if
there is a PDF, otherwise added to Missing.xlsx. FedEx's rejections are ignored and nothing is moved out of Sent.
