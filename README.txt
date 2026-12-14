Challan Typer v1.2 - Jay Kay Associates
Reads handwritten delivery challans and types the items, quantities and rates
into Mark Accounting sales bills.

In this folder
  Start Challan Typer.bat      double-click to open
  challan_typer.py             the program
  Product_List.xlsx            item code list (replace with a new export when items change)
  Rates.xlsx                   saved rate per item, with date and time it was saved
                               (created automatically, you can edit it)
  api_key.txt                  your Anthropic API key (keep it private)
  learned_codes.json           corrections the bot has learned (created automatically)
  CHANGELOG.txt                what changed in each version

First time on a PC
  1. Install Python from python.org (tick "Add python.exe to PATH").
  2. Paste your API key into api_key.txt (starts with sk-ant-) and save.
  3. Double-click Start Challan Typer.bat.

Daily use
  1. Mark Accounting: fill the bill header, click the Item search bar.
  2. Copy the challan photo (WhatsApp: right-click > Copy), then press Ctrl+V in the bot.
  3. Check the list: red = must fix, yellow = please check.
     Double-click Item Code, Qty or Rate to change it.
     Rate: blank = keep the rate the bill shows. A rate you type is saved for next time.
  4. Click "Type into bill". Then check discounts and save as usual.

Good to know
  - Emergency stop: move the mouse to the top-left corner of the screen.
  - Close Rates.xlsx in Excel before typing a bill, or new rates can't be saved
    (they are kept and saved the next time).
  - Corrections and rates are shared with every PC using this Drive folder.
