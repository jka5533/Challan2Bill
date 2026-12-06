# Challan2Bill
Reads handwritten delivery challans and types the items and quantities into Mark Accounting sales bills.

Challan2Bill Bot - Jay Kay Associates
Reads handwritten delivery challans and types the items and quantities
into Mark Accounting sales bills.

In this folder
  Start Challan2Bill Bot.bat   double-click to open
  challan2bill.py              the program
  Product_List.xlsx            item code list (replace with a new export when items change)
  api_key.txt                  your Anthropic API key (keep it private)
  learned_codes.json           corrections the bot has learned (created automatically)
  Tutorial                     step-by-step pictures

First time on a PC
  1. Install Python from python.org (tick "Add python.exe to PATH").
  2. Paste your API key into api_key.txt (starts with sk-ant-) and save.
  3. Double-click Start Challan2Bill Bot.bat.

Daily use
  1. Mark Accounting: fill the bill header, click the Item search bar.
  2. Copy the challan photo (WhatsApp: right-click > Copy), then press Ctrl+V in the bot.
  3. Check the list: red = must fix, yellow = please check.
     Double-click an Item Code or Qty to change it.
  4. Click "Type into bill". Then do rates, discounts and save as usual.

Good to know
  - Emergency stop: move the mouse to the top-left corner of the screen.
  - Yellow "Check in bill" lines: after typing, confirm the right item was picked.
  - Your corrections are remembered and shared with every PC using this Drive folder.
 
