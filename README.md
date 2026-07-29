We have created a free tool to convert Squarespace data into BigCommerce-compatible format.
You can use this tool to convert your product, customer, and order data into files that are ready to import into BigCommerce.
Once converted, you can upload the product and customer files directly through BigCommerce's own Import screens. Orders need one extra step, covered in Step 6 below, since BigCommerce has no built-in order importer.

Please see the detailed instructions at: **https://firstwireapp.com/blog/squarespace-to-bigcommerce-migration-free-tool/**

See the code and guide below.


**Step 1 — Install Python (one-time setup)**

Python is the free program that runs the script. If you already have Python installed, skip to Step 2.
1.	Go to python.org/downloads in your web browser.
2.	Click the yellow “Download Python” button.
3.	Open the downloaded file and run the installer.

**Important**

On the first install screen, tick the box that says
“Add Python to PATH” before clicking Install.

4.	Click Install Now and wait for it to finish.

To check it worked, open your terminal (Command Prompt on Windows, Terminal on Mac) and type:
python --version

If you see a version number like “Python 3.12.0”, you are ready for Step 2.


**Step 2 — Install the Required Add-ons**

The script needs two free add-on packages to read CSV/Excel files. Open your terminal and type this single line:
pip install pandas openpyxl

Press Enter and wait a few seconds for it to finish. You only need to do this once.


**Step 3 — Save Your Files in One Folder**

Create a new folder on your Desktop (for example, “Squarespace-to-Bc”).
Inside it, create another folder called “input” — this is where all your Squarespace export files will go.
Your folder structure should look like this:
Squarespace-to-Bc/
  squarespace_to_bc_converter.py
  input/
    squarespace_products.csv
    squarespace_customers.csv
    squarespace_orders.csv

Place the script file directly inside “Squarespace-to-Bc”, and place your Squarespace exports inside the “input” folder:

•	input/squarespace_products.csv  (your Squarespace product export — if migrating products; Commerce → Inventory → Export)

•	input/squarespace_customers.csv  (your Squarespace customer export — if migrating customers; use a Contacts/Customers export if you have one. If not, a customer list can often be built from unique billing names/emails in your Orders export instead — that's a manual step, not something this script does automatically)

•	input/squarespace_orders.csv  (your Squarespace order export — if migrating orders; Commerce → Orders → Export. Squarespace's order export closely mirrors Shopify's own format, so this converter's order handling leans on that similarity.)

You do not need all three files. Only include the ones you want to convert. Any file name is accepted as long as it contains the word "product", "customer", or "order" somewhere in it.


**Step 4 — Run the Script**

5.	Open your terminal.
6.	Navigate to the folder you created. For example:
cd Desktop/Squarespace-to-Bc
7.	Run the script by typing:

python squarespace_to_bc_converter.py

The script automatically finds files in the input folder by name and converts whichever ones it finds — products, customers, and orders together in one run. If a file for a data type isn't found there, it will ask you to type a path for it; press Enter with nothing typed to skip that data type entirely.

If you'd rather convert just one file at a time instead of the whole input folder, you can also run:

python squarespace_to_bc_converter.py --file input/squarespace_products.csv  (converts only that one file; the script figures out whether it's products/customers/orders from the file name)


**Step 5 — Find Your Converted Files**

Once the script finishes, it creates a new folder called “bigcommerce_output” inside your project folder. Open it to find:

File Name	What It Contains
bigcommerce_products.csv	Your products, ready to import in BigCommerce Admin → Products → Import
bigcommerce_customers.csv	Your customer profiles, ready to import in BigCommerce Admin → Customers → Import
bigcommerce_addresses_bulk_import.csv	Customer addresses (only created if any customer has one) — for whichever bulk-import app you use, not a direct BigCommerce import
bigcommerce_orders.csv	Your orders, in BigCommerce's own native order-export format — for whichever import path you use, since BigCommerce has no built-in order importer

Customer addresses are deliberately kept out of bigcommerce_customers.csv. Across repeated real imports, BigCommerce's own Customer Import rejected every row that included an address, regardless of country format, while address-less rows always succeeded. Addresses are written to bigcommerce_addresses_bulk_import.csv instead.


**Step 6 — Import Into BigCommerce**

Products

8.	In BigCommerce Admin, go to Products → Import.
9.	Choose the file bigcommerce_products.csv and click Next.
10.	Map columns if prompted (BigCommerce should auto-match most fields, including Category), then click Next and Import.

Customers

11.	In BigCommerce Admin, go to Customers → Import.
12.	Choose the file bigcommerce_customers.csv and click Next.
13.	Map columns if prompted, then click Next and Import.

Orders (needs an extra step — read this first)

BigCommerce does not allow orders to be imported through its own Admin — there is no Orders → Import screen anywhere in BigCommerce. bigcommerce_orders.csv is built to match BigCommerce's own native order export format exactly, so it's ready for whichever path you use:

•	Check BigCommerce's App Marketplace (Apps → Marketplace → Data Transfer/Migration Services) for an app that accepts a native-format order CSV upload, or

•	Enter orders manually if you only have a handful.


**Troubleshooting — Common Questions**

Problem - Solution

“python is not recognized”	Reinstall Python and make sure to tick “Add Python to PATH”

“No module named pandas”	Run: pip install pandas openpyxl

File not found	Make sure the CSV file is in the same folder structure as described in Step 3, and that you typed the correct command as mentioned in Step 4

“Cannot find a product 'name' column” error	Your file isn't a genuine Squarespace product export — re-export from Commerce → Inventory → Export

“Cannot find an 'Order ID' column” error	Your file isn't a genuine Squarespace order export — re-export from Commerce → Orders → Export

“Could not match these expected fields” warning	The script prints the actual column names it found in your file right below this warning — the affected fields will be blank in the output

Duplicate SKUs warning during product conversion	Two or more different products share the same SKU in your Squarespace data. The script automatically renames every duplicate after the first one (adding -DUP2, -DUP3, etc.) so nothing collides on import — but you should fix the real SKU in Squarespace and re-run when convenient

“Invalid Address Country” when importing customers	This is expected — customer addresses are intentionally left out of the main import file (see Step 5)

No customer export available	Build a customer list from unique billing emails in your Orders export instead (see Step 3) — Squarespace doesn't always have a dedicated customer export

Order Currency Code shows USD but my store uses another currency	The script couldn't find a currency column in your export — check the terminal warning, and fill that column in by hand if needed

Quick Reference — Every Time You Run It

1. Open terminal in your project folder
2. Type: python squarespace_to_bc_converter.py
3. Find your results in the bigcommerce_output folder

That's it — no coding required. If you run into any issue not listed above, check that your CSV files were exported correctly from Squarespace and try again.

At FirstWire, we can do the complete migration and make sure that your new Shopify store is setup properly and optimized for Design, User Experience, Performance, SEO and CRO.

Please Contact Us for a custom proposal at https://firstwireapp.com/get-a-quotation/

You can also check our other Shopify Services at https://firstwireapp.com/e-commerce/shopify/
