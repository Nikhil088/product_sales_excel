# Product_Sales_Excel
- An excel project demonstrating the use of Standard Excel formulas.
- Here are data cleaning steps I performed on the excel file product_sales.
---
**Task-1: Cleaning Bad Data**
- Orders:
    - Eliminated duplicate 'order_id' to prevent double-counting in data analysis.
        - Data Tools > Remove duplicates in order_id column.
    - Converted the data type of 'product_id' from number to Text.

	- To address data entry issues, replaced the incorrect entries in the 'qty' field that end with "Q" and appended the corrected values as necessary.
        - Replaced the "Q" with ""

	- Substituted empty values in the 'qty' column with the text 'Not Available'.
        - Checked if value is NULL, and replace with "Not Available"

- Products:
    - Removed all the extra leading and trailing spaces in product_name. 
        - Used TRIM function to remove leading and trailing spaces.

    - Split the 'price (in Rs)' column at the '₹' symbol and extract the numerical values. 
        - Have split the columns using text to column with fixed width.

	- Renamed the columns appropriately after completing this task.
    

- Customers:

	- Converted all customer names to lowercase using lower function.

	- Copied all customer name values, then pasted them permanently using 'Paste Special' -> 'Values'.
    


**Task-2: Merging Data**

- Use the VLOOKUP() function to retrieve all the customer names that correspond to their respective 'customer_id' listed in the orders table.
    - Used this formula "=VLOOKUP([@[customer_id]],customers[#All],2,FALSE)" to retrieve customer names.

- Use the INDEX-MATCH() function to retrieve all the product names that correspond to their respective 'product_id' listed in the orders table.
    - used this formula "=INDEX(products,MATCH([@[product_id]],products[product_id],0),MATCH("product_name",products[#Headers],0))" to populate product names as specified.

- Use XLOOKUP() to obtain the corresponding 'price (in Rs)' of the products listed in the orders table.
    - used this formula "=XLOOKUP([@[product_id]],products[product_id],products[Price(in INR)],"Not Available",0)" to populate product price as specified above

- Create a new column named "total_price" in the orders table that calculates the product of 'qty' and 'price (in INR)'
    - used "=[@[product_prices]]*[@qty]" this formula to find the total price of the products.
