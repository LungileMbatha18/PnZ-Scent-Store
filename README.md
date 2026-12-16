PnZ Scents: Static e-Commerce Website and Excel Stock Tracker

Author: Lungile Anele Mbatha
Track: Web Development and Design
Task: Static e-Commerce Website

A mobile-first online store for PnZ Scents (est. 2024), a South African fragrance brand, plus an Excel (VBA) stock and sales tracker for running the business behind it.

Website: customers browse 20 fragrances, build a cart, choose how they want to receive it, and send a prefilled order message to the business on WhatsApp. Payment and final confirmation are arranged on WhatsApp.
Excel tracker: the owner records what was made, what was sold, expenses and stock counts, and sees revenue, profit, best and slowest sellers and low-stock alerts. It is the business-side companion to the website: orders arrive on WhatsApp, then each sale is captured in the workbook.
Contents
File	Purpose
pnz-scents.html	The complete website. One self-contained file (HTML, CSS, JavaScript, images embedded).
PnZ_Stock_Tracker.xlsx	Excel workbook for stock, production, sales, expenses and profit.
PnZ_StockMacros.bas	VBA macros for the workbook (quick entry, stock take, alerts, backup).
PnZ_Scents_Walkthrough.mp4	Narrated screen recording of the site, start to finish.
Website features
Pages: Home, Shop, product pages, Cart, Checkout, About, Contact.
Home: hero with a mini slideshow of the fragrances, scent family tiles, the full collection, a "shop the look" photo, the founder section and a trust row.
Shop: search by name, sort by price, filter by scent family (Refreshing, Female, Oud/Unisex).
Cart: add, change quantity, remove; the subtotal is calculated from the product prices; the cart is kept after a page refresh (browser localStorage).
Checkout: name and contact number, then Delivery, The Courier Guy or Collection. Only the fields relevant to the chosen method are shown, and required fields are validated.
WhatsApp ordering: builds a readable order message (reference, products, subtotal, fee, total, customer and delivery details) and opens a wa.me link with the text URL-encoded. If the link is blocked, the message is shown for copying. The cart is not cleared, and the page says the order is only submitted once the customer sends the message.
Design: burnt orange and off-white, editorial serif headings, 2-column product grid on phones, light and dark mode, accessible form labels.
No payments on the site. No card or banking details are collected.
Fees as configured
Option	Fee
Collection	Free
Delivery within 10km	Free
Delivery 11km to 25km	R50
Further than 25km	Sent via The Courier Guy
The Courier Guy, Economy Road (2 to 3 business days)	R90
The Courier Guy, Overnight Courier (1 to 2 business days)	R130

Courier prices are starting rates for one small parcel, taken from published Courier Guy rates and South African shipping guides. They vary by destination, so the final fee is confirmed on WhatsApp and the checkout total is labelled an estimate.

Editing the website

Open pnz-scents.html in a text editor and find the block marked OWNER CONFIG near the top of the script.

To change	Edit
WhatsApp number	whatsapp (international format, no leading 0, for example 27638444079)
Announcement bar, hero text, founder blurb	announcement, hero, heart
Email and social links	email, social
Turn a fulfilment method on or off, change fees	fulfil (on, and the fee in each option)
Maximum quantity per line	maxQty
Products, names, prices	the L list and the price value in the product builder just below the config

The About page text is in the ABOUT and STORY constants. Replace the founder or hero photos by swapping the FOUNDER and HERO image data.

Running or hosting

It is a static site with no build step and no server. Open pnz-scents.html in a browser to run it, or upload that single file to any static host. Fonts load from Google Fonts when online and fall back to system fonts otherwise.

Stock tracker (Excel)

Sheets: Guide, Dashboard, Quick Entry, Products, Production, Adjustments, Expenses, Sales, Stock Take.

Open PnZ_Stock_Tracker.xlsx, enable Developer (File > Options > Customize Ribbon), then Developer > Visual Basic.
Import PnZ_StockMacros.bas (File > Import File, or Insert > Module and paste).
Save as Excel Macro-Enabled Workbook (.xlsm).
Run SetupButtons once (Alt+F8) to add the buttons.
On Products, enter each perfume's unit cost (yellow cells), opening stock and reorder level.

Record sales, production, expenses and adjustments on Quick Entry. For a stock take, enter counted quantities on Stock Take and press Post Stock Take. The Dashboard shows revenue, gross and net profit, best and slowest sellers, performance by family and channel, and monthly trends. Macros need desktop Excel; they do not run in Excel for the web or phone apps.

What the owner still needs to supply
Unit cost per bottle and current stock (for accurate profit and stock figures).
Collection arrangements and location.
Confirmed courier prices for the business's actual destinations.
Email address and social media links.
Fragrance notes and descriptions, and individual bottle photos for each product (the catalogue images use the supplied Rock N Rio bottle photo with each scent name placed on the label).
A clear photo of the founder, if the current one should be cropped.
Known limitations
No admin dashboard or database. Products and settings are edited in the file, because the site is static.
No live stock tracking on the website. Availability is confirmed on WhatsApp, and stock is tracked in the Excel workbook.
No payment gateway. Payment is arranged on WhatsApp.
The cart lives in the customer's browser only.
The sales log in the workbook holds about 1,000 lines.
Placeholder wording for the Heart section and About page should be reviewed by the business owner.
