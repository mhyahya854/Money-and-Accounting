# Money and Accounting — Categories and Subcategories

This document is the single authoritative classification list for the Money and Accounting system. Both human operators and `Scripts/Transaction.py` load categories and subcategories directly from this file.

> **Parser Format Contract:** `Scripts/Transaction.py` reads every level-2 heading under `## Classification Definitions` (`### <Category Name>`) and every bullet line beneath it starting with `- **<Subcategory Name>**:` (with optional status tags such as `[Provisional]`). New categories or subcategories can be added here without editing any Python code.

## Product Description Rules

- Record the **actual product name, brand, and size/volume/weight** whenever visible on the receipt or evidence (for example: `Brand A Basmati Rice, 1 kg` or `Brand B Whole Milk, 1 L`).
- **Never invent** brands, sizes, quantities, or product descriptions when the evidence does not state them.
- Each individual physical item receives its own three-row record in Excel (`01.01`, `01.02.01`, `01.02.02`, etc.).

---

## Summary Table

| # | Category | Status | Subcategories |
|---|---|---|---|
| 1 | Basic Needs | Approved | Groceries, Fruit, Vegetables, Rice, Grains, Wheat, Spices, Meat, Dairy, Drinking Water, Toiletries |
| 2 | Housing | Approved | Rent, Electricity, Water, Gas, Maintenance, Property Insurance, Escrow |
| 3 | Travel | Approved | Flights, Hotels, Visas, Travel Insurance, Baggage |
| 4 | Transportation | Approved | Fuel, Taxi, Bus, Train, Parking, Vehicle Maintenance |
| 5 | Dining | Approved | Restaurants, Cafés, Takeaway, Food Delivery |
| 6 | Education | Approved | University Fees, Books, Courses, Stationery |
| 7 | Health | Approved | Medication, Medical Appointments, Dental, Medical Tests |
| 8 | Fitness | Approved | Gym, Sports Equipment, Supplements |
| 9 | Clothing | Approved | Shirts, Trousers, Shoes, Accessories |
| 10 | Technology | Approved | Electronics, Computer Accessories, Hardware |
| 11 | Subscriptions | Approved | Software, AI, Cloud Storage, Entertainment |
| 12 | Entertainment | Approved | Cinema, Games, Music, Events |
| 13 | Personal Care | Approved | Haircuts, Skincare, Grooming |
| 14 | Income | Approved | Regular Allowance, Additional Allowance, Salary, Interest Income, Freelance / Earned Revenue, Cashback & Rewards, Payroll Deductions |
| 15 | Gifts | Approved | Monetary Gift, Physical Gift, Gifted Purchase |
| 16 | Shared Payments | Approved | Advance, Reimbursement, Settlement |
| 17 | Loans | Approved | Lent, Borrowed, Repayment |
| 18 | Transfers | Approved | Internal Transfer, Currency Exchange, Cash Withdrawal, Cash Deposit, Money in Transit |
| 19 | Financial Charges | Approved | Bank Fees, Conversion Fees, Interest, Late Fees, Origination Fees, Platform Fees, Gift Card Expiry |
| 20 | Refunds | Approved | Full Refund, Partial Refund, Pending Refund |
| 21 | Refundable Deposits | **Provisional — Pending Review** | Deposit Paid, Deposit Returned, Deposit Forfeited, Deposit Received |
| 22 | Cash Reconciliation | **Provisional — Pending Review** | Cash Discrepancy |

---

## Classification Definitions

### Basic Needs

Essential everyday consumables and household necessities.

- **Groceries**: General food staples, pantry items, snacks, cooking oils, canned goods, sauces, and supermarket essentials not covered by a more specific food subcategory below.
- **Fruit**: Fresh, dried, or frozen fruit.
- **Vegetables**: Fresh, frozen, or packaged vegetables and herbs.
- **Rice**: All varieties of rice (basmati, jasmine, brown, etc.).
- **Grains**: Oats, lentils, beans, chickpeas, barley, quinoa, pasta, and dry grains other than rice or wheat flour.
- **Wheat**: Wheat flour, whole wheat, chapati/atta flour, semolina, and raw wheat products.
- **Spices**: Whole spices, ground spices, seasonings, masala blends, salt, and pepper.
- **Meat**: Chicken, beef, lamb, mutton, fish, seafood, and other meat products.
- **Dairy**: Milk, yogurt, cheese, butter, ghee, cream, and eggs when grouped with dairy staples.
- **Drinking Water**: Bottled drinking water, water jugs, dispensers, and water refills.
- **Toiletries**: Soap, shampoo, toothpaste, toothbrush, tissue paper, deodorant, detergent, and basic hygiene consumables.

### Housing

Accommodation, utilities, and upkeep of living quarters.

- **Rent**: Monthly or periodic room, apartment, hostel, or house rent.
- **Electricity**: Electricity utility bills and prepaid electric top-ups.
- **Water**: Municipal or building water utility bills (distinct from bottled Drinking Water).
- **Gas**: Cooking gas cylinders, piped gas, and heating gas bills.
- **Maintenance**: Repairs, plumbing, electrical fixes, light bulbs, locks, cleaning supplies for residence upkeep, and housing maintenance fees.
- **Property Insurance**: Homeowners, renters, or mortgaged-property insurance premiums (including payouts made from mortgage escrow).
- **Escrow**: Mortgage or housing escrow reserve transfers held for property taxes or insurance (non-expenditure reserve movement until paid out).

### Travel

Intercity and international travel bookings and travel documentation.

- **Flights**: Airline tickets, seat selection, and flight change fees.
- **Hotels**: Hotels, hostels, serviced apartments, and short-term travel lodging.
- **Visas**: Visa application fees, immigration processing fees, and visa center charges.
- **Travel Insurance**: Short-term or annual travel medical and trip insurance policies.
- **Baggage**: Excess baggage fees, checked-luggage add-ons, and luggage storage during travel.

### Transportation

Local commuting, personal vehicle running costs, and urban transit.

- **Fuel**: Petrol, diesel, or EV charging for personal or borrowed vehicles.
- **Taxi**: Ride-hailing (Grab, Uber, Careem, etc.) and metered taxis.
- **Bus**: Public bus fares, shuttle passes, and intercity bus tickets.
- **Train**: Metro, LRT, MRT, commuter rail, and train tickets.
- **Parking**: Parking garages, street parking meters, and parking passes.
- **Vehicle Maintenance**: Servicing, oil changes, tires, repairs, car washes, and vehicle parts.

### Dining

Prepared meals and beverages purchased outside or delivered ready to eat.

- **Restaurants**: Sit-down restaurant meals and dine-in dining.
- **Cafés**: Coffee shops, tea houses, bakeries, and café beverages or snacks.
- **Takeaway**: Counter-service or self-pickup prepared meals.
- **Food Delivery**: Delivered meals including delivery and platform fees when part of a food delivery order.

### Education

Academic tuition, learning materials, and educational tools.

- **University Fees**: Tuition, registration, examination, lab, and student union fees.
- **Books**: Textbooks, academic references, and study books.
- **Courses**: Online courses, workshops, certifications, and exam prep programs.
- **Stationery**: Notebooks, pens, folders, printing, binding, and study supplies.

### Health

Medical care, pharmaceuticals, and diagnostics.

- **Medication**: Prescription drugs, over-the-counter medicines, and pharmacy health items.
- **Medical Appointments**: Doctor consultations, clinic visits, hospital outpatient visits, and physiotherapy.
- **Dental**: Dental checkups, cleanings, fillings, and orthodontic care.
- **Medical Tests**: Blood work, X-rays, lab diagnostics, and health screenings.

### Fitness

Physical training, athletic gear, and sports nutrition.

- **Gym**: Gym memberships, day passes, and fitness facility fees.
- **Sports Equipment**: Weights, mats, rackets, athletic gear, and workout accessories.
- **Supplements**: Protein powder, creatine, vitamins, electrolytes, and fitness supplements.

### Clothing

Apparel, footwear, and wearable accessories.

- **Shirts**: T-shirts, dress shirts, polos, sweaters, hoodies, and upper-body garments.
- **Trousers**: Jeans, chinos, dress pants, sweatpants, and shorts.
- **Shoes**: Sneakers, formal shoes, sandals, boots, and insoles.
- **Accessories**: Belts, socks, watches, bags, caps, glasses frames, and wearable accessories.

### Technology

Computing devices, electronics, and digital hardware.

- **Electronics**: Phones, laptops, tablets, monitors, headphones, chargers, and consumer electronics.
- **Computer Accessories**: Keyboards, mice, cables, hubs, adapters, laptop stands, and cases.
- **Hardware**: Internal PC components, SSDs, RAM, external drives, networking gear, and spare parts.

### Subscriptions

Recurring digital services (supports both individual and shared billing cycles).

- **Software**: Productivity tools, developer utilities, desktop apps, and software licenses.
- **AI**: AI model subscriptions, coding assistants, and local/cloud AI tool plans.
- **Cloud Storage**: Cloud drive, backup storage, domain, and hosting plans.
- **Entertainment**: Streaming video, music streaming, gaming passes, and digital media subscriptions.

### Entertainment

Non-recurring leisure and recreational activities.

- **Cinema**: Movie tickets and cinema concessions.
- **Games**: Video games, board games, and one-time game purchases.
- **Music**: Concerts, albums, or musical purchases (distinct from recurring streaming).
- **Events**: Exhibitions, sports matches, theme parks, tickets, and social leisure events.

### Personal Care

Grooming, appearance, and skincare services or products.

- **Haircuts**: Barber visits and hair styling.
- **Skincare**: Cleansers, moisturizers, sunscreen, and dermatological skincare products.
- **Grooming**: Shaving supplies, trimmers, fragrances, and personal grooming items.

### Income

Inflows that represent genuine personal income (excludes opening balances, internal transfers, loans, deposits returned, and reimbursements).

- **Regular Allowance**: Recurring primary allowance that may open a new income cycle upon explicit owner confirmation.
- **Additional Allowance**: Extra or one-off allowance (such as travel money or supplementary support) that does **not** automatically start a new income cycle.
- **Salary**: Earned wages, stipends, internship pay, or employment income.
- **Interest Income**: Bank savings interest, trailing account interest, or deposit interest earned.
- **Freelance / Earned Revenue**: Client service payments, freelance invoices, or earned contract revenue.
- **Cashback & Rewards**: Delayed card/app cashback or statement reward credits distinct from point-of-sale discounts.
- **Payroll Deductions**: Withheld payroll tax, pension, and insurance deduction lines reconciling gross pay to net bank deposit.

### Gifts

Voluntary transfers of money or goods with no repayment expected.

- **Monetary Gift**: Cash or bank transfer gifted to someone or received as a gift.
- **Physical Gift**: A tangible non-monetary gift received or purchased specifically as a gift.
- **Gifted Purchase**: A purchase paid for by a friend or family member on the owner's behalf with no repayment expected, or a voluntary treat paid by the owner (`TREAT — No repayment expected`).

### Shared Payments

Tracking money fronted for others, advances held on behalf of others, and reimbursements. Reimbursements are **not** new personal income; only the owner's own share counts as personal expenditure.

- **Advance**: Money received in advance from another person to hold or spend on their behalf, or an advance paid before settlement.
- **Reimbursement**: Incoming payment settling a previously shared expense or outgoing reimbursement repaying someone who paid on the owner's behalf.
- **Settlement**: Final or partial settlement entries reconciling a shared expense or group subscription obligation.

### Loans

Principal lent or borrowed (neither ordinary income nor ordinary expenditure).

- **Lent**: Money lent to another person, creating a recoverable receivable obligation.
- **Borrowed**: Money borrowed from another person, creating a payable obligation.
- **Repayment**: Principal repayment received from a borrower or paid back to a lender.

### Transfers

Movements of the owner's own funds between owned accounts or currencies (neither income nor expenditure).

- **Internal Transfer**: Direct transfer between two owned accounts in the same currency (shares the same global Transaction ID across both accounts).
- **Currency Exchange**: Conversion between two owned currency balances (for example, USD to EUR or EUR to JPY), preserving verified exchange rate and exact debited/credited amounts.
- **Cash Withdrawal**: ATM or teller withdrawal moving money from a bank account to a Physical Cash currency balance.
- **Cash Deposit**: Depositing Physical Cash into an owned bank account.
- **Money in Transit**: Owner's verified funds temporarily routed through an unowned or mixed-use intermediary account before arrival in an owned account (neither income nor expenditure; intermediary balances are excluded from owner balances and spendable cash).

### Financial Charges

Direct banking, card, remittance, and currency-conversion charges (these **are** expenses).

- **Bank Fees**: Account maintenance fees, ATM fees, transfer fees, card fees, and bank service charges.
- **Conversion Fees**: Explicit foreign exchange or currency conversion fees charged during transfers or foreign-currency purchases.
- **Interest**: Credit card interest, bank overdraft interest, loan interest, and financing charges distinct from principal.
- **Late Fees**: Overdue payment charges, late rent penalties, and loan late charges.
- **Origination Fees**: Upfront loan origination, disbursement, or balance-transfer fees.
- **Platform Fees**: Payment-processor or marketplace payout fees withheld from freelance/earned revenue.
- **Gift Card Expiry**: Unredeemed value lost when a discounted or purchased gift card expires (breakage).

### Refunds

Reversals of prior purchases (reduces original expenditure; not ordinary new income).

- **Full Refund**: Complete refund of a previously recorded transaction, linked back to the original transaction ID.
- **Partial Refund**: Partial refund of an order or specific purchased item(s), linked back to the original transaction or item ID.
- **Pending Refund**: Expected refund not yet posted to an account (non-monetary tracking obligation; makes no change to available cash or posted spending until verified and posted).

### Refundable Deposits

> **Provisional Classification — Flagged for Owner Review:** Added to provide explicit category support for recoverable rental deposits, hotel security deposits, and forfeited deposits as described in Section 16 and Section 21 of the Master Development Instructions. Rename or restructure prior to live accounting if preferred.

- **Deposit Paid**: Refundable security deposit paid (rental, hotel, utility, etc.); tracked as a recoverable obligation rather than ordinary expenditure while recoverable.
- **Deposit Returned**: Refundable deposit returned to the owner's account, settling the corresponding recoverable obligation (not personal income).
- **Deposit Forfeited**: Previously paid deposit (or portion thereof) permanently withheld or forfeited, converting the non-recoverable portion into a recorded loss/expense.
- **Deposit Received**: Refundable deposit held on behalf of another party; tracked as a repayable obligation rather than personal income while repayable.

### Cash Reconciliation

> **Provisional Classification — Flagged for Owner Review:** Explicitly approved cash-count adjustments reconciling physical cash on hand with the ledger without fabricating a merchant purchase.

- **Cash Discrepancy**: Explicitly owner-approved physical cash overage or shortage with no merchant receipt.
