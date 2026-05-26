STANDARD_COLUMNS = [
    "invoice_id",
    "customer_name",
    "invoice_date",
    "amount",
    "status",
    "department",
]


COLUMN_ALIASES = {
    # Invoice ID
    "invoice id": "invoice_id",
    "invoice_id": "invoice_id",
    "invoice-id": "invoice_id",
    "invoice number": "invoice_id",
    "invoice no": "invoice_id",
    "rechnung nr": "invoice_id",
    "rechnungsnummer": "invoice_id",

    # Customer
    "customer": "customer_name",
    "customer name": "customer_name",
    "customer_name": "customer_name",
    "client": "customer_name",
    "client name": "customer_name",
    "client_name": "customer_name",
    "kunde": "customer_name",
    "kundenname": "customer_name",

    # Invoice date
    "invoice date": "invoice_date",
    "invoice_date": "invoice_date",
    "date": "invoice_date",
    "datum": "invoice_date",
    "rechnung datum": "invoice_date",
    "rechnungsdatum": "invoice_date",

    # Amount
    "amount": "amount",
    "invoice amount": "amount",
    "total": "amount",
    "betrag": "amount",
    "summe": "amount",

    # Status
    "status": "status",
    "payment status": "status",
    "zahlungsstatus": "status",

    # Department
    "department": "department",
    "dept": "department",
    "abteilung": "department",
}


STATUS_ALIASES = {
    "paid": "paid",
    "bezahlt": "paid",
    "done": "paid",
    "completed": "paid",

    "open": "open",
    "offen": "open",
    "pending": "open",

    "overdue": "overdue",
    "überfällig": "overdue",
    "ueberfaellig": "overdue",
    "late": "overdue",
}