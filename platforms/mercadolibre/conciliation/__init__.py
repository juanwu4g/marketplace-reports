# -*- coding: utf-8 -*-
"""MercadoLibre "Conciliación" reports (Facturación → Conciliación, new in 2026).

Two reports for any range of up to 31 days, generated on request:

    by_sale            "Por venta" / "Por operación": one row per event on a sale
                       (sale, cancellation, refund) and per non-sale charge
    by_money_release   "Por liberación de dinero": one row per movement of the
                       Mercado Pago balance

They are downloaded per week and per month to date, next to the monthly run
and without touching it (platforms/mercadolibre/FORMS.md, "Conciliación").

    periods.py        weeks (Monday to Sunday), month to date, the page's limits
    page.py           the browser route: find or generate one report, download it
    run_downloads.py  the command: stores x periods x the two reports
"""
