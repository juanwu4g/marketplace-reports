# -*- coding: utf-8 -*-
"""The weekly reconciliation run (MercadoLibre Conciliación reports):

    python run_weekly.py --region MX

The code lives in platforms/mercadolibre/conciliation/run_weekly.py.
"""
import runpy

if __name__ == "__main__":
    runpy.run_module("platforms.mercadolibre.conciliation.run_weekly", run_name="__main__", alter_sys=True)
