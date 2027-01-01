"""Looks up component part numbers from a BOM export.

In the plant this comes from SAP (a CS12/CS13 style BOM export). Here it's a CSV
with the same idea: Material | Ref Des | Component | Component Description | Qty | Alternate
"""
import csv


class Bom:
    def __init__(self, path):
        self.parts = {}
        with open(path, newline="") as f:
            for row in csv.DictReader(f):
                key = (row["Material"].strip(), row["Ref Des"].strip())
                self.parts[key] = row

    def lookup(self, assembly_pn, ref_des):
        return self.parts.get((assembly_pn, ref_des))
