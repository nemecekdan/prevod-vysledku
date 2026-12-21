"""Kontrola dohledání ev. č. na gymfed.cz bez sítě: python test_gis.py"""
import os
import tempfile

import openpyxl

import convert_results as cr

SEARCH = '''<div id="block-cat4"><table><tr><td><a href="/osoby/581918">
<h8>Sova Martin</h8></a></td></tr><tr><td><a href="/osoby/1"><h8>Nováková Stela   </h8></a></td></tr></table>
<table><tr><td><a href="/osoby/2"><h8>Mimo</h8></a></td></tr></table>'''
PERSON = '''<tr><th class='left'>Ročník:</th><td>2008</td></tr>
<tr><th class='left'>Oddíl:</th><td>
<a href="/adresar/oddil">Tělocvičná jednota Sokol Brno I</a> (SGM, TG)
</td></tr><tr><th class='left'>Trenér:</th><td>Caska ml., Hron</td></tr><tr><td>
</td></tr>'''

assert cr.parse_search_people(SEARCH) == [("581918", "Sova Martin"), ("1", "Nováková Stela")]
assert cr.parse_search_people("<html></html>") == []
assert cr.parse_person(PERSON) == (2008, [("Tělocvičná jednota Sokol Brno I", {"SGM", "TG"})], "Caska ml., Hron")
assert cr.parse_person("") == (None, [], None)
# vyplněné údaje se nepřepíší, prázdné (i ročník 0) doplní
assert cr.fill_person_meta([None, 9999, "X", 0, "o", None], {"id": 1, "oddil": 4277, "rocnik": 2010, "trener": "T"}) \
    == [1, 9999, "X", 2010, "o", "T"]
CLUBS = '''<td> <a href="/adresar/oddil/7804"> <h8>BubbleGym, z.s.</h8> </a></td>
<td><a href="/adresar/oddil/4277"><h8>Tělocvičná jednota Sokol Brno I</h8></a></td>'''
assert cr.parse_club_directory(CLUBS) == {"BubbleGym, z.s.": 7804, "Tělocvičná jednota Sokol Brno I": 4277}

# rozhodování podle kandidátů (naplněná cache místo sítě)
cr.GIS.update(enabled=True, offline=None)
cr.GIS["cache"][(cr.normalize_name_key("Novák Adam"), "SGM")] = [
    {"id": i, "rocnik": y, "oddil": o, "url": f"https://www.gymfed.cz/osoby/{i}"} for i, y, o in [(10, 2015, 4277), (11, 2016, 7804)]]
cr.GIS["cache"][(cr.normalize_name_key("Nikdo Není"), "SGM")] = []
pid, reason, cands = cr.gis_lookup("Adam Novák")
assert pid is None and "víc" in reason and [c["id"] for c in cands] == [10, 11]
assert cands[0]["url"] == "https://www.gymfed.cz/osoby/10"
assert cr.gis_lookup("Novák Adam", 2016)[0]["oddil"] == 7804   # ročník rozhodne, i č. oddílu
assert cr.gis_lookup("Novák Adam", 2000)[2] is not None        # neznámý ročník -> dál výběr
assert "nenalezeno" in cr.gis_lookup("Nikdo Není")[1]
assert cr.gis_lookup("Nikdo Není", quiet_missing=True) == (None, None, None)
cr.GIS["enabled"] = False
assert cr.gis_lookup("Novák Adam") == (None, None, None)       # prohlížeč / --bez-gis

# varování v buňce a zapsání výběru uživatele
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "U9"
ws.cell(7, 4).value = "Novák Adam"
cr.mark_gis_cell(ws, 7, reason, cands)
assert ws.cell(7, 2).fill.start_color.rgb.endswith("F4B183") and "osoby/11" in ws.cell(7, 2).comment.text
path = os.path.join(tempfile.mkdtemp(), "out.xlsx")
wb.save(path)
cr.apply_gis_choice(path, "U9", 7, 11, "Adam Novák", 7804, 2016, "Trenér X")
ws = openpyxl.load_workbook(path)["U9"]
c = ws.cell(7, 2)
assert c.value == 11 and c.comment is None and c.fill.fill_type is None and ws.cell(7, 3).value == 7804
assert ws.cell(7, 5).value == 2016 and ws.cell(7, 7).value == "Trenér X"
try:
    cr.apply_gis_choice(path, "U9", 7, 10, "Novák Adam")                      # podruhé už ne
    raise AssertionError("přepsalo vyplněné ev. č.")
except ValueError:
    pass
print("OK")
