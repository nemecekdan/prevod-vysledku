# Převod výsledků z Elevienu do GIS

Převede export výsledků z [Elevienu](https://app.elevien.com) (Export Results → .xls)
do tabulky elektronických výsledků pro GIS ČGF (gis.gymfed.cz).

- MAG i WAG v jednom souboru, víceboj, družstva, finále na nářadí, páry (mixed pairs)
- šablona = startovní listina stažená z GIS; funguje i pro závody bez přihlášek
- chybějící ev. č., č. oddílu, ročník a trenéra dohledá podle jména na www.gymfed.cz (při shodě jmen nabídne výběr)
- okenní aplikace (`gui.py`), webová aplikace (`web.py`, http://localhost:8765)
  i příkazová řádka (`convert_results.py`)

Instalace a použití: [NAVOD.txt](NAVOD.txt). Spuštění: `spustit.bat` (Windows) /
`bash spustit.sh` (Linux). Potřebuje Python 3 + `openpyxl`.
