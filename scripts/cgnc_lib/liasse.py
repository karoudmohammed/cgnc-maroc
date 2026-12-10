"""Remplissage des feuilles « Balance N » et « Balance N-1 » d'un classeur de liasse fiscale.

Le classeur d'origine n'est jamais modifié : on travaille sur une copie. Excel est piloté
avec les macros désactivées ; les formules du classeur recalculent ensuite les tableaux.
Nécessite Excel sous Windows. À défaut, la feuille « Balance N » du classeur d'états est
au même format (8 colonnes) et peut être collée à la main.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile

from .lecture import Balance

PS = r'''
param([string]$Classeur, [string]$Donnees)
$ErrorActionPreference = "Stop"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 3   # macros désactivées
try {
  $wb = $xl.Workbooks.Open($Classeur, 0, $false)
  $feuille = $null; $lignes = New-Object System.Collections.ArrayList
  $ecrire = {
    if ($feuille -and $lignes.Count -gt 0) {
      $ws = $wb.Worksheets.Item($feuille)
      $fin = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count
      if ($fin -gt 2) { $ws.Range("A2:H$fin").ClearContents() | Out-Null }
      $t = New-Object 'object[,]' $lignes.Count, 8
      for ($i = 0; $i -lt $lignes.Count; $i++) {
        $p = $lignes[$i]
        $t[$i,0] = [string]$p[0]; $t[$i,1] = [string]$p[1]
        for ($j = 2; $j -lt 8; $j++) { if ($p[$j] -ne "") { $t[$i,$j] = [double]::Parse($p[$j], [cultureinfo]::InvariantCulture) } }
      }
      $ws.Range("A2:A$($lignes.Count + 1)").NumberFormat = "@"
      $ws.Range("A2").Resize($lignes.Count, 8).Value2 = $t
      Write-Output "$feuille : $($lignes.Count) comptes"
    }
  }
  foreach ($l in [System.IO.File]::ReadAllLines($Donnees, [System.Text.Encoding]::UTF8)) {
    if ($l.StartsWith("#FEUILLE`t")) { & $ecrire; $feuille = $l.Split("`t")[1]; $lignes = New-Object System.Collections.ArrayList }
    elseif ($l) { [void]$lignes.Add($l.Split("`t")) }
  }
  & $ecrire
  $xl.CalculateFull()
  $wb.Save()
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
'''


def _lignes(bal: Balance) -> list[str]:
    f = lambda x: "" if not x else repr(round(x, 2))
    return ["\t".join([c.numero, (c.libelle or "").replace("\t", " "), f(c.od), f(c.oc), f(c.md), f(c.mc), f(c.sd), f(c.sc)])
            for c in bal]


def remplir(modele: str, sortie: str, bal: Balance, bal_n1: Balance | None) -> str:
    if os.name != "nt":
        raise SystemExit("Le remplissage de la liasse demande Excel sous Windows. "
                         "Collez la feuille « Balance N » du classeur d'états dans la liasse.")
    if os.path.abspath(modele) == os.path.abspath(sortie):
        raise SystemExit("La sortie doit être un fichier différent du modèle de liasse.")
    shutil.copyfile(modele, sortie)
    d = tempfile.mkdtemp(prefix="cgnc_")
    donnees, script = os.path.join(d, "balances.tsv"), os.path.join(d, "remplir.ps1")
    contenu = ["#FEUILLE\tBalance N"] + _lignes(bal)
    if bal_n1 is not None:
        contenu += ["#FEUILLE\tBalance N-1"] + _lignes(bal_n1)
    with open(donnees, "w", encoding="utf-8") as f:
        f.write("\n".join(contenu))
    with open(script, "w", encoding="utf-8-sig") as f:
        f.write(PS)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script,
                            "-Classeur", os.path.abspath(sortie), "-Donnees", donnees],
                           capture_output=True, text=True, timeout=300)
    finally:
        shutil.rmtree(d, ignore_errors=True)
    if r.returncode != 0:
        raise SystemExit("Excel n'a pas pu remplir la liasse : " + (r.stderr or r.stdout).strip()[:600])
    return r.stdout.strip()
