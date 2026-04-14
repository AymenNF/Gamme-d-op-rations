"""
Analyse de standardisation des gammes d'opérations Maximo.

Entrée  : gammes_d_opérations.xlsx (2 feuilles : Feuil2 = gammes, Feuil1 = opérations)
Sortie  : analyse_standardisation_gammes.xlsx (4 feuilles : Résumé, Clusters, Templates_ops, Types_equipement)

Logique :
  1. Décoder le JPNUM  -> site (3 car.) + type équipement (3 car.)
  2. Extraire la fréquence depuis la description (MENSUEL, TRIMESTRIEL, ANNUEL...)
  3. Regrouper les gammes par triplet (site, type, fréquence)
  4. Pour chaque cluster, calculer un score d'homogénéité
     = part des opérations présentes dans >=80% des gammes du cluster
  5. Exporter clusters + templates réutilisables
"""

import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

INPUT  = '/mnt/user-data/uploads/gammes_d_opérations.xlsx'
OUTPUT = '/mnt/user-data/outputs/analyse_standardisation_gammes.xlsx'

# ---------- 1. Chargement ----------
gammes = pd.read_excel(INPUT, sheet_name='Feuil2')
ops    = pd.read_excel(INPUT, sheet_name='Feuil1')

# ---------- 2. Filtrage gammes inactives ----------
INACTIVE_PATTERN = r'ANNULER|Inactif|LIBRE|desuet|Vendu'
active = gammes[~gammes['DESCRIPTION'].astype(str)
                .str.contains(INACTIVE_PATTERN, case=False, na=False)].copy()

# ---------- 3. Extraction des 3 dimensions ----------
active['site']    = active['JPNUM'].str[:3]
active['type_eq'] = active['JPNUM'].str[3:6]

FREQ_MAP = [
    ('hebdo',       'HEBDO'),
    ('mensuel',     'MENSUEL'),
    ('trimestriel', 'TRIMESTRIEL'),
    ('semestriel',  'SEMESTRIEL'),
    ('bi-annuel',   'SEMESTRIEL'),
    ('bi annuel',   'SEMESTRIEL'),
    ('annuel',      'ANNUEL'),
    ('quotidien',   'QUOTIDIEN'),
    ('journalier',  'QUOTIDIEN'),
]

def extract_freq(desc):
    d = str(desc).lower()
    for key, val in FREQ_MAP:
        if key in d:
            return val
    return None

active['freq'] = active['DESCRIPTION'].apply(extract_freq)

# ---------- 4. Normalisation du texte des opérations ----------
def normalize(s):
    """Minuscules + suppression des étoiles, ponctuation, espaces multiples."""
    s = str(s).lower()
    s = re.sub(r'\*+', '', s)
    s = re.sub(r'[^\w\sàâéèêëïîôùûçœ]', '', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

# ---------- 5. Analyse par cluster (site, type, fréquence) ----------
results      = []   # ligne de synthèse par cluster
template_ops = {}   # cluster_id -> (nb_gammes, [(count, orig_text, norm_text), ...])

for (site, type_eq, f), g in active.dropna(subset=['freq']).groupby(['site', 'type_eq', 'freq']):
    n = len(g)
    if n < 2:  # pas de cluster avec une seule gamme
        continue

    jps = g['JPNUM'].tolist()
    cops = ops[ops['JPNUM'].isin(jps)].copy()
    if cops.empty:
        continue

    cops['norm'] = cops['DESCRIPTION'].apply(normalize)
    cops = cops[cops['norm'].str.len() > 5]  # virer le bruit (vide, ponctuation seule)

    # Dedupe intra-gamme : une op ne compte qu'une fois par gamme
    unique_per_gamme = cops.groupby('JPNUM')['norm'].apply(set)
    n_eff = len(unique_per_gamme)
    if n_eff < 2:
        continue

    # Compter dans combien de gammes chaque op apparaît
    op_count    = {}
    op_original = {}  # garder une version lisible (non normalisée)
    for jp_id, ops_set in unique_per_gamme.items():
        for o in ops_set:
            op_count[o] = op_count.get(o, 0) + 1
            if o not in op_original:
                orig = cops[(cops['JPNUM'] == jp_id) & (cops['norm'] == o)]['DESCRIPTION'].iloc[0]
                op_original[o] = orig

    # Score d'homogénéité = (nb d'ops présentes dans >=80% des gammes) / (nb moyen d'ops par gamme)
    n_ops_80 = sum(1 for c in op_count.values() if c >= n_eff * 0.8)
    n_ops_50 = sum(1 for c in op_count.values() if c >= n_eff * 0.5)
    avg_ops  = cops.groupby('JPNUM').size().mean()
    homogeneity = n_ops_80 / avg_ops if avg_ops > 0 else 0

    cluster_id = f"{site}-{type_eq}-{f}"
    results.append({
        'cluster_id'         : cluster_id,
        'site'               : site,
        'type_equipement'    : type_eq,
        'frequence'          : f,
        'nb_gammes'          : n,
        'nb_ops_moyen'       : round(avg_ops, 1),
        'ops_communes_80pct' : n_ops_80,
        'ops_communes_50pct' : n_ops_50,
        'score_homogeneite'  : round(homogeneity, 2),
        'duree_moyenne_h'    : round(g['JPDURATION'].mean(), 1),
        'laborcode_dominant' : g['LABORCODE'].mode().iloc[0] if not g['LABORCODE'].mode().empty else '',
        'exemple_gamme'      : jps[0],
    })

    # Garder les opérations communes (>=50%) triées par fréquence décroissante
    common = sorted(
        [(op_count[o], op_original[o], o) for o in op_count if op_count[o] >= n_eff * 0.5],
        key=lambda x: -x[0]
    )
    template_ops[cluster_id] = (n_eff, common)

df_res = pd.DataFrame(results).sort_values(
    ['score_homogeneite', 'nb_gammes'], ascending=[False, False]
)

# ---------- 6. Construction du workbook Excel ----------
wb = Workbook()
header_font = Font(bold=True, color='FFFFFF', size=11, name='Arial')
header_fill = PatternFill('solid', start_color='1F4E78')
title_font  = Font(bold=True, size=14, name='Arial', color='1F4E78')

# --- Feuille 1 : Résumé ---
ws1 = wb.active
ws1.title = "Résumé"

ws1['A1'] = "Analyse de standardisation des gammes d'opérations"
ws1['A1'].font = title_font
ws1.merge_cells('A1:D1')

ws1['A3'] = "Objectif"
ws1['A3'].font = Font(bold=True, name='Arial')
ws1['A4'] = "Identifier si les gammes existantes suivent des patterns standardisés pour que l'agent"
ws1['A5'] = "puisse les réutiliser plutôt que d'inventer du contenu pour un nouvel équipement."

ws1['A7'] = "Méthodologie"
ws1['A7'].font = Font(bold=True, name='Arial')
ws1['A8']  = "1. Décoder le JPNUM : SITE (3 car.) + TYPE ÉQUIPEMENT (car. 4-6)"
ws1['A9']  = "2. Extraire la FRÉQUENCE depuis la description (MENSUEL, TRIMESTRIEL, ANNUEL...)"
ws1['A10'] = "3. Regrouper les gammes par triplet (site, type, fréquence) -> clusters"
ws1['A11'] = "4. Score d'homogénéité = (nb d'ops présentes dans >=80% des gammes) / (nb moyen d'ops)"

ws1['A13'] = "Résultats clés"
ws1['A13'].font = Font(bold=True, name='Arial')
stats = [
    ("Gammes totales dans le fichier", len(gammes)),
    ("Gammes actives (hors Annulé/Inactif/Libre/Désuet/Vendu)", len(active)),
    ("Clusters (site, type, fréquence) >= 2 gammes", len(df_res)),
    ("Clusters TRÈS HOMOGÈNES (score >= 0.7) — templates fiables",
     int((df_res['score_homogeneite'] >= 0.7).sum())),
    ("Clusters HOMOGÈNES (score 0.4–0.7)",
     int(((df_res['score_homogeneite'] >= 0.4) & (df_res['score_homogeneite'] < 0.7)).sum())),
    ("Clusters HÉTÉROGÈNES (score < 0.4)",
     int((df_res['score_homogeneite'] < 0.4).sum())),
    ("Gammes couvertes par templates fiables (score >= 0.7)",
     int(df_res[df_res['score_homogeneite'] >= 0.7]['nb_gammes'].sum())),
]
for i, (k, v) in enumerate(stats, start=14):
    ws1[f'A{i}'] = k
    ws1[f'D{i}'] = v
    ws1[f'D{i}'].alignment = Alignment(horizontal='right')

ws1['A23'] = "Stratégie pour l'agent"
ws1['A23'].font = Font(bold=True, name='Arial')
strategy = [
    "1. Extraire le triplet cible (site, type 3 car., fréquence) du nouvel équipement",
    "2. Chercher le cluster correspondant dans la feuille 'Clusters'",
    "3. Si score >= 0.7 -> copier les opérations de 'Templates_ops' telles quelles",
    "4. Si score 0.4–0.7 -> squelette depuis ops communes + adaptation depuis gammes voisines",
    "5. Si score < 0.4 ou cluster absent -> fallback cross-site (même type+fréquence)",
    "6. Règle anti-hallucination : jamais d'opération absente du corpus voisin",
]
for i, line in enumerate(strategy, start=24):
    ws1[f'A{i}'] = line

ws1.column_dimensions['A'].width = 80
for col in 'BCD':
    ws1.column_dimensions[col].width = 15

# --- Feuille 2 : Clusters ---
ws2 = wb.create_sheet("Clusters")
cols = ['cluster_id', 'site', 'type_equipement', 'frequence', 'nb_gammes', 'nb_ops_moyen',
        'ops_communes_80pct', 'ops_communes_50pct', 'score_homogeneite', 'duree_moyenne_h',
        'laborcode_dominant', 'exemple_gamme']
for j, c in enumerate(cols, start=1):
    cell = ws2.cell(row=1, column=j, value=c)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')
for i, row in enumerate(df_res.itertuples(index=False), start=2):
    for j, c in enumerate(cols, start=1):
        ws2.cell(row=i, column=j, value=getattr(row, c))

# Code couleur sur la colonne score_homogeneite (I)
for i in range(2, len(df_res) + 2):
    cell = ws2.cell(row=i, column=9)
    v = cell.value
    if v >= 0.7:
        cell.fill = PatternFill('solid', start_color='C6EFCE')  # vert
    elif v >= 0.4:
        cell.fill = PatternFill('solid', start_color='FFEB9C')  # jaune
    else:
        cell.fill = PatternFill('solid', start_color='FFC7CE')  # rouge

ws2.freeze_panes = 'A2'
ws2.auto_filter.ref = ws2.dimensions
for c, w in [('A', 22), ('B', 6), ('C', 16), ('D', 13), ('E', 10), ('F', 12),
             ('G', 16), ('H', 16), ('I', 16), ('J', 14), ('K', 16), ('L', 14)]:
    ws2.column_dimensions[c].width = w

# --- Feuille 3 : Templates_ops (seulement clusters avec score >= 0.4) ---
ws3 = wb.create_sheet("Templates_ops")
headers3 = ['cluster_id', 'rang', 'occurrence', 'pct_gammes', 'operation_type']
for j, c in enumerate(headers3, start=1):
    cell = ws3.cell(row=1, column=j, value=c)
    cell.font = header_font
    cell.fill = header_fill

row_idx = 2
good_clusters = df_res[df_res['score_homogeneite'] >= 0.4]['cluster_id'].tolist()
for cid in good_clusters:
    n_eff, common = template_ops[cid]
    for rank, (count, orig_text, _) in enumerate(common[:40], start=1):
        ws3.cell(row=row_idx, column=1, value=cid)
        ws3.cell(row=row_idx, column=2, value=rank)
        ws3.cell(row=row_idx, column=3, value=f"{count}/{n_eff}")
        ws3.cell(row=row_idx, column=4, value=round(count / n_eff, 2))
        ws3.cell(row=row_idx, column=5, value=str(orig_text)[:250])
        row_idx += 1

ws3.freeze_panes = 'A2'
ws3.auto_filter.ref = ws3.dimensions
for c, w in [('A', 22), ('B', 6), ('C', 12), ('D', 12), ('E', 90)]:
    ws3.column_dimensions[c].width = w

# --- Feuille 4 : Dictionnaire types équipement ---
ws4 = wb.create_sheet("Types_equipement")
type_stats = active.groupby('type_eq').agg(
    n_gammes=('JPNUM', 'count'),
    duree_moy=('JPDURATION', 'mean'),
    laborcode_top=('LABORCODE', lambda x: x.mode().iloc[0] if not x.mode().empty else '')
).reset_index().sort_values('n_gammes', ascending=False)
type_stats['duree_moy'] = type_stats['duree_moy'].round(1)

samples = active.groupby('type_eq')['DESCRIPTION'].apply(
    lambda s: str(s.iloc[0])[:100]
).reset_index()
samples.columns = ['type_eq', 'exemple_description']
type_stats = type_stats.merge(samples, on='type_eq')

cols4 = ['type_eq', 'n_gammes', 'duree_moy', 'laborcode_top', 'exemple_description']
for j, c in enumerate(cols4, start=1):
    cell = ws4.cell(row=1, column=j, value=c)
    cell.font = header_font
    cell.fill = header_fill
for i, row in enumerate(type_stats.itertuples(index=False), start=2):
    for j, c in enumerate(cols4, start=1):
        ws4.cell(row=i, column=j, value=getattr(row, c))

ws4.freeze_panes = 'A2'
ws4.auto_filter.ref = ws4.dimensions
for c, w in [('A', 10), ('B', 12), ('C', 12), ('D', 16), ('E', 80)]:
    ws4.column_dimensions[c].width = w

# ---------- 7. Sauvegarde ----------
wb.save(OUTPUT)
print(f"OK -> {OUTPUT}")
print(f"Clusters analysés : {len(df_res)}")
print(f"Templates exploitables (score >= 0.4) : {len(good_clusters)}")
