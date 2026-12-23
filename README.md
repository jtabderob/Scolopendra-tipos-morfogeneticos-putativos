# Scolopendra-tipos-morfogeneticos-putativos

Catalogue of putative morpho-genetic types of *Scolopendra*: candidate lineages detected by molecular delimitation, placed within the current list of valid species, for later morphological testing.

Postdoctoral project of Judith Tabullo-de Robles (IBt-UNAM), advisor Ayixon Sánchez-Reyes. This repository holds deliverable 1.2 of the 2026 annual report.

Related repositories: [Scolopendra-filogenia-delimitacion](https://github.com/jtabderob/Scolopendra-filogenia-delimitacion) (alignments, trees, delimitation) and [Scolopendra-barcoding-taxonomia](https://github.com/jtabderob/Scolopendra-barcoding-taxonomia) (curation, re-identification, distances).

Versions: `main` = v4 (GenBank download of 18 December 2026); tag `v0-pipeline-v3` = v3 (download of 23 April 2026).

## Contents

| Folder | Content |
|---|---|
| `catalogo/` | **Deliverable 1.2.** `catalogo_tipos_putativos.csv/.xlsx`: one row per species; `catalogo_tipos_putativos_linajes.csv`: one row per candidate lineage; `Especies_validas_Scolopendra.xlsx`: reference list of valid species (102 from ChiloBase, updated to 2015, plus *S. lufengia*, *S. mojiangica* and *S. mutilans*), with distribution and markers available in GenBank; `generar_catalogo_tabulador.py`: script that builds the catalogue |
| `Linajes_candidatos/` | Status of each species and taxa sharing a MOTU, per marker, at binomial and trinomial level (from the MOTU reconciliation) |
| `Gap_por_linaje/` | Barcoding gap per lineage and marker (tables and plots) |
| `Estabilidad/` | Integrative hypothesis with nodal traceability, unstable (rogue) taxa and apparent monophyly of lineages |

## How the catalogue is built

- **Species list.** The 102 species in ChiloBase (updated to 2015) plus three described later: *S. lufengia*, *S. mojiangica* and *S. mutilans* (the latter following Han et al. 2018). Each species carries its distribution and the markers available in GenBank. One row in open nomenclature (*S.* cf. *morsitans*) is added because it has its own sequences.
- **Evidence used.** For each marker, only the delimitation methods that do not collapse species (MOTUs ≥ half the nominal species) are used: COI bPTP and ASAP; 16S bPTP; 28S-2 bPTP and GMYC. 28S-1 is reported but not used. Lineages are the intersection of the MOTUs of those methods.
- **Categories** (column `categoria`), decided only with the non-degenerate methods:
  - *Sin secuencias en el conjunto analizado*: no usable sequence.
  - *Linajes múltiples (tipo morfo-genético putativo)*: in at least one marker all methods agree that the species splits (splitting, or lumping and splitting) and there are two or more lineages.
  - *Límites no resueltos (comparte MOTU)*: in at least one marker all methods agree that the species shares a MOTU with another species.
  - *Complejo con linajes múltiples*: both of the above.
  - *Discordante entre métodos*: the methods disagree and there is no other conflict.
  - *Congruente*: one exclusive MOTU in every marker; *Congruente (solo n = 1)*: the same, but no marker has more than one sequence.
- For each lineage the catalogue gives the number of sequences, the barcoding gap, the strength of the evidence (`solidez_tipos`), the history of labels and a suggested next step (e.g. morphological review of vouchers, more sampling).

## Main results (v4)

106 rows: 102 ChiloBase species, 3 post-2015 species and 1 in open nomenclature. 38 have usable sequences.

| Category | Species |
|---|---|
| No sequences in the analysed set | 68 |
| Complex with multiple lineages | 12 |
| Multiple lineages (putative morpho-genetic type) | 11 |
| Congruent (n = 1 only) | 9 |
| Unresolved limits (shares a MOTU) | 3 |
| Discordant between methods | 2 |
| Congruent | 1 |

The catalogue lists 301 candidate lineages across markers.

## License

MIT (see `LICENSE`).
