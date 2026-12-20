# Infància · identitat visual per a Quarto

Extensió de Quarto amb la identitat de la **Secretaria de Cicles de Vida i Ciutadania** (Departament de Drets Socials i Inclusió) per als productes de dades de la DGPPIA.

Parteix de les plantilles oficials del client:
- «Plantilla Informe executiu.docx» → informes Word
- «Plantilla Presentacio.pptx» → presentacions PowerPoint

Tot en català.

## Contingut

```
_extensions/infancia/            ← l'extensió (es copia sencera a cada projecte)
  _extension.yml                  formats: html, docx, pptx, revealjs, typst (PDF)
  infancia.lua                    xifres clau, missatge clau, indicacions, portada i numeració del Word
  infancia-post.lua               taules del Word amb el títol a sobre, sense marc
  infancia-html.scss              estil de l'informe web i del dashboard
  infancia-revealjs.scss          estil de la presentació web
  title-block.html / title-slide.html   portades amb el logo
  typst-template.typ / typst-show.typ   plantilla PDF
  referencies/                    documents de referència per a Word i PowerPoint (generats)
  assets/logos/                   els 12 logos oficials
estils/infancia_paleta.R          tema ggplot2, escales de color i format català de xifres
eines/construeix_referencies.py   regenera referencies/ a partir de plantilles/originals/
plantilles/originals/             plantilles del client, sense modificar
informe.qmd                       exemple d'informe (HTML, Word, PDF)
presentacio.qmd                   exemple de presentació (PowerPoint i web)
```

## Ús

Copia la carpeta `_extensions/` al projecte i, al YAML del document:

| Volem…                 | `format:`            | Renderitzar                                          |
|------------------------|----------------------|------------------------------------------------------|
| Informe web / dashboard| `infancia-html`      | `quarto render informe.qmd --to infancia-html`       |
| Informe Word           | `infancia-docx`      | `quarto render informe.qmd --to infancia-docx`       |
| Informe PDF            | `infancia-typst`     | `quarto render informe.qmd --to infancia-typst`      |
| Presentació PowerPoint | `infancia-pptx`      | `quarto render presentacio.qmd --to infancia-pptx`   |
| Presentació web        | `infancia-revealjs`  | `quarto render presentacio.qmd --to infancia-revealjs` |

Requereix Quarto ≥ 1.4 (provat amb 1.12.3). El PDF es fa amb Typst, inclòs a Quarto.

## Camps del YAML (informes)

```yaml
title: "Títol de l'informe"
subtitle: "Subtítol o abast"
author: "Nom i cognoms"
date: today                    # surt com a dd/mm/aaaa
versio: "0.1 · esborrany"      # portada i peu de pàgina
indicacions: false             # true per veure les indicacions en gris mentre redactes
control-versions:              # taula «Control del document» del Word
  - versio: "0.1"
    data: "20/12/2026"
    autoria: "Nom"
    canvis: "Primera versió"
# opcionals: per-a, departament, etiqueta ("INFORME EXECUTIU"), index: false, numera-apartats: false
```

## Components

```markdown
::: {.xifres}            ← quadre de xifres clau (2 a 4)
::: {.xifra}
1.234

infants i adolescents atesos
:::
:::

::: {.missatge}          ← quadre de missatge clau (titol="…" per canviar-ne el títol)
La idea principal…
:::

::: {.indicacio}         ← indicació en gris: s'esborra sempre, si no hi ha indicacions: true
▸ Una pàgina com a màxim…
:::

[Font: …]{.font}         ← nota de font sota una taula o un gràfic

## Gràcies {.tancament}  ← diapositiva de tancament (presentació web)
```

Els títols de nivell 1 (`#`) són separadors a les presentacions (fons negre, numerats 01, 02…).

## Gràfics amb R

```r
source("estils/infancia_paleta.R")
ggplot(dades, aes(x, n, fill = grup)) +
  geom_col() +
  scale_fill_infancia() +
  theme_infancia() +
  labs(caption = "Font: …")
num_ca(1234.5, 1)   # "1.234,5"
pct_ca(0.375)       # "37,5 %"
```

## Colors i tipografia

| Nom       | Hex       | Ús                                        |
|-----------|-----------|-------------------------------------------|
| vermell   | `#C00000` | Color principal: títols, capçaleres de taula, xifres |
| negre     | `#000000` | Text, fons dels separadors                |
| blanc     | `#FFFFFF` | Fons, text sobre vermell o negre          |
| gris fosc | `#595959` | Text secundari, indicacions, fonts        |
| gris mig  | `#BDBDBD` | Línies i vores                            |
| gris clar | `#E6E6E6` | Línies de quadrícula                      |
| gris pàl·lid | `#F4F4F4` | Fons de caixes, files alternes         |

Tipografia: **Arial** a tot arreu.

## Logos

Els 12 logos oficials són a `_extensions/infancia/assets/logos/`. No es modifiquen ni es deformen.

| Versió        | Fitxers                         | Ús                                   |
|---------------|---------------------------------|--------------------------------------|
| Color         | `sccicles_h2/h3`, `sccicles_c2/c3` | Sobre fons blanc                  |
| Blanc         | `sccicles_blanc_*`              | Sobre fons vermell o negre           |
| Blanc i negre | `sccicles_bn_*`                 | Impressió en blanc i negre           |

`h` = horitzontal, `c` = centrat; `2` = gran, `3` = petit.

## Notes

- **Word:** en obrir l'informe, Word pregunta si vol actualitzar els camps. Digues que **sí**: així s'omplen l'índex, el títol de la capçalera i la versió i la data del peu.
- **PowerPoint:** Quarto fa servir els dissenys PORTADA, SEPARADOR i CONTINGUT de la plantilla. Els dissenys NOMES_TITOL i TANCAMENT hi són per afegir-los a mà des de PowerPoint (*Inici › Disseny*).
- **PDF:** fa servir Arial si és instal·lada (a Windows ho és sempre); si no, Liberation Sans.
- Si el client canvia les plantilles: substitueix els fitxers de `plantilles/originals/` i executa `python eines/construeix_referencies.py`.
