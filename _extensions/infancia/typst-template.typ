// Plantilla PDF · Infància · DGPPIA
// Mateixa estructura que «Plantilla Informe executiu.docx»

#let vermell = rgb("#C00000")
#let gris-fosc = rgb("#595959")
#let gris-mig = rgb("#BDBDBD")
#let gris-clar = rgb("#E6E6E6")
#let gris-pal = rgb("#F4F4F4")
#let lletra = ("Arial", "Liberation Sans", "Arimo", "Helvetica")

// Xifres clau
#let inf-xifra(valor, etiqueta) = (valor, etiqueta)
#let inf-xifres(..items) = {
  let xs = items.pos()
  block(above: 1em, below: 1em, grid(
    columns: (1fr,) * xs.len(), column-gutter: 4pt,
    ..xs.map(x => block(fill: gris-pal, inset: 10pt, width: 100%, align(center)[
      #text(fill: vermell, weight: "bold", size: 24pt)[#x.at(0)] \
      #v(-4pt)
      #text(fill: gris-fosc, size: 9pt)[#x.at(1)]
    ]))
  ))
}

// Missatge clau
#let inf-missatge(titol, cos) = block(
  width: 100%, fill: gris-pal, inset: (left: 12pt, rest: 9pt),
  stroke: (left: 3pt + vermell), above: 1em, below: 1em,
)[#text(fill: vermell, weight: "bold")[#titol] \ #cos]

// Font de dades
#let inf-font(cos) = block(above: 4pt, below: 1em, text(fill: gris-fosc, size: 8pt)[#cos])

#let infancia(
  title: none,
  subtitle: none,
  authors: (),
  date: none,
  versio: "0.1 · esborrany",
  per-a: "Direcció General de Prevenció i Protecció a la Infància i l'Adolescència (DGPPIA)",
  departament: "Departament de Drets Socials i Inclusió",
  etiqueta: "INFORME EXECUTIU",
  logo: "sccicles_h2.png",
  toc: true,
  numera: true,
  lang: "ca",
  doc,
) = {
  set document(title: title)
  set text(font: lletra, size: 11pt, lang: lang, fill: black)
  set par(leading: 0.65em, spacing: 0.9em, justify: false)

  set page(
    paper: "a4",
    margin: (top: 2.5cm, bottom: 2.5cm, left: 2cm, right: 2cm),
    header: context {
      if counter(page).get().first() > 1 {
        grid(columns: (1fr, auto), align: (left + bottom, right + bottom),
          image(logo, width: 4.5cm),
          text(size: 8pt, fill: gris-fosc)[#title · DGPPIA])
        v(-6pt)
        line(length: 100%, stroke: 0.6pt + vermell)
      }
    },
    footer: context {
      if counter(page).get().first() > 1 {
        set text(size: 8pt, fill: gris-fosc)
        grid(columns: (1fr, auto),
          [Informe executiu · #versio · #date],
          [#counter(page).display() de #counter(page).final().first()])
      }
    },
  )

  // Títols
  set heading(numbering: if numera { (..n) => {
    let ns = n.pos()
    if ns.len() == 1 { str(ns.at(0)) + "." } else { ns.map(str).join(".") }
  } } else { none })
  show heading.where(level: 1): it => block(above: 1.6em, below: 0.8em,
    text(fill: vermell, size: 16pt, weight: "bold")[#it])
  show heading.where(level: 2): it => block(above: 1.2em, below: 0.6em,
    text(fill: black, size: 13pt, weight: "bold")[#it])
  show heading.where(level: 3): it => block(above: 1em, below: 0.5em,
    text(fill: black, size: 11pt, weight: "bold")[#it])

  // Llistes i taules
  set list(marker: text(fill: vermell)[•])
  set table(
    stroke: 0.5pt + gris-mig,
    inset: (x: 6pt, y: 4pt),
    fill: (x, y) => if y == 0 { vermell } else if calc.even(y) { gris-pal } else { none },
  )
  show table.cell.where(y: 0): set text(fill: white, weight: "bold")
  show table: set text(size: 10pt)
  show figure.caption: set text(weight: "bold", size: 10pt)
  show figure.where(kind: table): set figure.caption(position: top)
  show figure.where(kind: table): set align(left)
  show figure.caption.where(kind: table): set align(left)
  show link: set text(fill: vermell)

  // Portada
  page(header: none, footer: none)[
    #image(logo, width: 7.94cm)
    #v(4.2cm)
    #text(fill: vermell, weight: "bold", size: 11pt, tracking: 2pt)[#etiqueta]
    #v(4pt)
    #text(weight: "bold", size: 28pt)[#title]
    #if subtitle != none {
      v(6pt)
      block(width: 100%, inset: (bottom: 8pt), stroke: (bottom: 1.5pt + vermell),
        text(fill: gris-fosc, size: 14pt)[#subtitle])
    }
    #v(14pt)
    #set par(spacing: 0.45em)
    *Per a:* #per-a \
    *Departament:* #departament \
    #if authors.len() > 0 [*Elaborat per:* #authors.map(a => a.name).join(", ") \ ]
    #if date != none [*Data:* #date \ ]
    *Versió:* #versio
  ]

  if toc {
    text(fill: vermell, weight: "bold", size: 14pt)[Índex]
    v(6pt)
    show outline.entry.where(level: 1): set text(weight: "bold")
    outline(title: none, depth: 2, indent: 1em)
    pagebreak()
  }

  doc
}
