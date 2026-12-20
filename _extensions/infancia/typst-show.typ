#show: doc => infancia(
$if(title)$
  title: [$title$],
$endif$
$if(subtitle)$
  subtitle: [$subtitle$],
$endif$
$if(by-author)$
  authors: (
$for(by-author)$
    ( name: [$it.name.literal$] ),
$endfor$
  ),
$endif$
$if(date)$
  date: [$date$],
$endif$
$if(versio)$
  versio: [$versio$],
$endif$
$if(per-a)$
  per-a: [$per-a$],
$endif$
$if(departament)$
  departament: [$departament$],
$endif$
$if(etiqueta)$
  etiqueta: [$etiqueta$],
$endif$
$if(lang)$
  lang: "$lang$",
$endif$
  toc: $if(index-pdf)$$index-pdf$$else$true$endif$,
  doc,
)
