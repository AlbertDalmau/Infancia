# ============================================================
# estils/infancia_paleta.R · tema ggplot2 i escales de color
# Identitat de la Secretaria de Cicles de Vida i Ciutadania (DGPPIA)
#
# Ús:
#   source("estils/infancia_paleta.R")
#   ggplot(dades, aes(x, y, fill = grup)) +
#     geom_col() +
#     scale_fill_infancia() +
#     theme_infancia()
# ============================================================

infancia_colors <- c(
  vermell   = "#C00000",
  negre     = "#000000",
  gris_fosc = "#595959",
  gris_mig  = "#BDBDBD",
  gris_clar = "#E6E6E6",
  gris_pal  = "#F4F4F4",
  blanc     = "#FFFFFF"
)

# Ordre per a categories: el vermell destaca; la resta, en grisos
infancia_paleta_categories <- c("#C00000", "#595959", "#BDBDBD", "#000000", "#E6E6E6")

infancia_lletra <- "Arial"

theme_infancia <- function(base_size = 11, base_family = infancia_lletra) {
  ggplot2::theme_minimal(base_size = base_size, base_family = base_family) +
    ggplot2::theme(
      text               = ggplot2::element_text(colour = "#000000"),
      plot.title         = ggplot2::element_text(face = "bold", colour = "#C00000", size = base_size * 1.3),
      plot.subtitle      = ggplot2::element_text(colour = "#595959"),
      plot.caption       = ggplot2::element_text(colour = "#595959", size = base_size * 0.75, hjust = 0),
      plot.title.position   = "plot",
      plot.caption.position = "plot",
      axis.title         = ggplot2::element_text(colour = "#595959", size = base_size * 0.9),
      axis.text          = ggplot2::element_text(colour = "#595959"),
      axis.line.x        = ggplot2::element_line(colour = "#BDBDBD"),
      panel.grid.major.y = ggplot2::element_line(colour = "#E6E6E6", linewidth = 0.4),
      panel.grid.major.x = ggplot2::element_blank(),
      panel.grid.minor   = ggplot2::element_blank(),
      legend.position    = "top",
      legend.justification = "left",
      legend.title       = ggplot2::element_blank(),
      strip.text         = ggplot2::element_text(face = "bold", hjust = 0)
    )
}

scale_fill_infancia <- function(...) {
  ggplot2::scale_fill_manual(values = infancia_paleta_categories, ...)
}

scale_colour_infancia <- function(...) {
  ggplot2::scale_colour_manual(values = infancia_paleta_categories, ...)
}
scale_color_infancia <- scale_colour_infancia

# Escala contínua: del gris pàl·lid al vermell
scale_fill_infancia_continua <- function(...) {
  ggplot2::scale_fill_gradient(low = "#F4F4F4", high = "#C00000", ...)
}

# Format català de xifres: 1.234,5 i 37,5 %
num_ca <- function(x, decimals = 0) {
  formatC(x, format = "f", digits = decimals, big.mark = ".", decimal.mark = ",")
}
pct_ca <- function(x, decimals = 1) {
  paste0(num_ca(100 * x, decimals), " %")
}
