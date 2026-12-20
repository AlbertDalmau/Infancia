--[[
infancia.lua · components de la identitat DGPPIA per a tots els formats

  ::: {.xifres}            quadre de xifres clau (2-4 xifres)
  ::: {.xifra}
  1.234                    1r paràgraf: la xifra
  infants atesos           2n paràgraf: la descripció
  :::
  :::

  ::: {.missatge}          quadre de missatge clau (títol opcional: titol="…")
  La idea principal…
  :::

  ::: {.indicacio}         indicació en gris per a qui redacta.
  …                        S'esborra sempre, si no es posa  indicacions: true  al YAML.
  :::

  [Font: …]{.font}         nota de font sota taules i gràfics

Al Word, a més: portada, control del document, índex i numeració «1.», «1.1».
]]

local VERMELL, GRIS = "C00000", "595959"

local function fmt(f) return quarto.doc.is_format(f) end
local function es_docx() return fmt("docx") end
local function es_typst() return fmt("typst") end
local function es_pptx() return fmt("pptx") end

local function esc(s)
  return (s:gsub("&", "&amp;"):gsub("<", "&lt;"):gsub(">", "&gt;"):gsub('"', "&quot;"))
end
local function text(x) return pandoc.utils.stringify(x or "") end
local function typ(s) -- text pla dins una cadena Typst
  return (s:gsub("\\", "\\\\"):gsub('"', '\\"'))
end

local mostra_indicacions = false

-- ------------------------------------------------------------ Word: peces OpenXML
local function run(t, rpr)
  return '<w:r>' .. (rpr or '') .. '<w:t xml:space="preserve">' .. esc(t) .. '</w:t></w:r>'
end
local function rpr(opts)
  local s = '<w:rPr>'
  if opts.b then s = s .. '<w:b/><w:bCs/>' end
  if opts.color then s = s .. '<w:color w:val="' .. opts.color .. '"/>' end
  if opts.esp then s = s .. '<w:spacing w:val="' .. opts.esp .. '"/>' end
  if opts.sz then s = s .. '<w:sz w:val="' .. opts.sz .. '"/><w:szCs w:val="' .. opts.sz .. '"/>' end
  return s .. '</w:rPr>'
end
local function para(ppr, runs) return '<w:p><w:pPr>' .. ppr .. '</w:pPr>' .. runs .. '</w:p>' end
local function raw(x) return pandoc.RawBlock("openxml", x) end
local SALT = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

local function xifres_docx(items)
  local n = #items
  local amp = math.floor(9638 / n)
  local cel = ""
  for _, it in ipairs(items) do
    cel = cel .. '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="' .. amp .. '"/>'
      .. '<w:tcBorders><w:top w:val="none" w:color="FFFFFF" w:sz="0"/><w:left w:val="single" w:color="FFFFFF" w:sz="12"/>'
      .. '<w:bottom w:val="none" w:color="FFFFFF" w:sz="0"/><w:right w:val="single" w:color="FFFFFF" w:sz="12"/></w:tcBorders>'
      .. '<w:shd w:fill="F4F4F4" w:color="auto" w:val="clear"/>'
      .. '<w:tcMar><w:top w:type="dxa" w:w="160"/><w:left w:type="dxa" w:w="160"/><w:bottom w:type="dxa" w:w="160"/><w:right w:type="dxa" w:w="160"/></w:tcMar></w:tcPr>'
      .. para('<w:spacing w:after="40" w:before="0"/><w:jc w:val="center"/>', run(it.valor, rpr { b = true, color = VERMELL, sz = 48 }))
      .. para('<w:spacing w:after="0" w:before="0"/><w:jc w:val="center"/>', run(it.etiqueta, rpr { color = GRIS, sz = 18 }))
      .. '</w:tc>'
  end
  local graella = ""
  for _ = 1, n do graella = graella .. '<w:gridCol w:w="' .. amp .. '"/>' end
  return raw('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="9638"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
    .. graella .. '</w:tblGrid><w:tr>' .. cel .. '</w:tr></w:tbl>'
    .. '<w:p><w:pPr><w:spacing w:after="0" w:before="0"/></w:pPr></w:p>')
end

local function missatge_docx(titol, paragrafs)
  local caixa = '<w:pBdr><w:left w:val="single" w:color="C00000" w:sz="24" w:space="8"/></w:pBdr>'
    .. '<w:shd w:fill="F4F4F4" w:color="auto" w:val="clear"/>'
  local x = para(caixa .. '<w:spacing w:after="0" w:before="200"/><w:ind w:left="200" w:right="200"/>',
    run(titol, rpr { b = true, color = VERMELL }))
  for i, p in ipairs(paragrafs) do
    local despres = (i == #paragrafs) and "200" or "60"
    x = x .. para(caixa .. '<w:spacing w:after="' .. despres .. '" w:before="0"/><w:ind w:left="200" w:right="200"/>', run(p))
  end
  return raw(x)
end

-- ------------------------------------------------------------ Lectura dels components
local function llegeix_xifres(div)
  local items = {}
  for _, b in ipairs(div.content) do
    if b.t == "Div" and b.classes:includes("xifra") then
      local ps = {}
      for _, c in ipairs(b.content) do
        if c.t == "Para" or c.t == "Plain" then table.insert(ps, text(c)) end
      end
      table.insert(items, { valor = ps[1] or "", etiqueta = table.concat(ps, " ", 2) })
    end
  end
  return items
end

local function paragrafs(div)
  local ps = {}
  for _, c in ipairs(div.content) do
    if c.t == "Para" or c.t == "Plain" then table.insert(ps, text(c)) end
    if c.t == "BulletList" then
      for _, it in ipairs(c.content) do table.insert(ps, "• " .. text(it)) end
    end
  end
  return ps
end

-- ------------------------------------------------------------ Filtres
local function Div(div)
  if div.classes:includes("indicacio") then
    if not mostra_indicacions then return {} end
    if es_docx() then div.attributes["custom-style"] = "Indicacio" end
    return div
  end

  if div.classes:includes("xifres") then
    local items = llegeix_xifres(div)
    if es_docx() then return xifres_docx(items) end
    if es_typst() then
      local cel = {}
      for _, it in ipairs(items) do
        table.insert(cel, 'inf-xifra("' .. typ(it.valor) .. '", "' .. typ(it.etiqueta) .. '")')
      end
      return pandoc.RawBlock("typst", "#inf-xifres(" .. table.concat(cel, ", ") .. ")")
    end
    if es_pptx() then
      local files = {}
      for _, it in ipairs(items) do
        table.insert(files, { pandoc.Plain { pandoc.Strong(it.valor), pandoc.Space(), pandoc.Str(it.etiqueta) } })
      end
      return pandoc.BulletList(files)
    end
    return div -- HTML i revealjs: CSS
  end

  if div.classes:includes("missatge") then
    local titol = div.attributes["titol"] or "Missatge clau"
    if es_docx() then return missatge_docx(titol, paragrafs(div)) end
    if es_typst() then
      local cos = pandoc.write(pandoc.Pandoc(div.content), "typst")
      return pandoc.RawBlock("typst", '#inf-missatge("' .. typ(titol) .. '")[' .. cos .. ']')
    end
    if es_pptx() then
      local blocs = { pandoc.Para { pandoc.Strong(titol) } }
      for _, b in ipairs(div.content) do table.insert(blocs, b) end
      return blocs
    end
    if not div.attributes["titol"] then div.attributes["titol"] = titol end
    return div
  end
end

local function Span(sp)
  if sp.classes:includes("font") and es_docx() then
    return sp -- es converteix a paràgraf més avall (Para)
  end
end

local function Para(p)
  -- Un paràgraf que només conté [Font: …]{.font} → estil «Font de dades» al Word
  if #p.content == 1 and p.content[1].t == "Span" and p.content[1].classes:includes("font") then
    if es_docx() then
      return pandoc.Div({ pandoc.Para(p.content[1].content) }, { ["custom-style"] = "Font de dades" })
    end
    if es_typst() then
      return pandoc.RawBlock("typst", '#inf-font[' .. pandoc.write(pandoc.Pandoc({ pandoc.Plain(p.content[1].content) }), "typst") .. ']')
    end
  end
end

-- ------------------------------------------------------------ Word: numeració i portada
local function numera(doc)
  local meta = doc.meta
  if meta["numera-apartats"] == false then return doc end
  local n1, n2 = 0, 0
  doc.blocks = doc.blocks:walk {
    Header = function(h)
      if h.classes:includes("unnumbered") then return nil end
      if h.level == 1 then
        n1, n2 = n1 + 1, 0
        h.content:insert(1, pandoc.Str(n1 .. "."))
        h.content:insert(2, pandoc.Space())
      elseif h.level == 2 then
        n2 = n2 + 1
        h.content:insert(1, pandoc.Str(n1 .. "." .. n2))
        h.content:insert(2, pandoc.Space())
      end
      return h
    end
  }
  return doc
end

local function portada_docx(doc)
  local m = doc.meta
  local titol = text(m.title)
  local subtitol = text(m.subtitle)
  local autoria = ""
  if m.author then
    if pandoc.utils.type(m.author) == "List" then
      local ns = {}
      for _, a in ipairs(m.author) do
        table.insert(ns, text(a.name or a))
      end
      autoria = table.concat(ns, ", ")
    else
      autoria = text(m.author.name or m.author)
    end
  end
  local data = text(m.date)
  local versio = text(m.versio or "0.1 · esborrany")
  local per_a = text(m["per-a"] or "Direcció General de Prevenció i Protecció a la Infància i l'Adolescència (DGPPIA)")
  local dept = text(m.departament or "Departament de Drets Socials i Inclusió")
  local etiqueta = text(m.etiqueta or "INFORME EXECUTIU")

  -- Propietats del document per a la capçalera i el peu (camps DOCPROPERTY)
  m.titol = pandoc.MetaString(titol)
  m.versio = pandoc.MetaString(versio)
  m.data = pandoc.MetaString(data)
  -- El títol el fa la portada pròpia: Pandoc no l'ha de repetir
  m.subtitle, m.author, m.date = nil, nil, nil
  m.title = nil
  m.pagetitle = pandoc.MetaString(titol)

  local logo = "sccicles_h2.png" -- copiat al costat del document per format-resources
  local b = {}
  table.insert(b, pandoc.Para { pandoc.Image({}, logo, "", { width = "7.94cm", alt = "Generalitat de Catalunya. Departament de Drets Socials i Inclusió. Secretaria de Cicles de Vida i Ciutadania" }) })
  local fitxa = ""
  for _, f in ipairs { { "Per a: ", per_a }, { "Departament: ", dept }, { "Elaborat per: ", autoria }, { "Data: ", data }, { "Versió: ", versio } } do
    if f[2] ~= "" then
      fitxa = fitxa .. para('<w:spacing w:after="60"/>', run(f[1], rpr { b = true }) .. run(f[2]))
    end
  end
  table.insert(b, raw(
    para('<w:spacing w:after="240" w:before="3200"/>', run(etiqueta, rpr { b = true, color = VERMELL, esp = 40, sz = 22 }))
    .. para('<w:spacing w:after="240" w:before="0" w:line="240"/>', run(titol, rpr { b = true, color = "000000", sz = 56 }))
    .. (subtitol ~= "" and para('<w:pBdr><w:bottom w:val="single" w:color="C00000" w:sz="12" w:space="8"/></w:pBdr><w:spacing w:after="360"/>',
      run(subtitol, rpr { color = GRIS, sz = 28 })) or "")
    .. fitxa .. SALT))

  -- Control del document
  if m["control-versions"] ~= false then
    table.insert(b, raw(para('<w:pStyle w:val="TitolSenseNum"/>', run("Control del document"))))
    local files = {}
    local cv = m["control-versions"]
    if cv and pandoc.utils.type(cv) == "List" then
      for _, v in ipairs(cv) do
        table.insert(files, { text(v.versio), text(v.data), text(v.autoria), text(v.canvis) })
      end
    else
      table.insert(files, { versio, data, autoria, "Primera versió" })
    end
    local function cel(t) return { pandoc.Plain(pandoc.Str(t)) } end
    local cap = { cel("Versió"), cel("Data"), cel("Autoria"), cel("Canvis") }
    local cos = {}
    for _, f in ipairs(files) do table.insert(cos, { cel(f[1]), cel(f[2]), cel(f[3]), cel(f[4])}) end
    local t = pandoc.utils.from_simple_table(pandoc.SimpleTable({}, { "AlignDefault", "AlignDefault", "AlignDefault", "AlignDefault" },
      { 0.12, 0.18, 0.25, 0.45 }, cap, cos))
    table.insert(b, t)
  end

  -- Índex
  if m.index ~= false then
    table.insert(b, raw(para('<w:pStyle w:val="TitolSenseNum"/><w:spacing w:before="480"/>', run("Índex"))
      .. '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/><w:instrText xml:space="preserve">TOC \\h \\o "1-2"</w:instrText>'
      .. '<w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Per veure l\'índex, actualitzeu els camps del document.</w:t></w:r>'
      .. '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))
  end
  table.insert(b, raw(SALT))

  for i = #b, 1, -1 do table.insert(doc.blocks, 1, b[i]) end
  return doc
end

-- ------------------------------------------------------------ revealjs: separadors i tancament
local n_separador = 0
local function Header(h)
  if fmt("revealjs") then
    if h.level == 1 then
      n_separador = n_separador + 1
      h.attributes["background-color"] = "#000000"
      h.classes:insert("inf-separador")
      h.content:insert(1, pandoc.Span(string.format("%02d", n_separador), { class = "inf-num" }))
    elseif h.classes:includes("tancament") then
      h.attributes["background-color"] = "#C00000"
      h.classes:insert("inf-tancament")
    end
    return h
  end
end

return {
  {
    Meta = function(m)
      mostra_indicacions = (m.indicacions == true)
    end
  },
  { Div = Div, Span = Span, Para = Para, Header = Header },
  {
    Pandoc = function(doc)
      if es_docx() then
        doc = numera(doc)
        doc = portada_docx(doc)
      end
      return doc
    end
  }
}
