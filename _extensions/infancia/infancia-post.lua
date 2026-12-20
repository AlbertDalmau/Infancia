--[[
infancia-post.lua · s'executa després dels filtres de Quarto (at: post-render)

Word: Quarto posa cada taula amb títol dins una taula-marc d'una sola cel·la,
amb el títol en cursiva i tot centrat. Aquí es treu el marc: queda el títol
(«Taula 1. …») amb l'estil «Table Caption» de la plantilla i la taula a sota
amb l'estil «Table» (capçalera vermella). Es manté l'identificador perquè les
referències @tbl-… continuïn funcionant.
]]

if not quarto.doc.is_format("docx") then return {} end

local function taules_dins(blocs)
  local n = 0
  pandoc.Blocks(blocs):walk { Table = function() n = n + 1 end }
  return n
end

local function es_marc(t)
  if #t.colspecs ~= 1 or #t.bodies ~= 1 then return false end
  local files = t.bodies[1].body
  if #files ~= 1 or #files[1].cells ~= 1 then return false end
  return taules_dins(files[1].cells[1].contents) >= 1
end

local function neteja_titol(inl)
  local net, fet = pandoc.Inlines {}, false
  for _, x in ipairs(inl) do
    if x.t == "RawInline" and x.text:match("^%s*<w:pPr>") then
      -- format de títol de figura posat per Quarto: fora
    elseif not fet and x.t == "Str" and x.text == ":" then
      net:insert(pandoc.Str(".")); fet = true
    else
      net:insert(x)
    end
  end
  return net
end

return {
  {
    Table = function(t)
      if not es_marc(t) then return nil end
      local cel = t.bodies[1].body[1].cells[1].contents
      local id = ""
      local sortida = pandoc.Blocks {}
      local function recull(blocs)
        for _, b in ipairs(blocs) do
          if b.t == "Div" then
            if b.identifier ~= "" and id == "" then id = b.identifier end
            recull(b.content)
          elseif b.t == "Table" then
            sortida:insert(b)
          elseif b.t == "Para" or b.t == "Plain" then
            sortida:insert(pandoc.Div({ pandoc.Para(neteja_titol(b.content)) }, { ["custom-style"] = "Table Caption" }))
          else
            sortida:insert(b)
          end
        end
      end
      recull(cel)
      return pandoc.Div(sortida, pandoc.Attr(id))
    end
  }
}
