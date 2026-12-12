-- Resolve the ordinary LaTeX equation, figure and table references that
-- Pandoc leaves as links, and add visible numbering to their targets.
-- Word receives editable mathematics and bookmarked, clickable references.
function Pandoc(doc)
  local refs = {}
  local chapter, equations, figures, tables = 0, 0, 0, 0
  local chaptered = pandoc.utils.stringify(doc.meta['word-chapter-numbering'] or '') == 'true'
  local function number(n)
    if chaptered and chapter > 0 then return tostring(chapter) .. '.' .. tostring(n) end
    return tostring(n)
  end
  local function labelref(id, value, kind)
    if id and id ~= '' and not id:match('^wordauto%-eq%-%d+$') then refs[id] = {number = value, kind = kind} end
  end
  local function caption_prefix(caption, prefix, bookmark)
    if caption and caption.long and #caption.long > 0 then
      local block = caption.long[1]
      if block.t == 'Plain' or block.t == 'Para' then
        table.insert(block.content, 1, pandoc.Str(prefix .. ':'))
        table.insert(block.content, 2, pandoc.Space())
        if bookmark and bookmark ~= '' then
          table.insert(block.content, 1, pandoc.Span({}, pandoc.Attr(bookmark)))
        end
      end
    end
  end
  doc = doc:walk({
    traverse = 'topdown',
    Header = function(h)
      if chaptered and h.level == 1 and not h.classes:includes('unnumbered') then
        chapter = chapter + 1; equations = 0; figures = 0; tables = 0
      end
      return h
    end,
    Math = function(m)
      if m.mathtype ~= 'DisplayMath' then return nil end
      local ids = {}
      for id in m.text:gmatch('\\label%s*{([^{}]+)}') do table.insert(ids, id) end
      local marked = false
      for _, id in ipairs(ids) do
        if id:match('^wordauto%-eq%-%d+$') then marked = true end
      end
      if not marked then return nil end
      equations = equations + 1
      local n = number(equations)
      local inlines = pandoc.List()
      for _, id in ipairs(ids) do
        if not id:match('^wordauto%-eq%-%d+$') then
          labelref(id, n, 'Equation')
          inlines:insert(pandoc.Span({}, pandoc.Attr(id)))
        end
      end
      local clean = m.text:gsub('\\label%s*{[^{}]+}', '')
      inlines:insert(pandoc.Math('DisplayMath', clean))
      inlines:insert(pandoc.Space())
      inlines:insert(pandoc.Str('(' .. n .. ')'))
      return inlines
    end,
    Figure = function(f)
      figures = figures + 1
      local n = number(figures)
      labelref(f.identifier, n, 'Figure')
      caption_prefix(f.caption, 'Figure ' .. n, f.identifier)
      return f
    end,
    Div = function(d)
      if #d.content == 1 and d.content[1].t == 'Table' then
        tables = tables + 1
        local n = number(tables)
        local t = d.content[1]
        labelref(d.identifier, n, 'Table'); labelref(t.identifier, n, 'Table')
        caption_prefix(t.caption, 'Table ' .. n)
        t.attributes['data-word-numbered'] = 'yes'
        d.content[1] = t
        return d
      end
    end,
    Table = function(t)
      if t.attributes['data-word-numbered'] == 'yes' then
        t.attributes['data-word-numbered'] = nil
        return t
      end
      if t.caption and t.caption.long and #t.caption.long > 0 then
        tables = tables + 1
        local n = number(tables)
        labelref(t.identifier, n, 'Table')
        caption_prefix(t.caption, 'Table ' .. n)
        return t
      end
    end
  })
  return doc:walk({Link = function(link)
    local ref = link.attributes['reference']
    if not ref and link.target:sub(1,1) == '#' then ref = link.target:sub(2) end
    if ref and refs[ref] then
      local n = refs[ref].number
      if link.attributes['reference-type'] == 'eqref' then n = '(' .. n .. ')'
      elseif link.attributes['reference-type'] == 'autoref' then n = refs[ref].kind .. ' ' .. n end
      link.content = {pandoc.Str(n)}
      return link
    end
  end})
end
