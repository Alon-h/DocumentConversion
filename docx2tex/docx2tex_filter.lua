-- Pandoc Lua filter to clean docx-to-latex conversion
-- Removes Pandoc's automatic dir="rtl" / dir="ltr" attributes which produce \RL{...} / \LR{...}
-- In documents with polyglossia/babel Hebrew settings, \RL is redundant and causes severe
-- rendering, list counter, and math layout issues.

function Span(el)
    if el.attributes and (el.attributes['dir'] == 'rtl' or el.attributes['dir'] == 'ltr') then
        return el.content
    end
end

function Div(el)
    if el.attributes and (el.attributes['dir'] == 'rtl' or el.attributes['dir'] == 'ltr') then
        return el.content
    end
end

function Header(el)
    if el.attributes and el.attributes['dir'] then
        el.attributes['dir'] = nil
        return el
    end
end
