-- Microsoft 365 report Markdown is headings, paragraphs, bullet lists and tables of literal text, with no attributes
-- and no metadata. Anything else means a value escaped its encoding, so the conversion stops before Pandoc's DOCX
-- writer can read or fetch anything. m365_doc_styles.py holds this file's digest: update it with any change here.
local allowed = {Header = true, Para = true, Plain = true, BulletList = true, Table = true, Str = true, Space = true}

local function check(element)
  if not allowed[element.t] then
    error("unexpected element in the report: " .. element.t)
  end
  if element.t == "Header" or element.t == "Table" then
    local attr = element.attr
    if attr.identifier ~= "" or #attr.classes > 0 or #attr.attributes > 0 then
      error("unexpected attributes in the report: " .. element.t)
    end
  end
end

Block = check
Inline = check

function Meta(meta)
  if next(meta) ~= nil then
    error("unexpected metadata in the report")
  end
end
