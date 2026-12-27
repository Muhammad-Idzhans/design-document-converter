-- Design Document and Azure Resources Markdown contains names, tags, slide text and AI text. Pandoc's DOCX writer reads or
-- downloads whatever an image points to, so only the pictures this application extracted for the same document may stay.
-- They are listed, one path on each line, in DOC_ALLOWED_IMAGES; without it no image is allowed. The text around anything
-- that is removed stays. doc_styles.py holds this file's digest: update it with any change here.
local images = {}
for path in (os.getenv("DOC_ALLOWED_IMAGES") or ""):gmatch("[^\n]+") do images[path] = true end

function Image(image)
  if not images[image.src] then return image.caption end
end

-- A picture with a caption is a figure. Without its picture only the caption is left, once.
function Figure(figure)
  local found = false
  figure.content:walk({Image = function() found = true end})
  if not found then return figure.content end
end

function Link(link)
  local target = link.target:lower()
  if not (target:match("^https?://") or target:match("^mailto:") or target:match("^#")) then return link.content end
end

function RawBlock() return {} end
function RawInline() return {} end
function Meta() return pandoc.Meta({}) end
