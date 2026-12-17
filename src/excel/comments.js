/**
 * Legacy cell comments (notes) writing.
 *
 * A comment is stored twice in an xlsx package: the text lives in
 * `xl/commentsN.xml` (one `<comment>` per cell, with authors referenced by
 * index) and the yellow note box lives in a VML drawing linked through the
 * worksheet's `<legacyDrawing r:id>`. This module updates both consistently,
 * creates the parts and relationships for a workbook that had no comments yet,
 * and leaves non-comment VML shapes (controls, buttons) untouched.
 *
 * Modern threaded comments (`xl/threadedComments/...`) are a separate feature
 * and are preserved byte for byte, not edited here.
 */

import { posix } from 'node:path'
import { fail } from './errors.js'
import {
  attr, child, children, el, getText, localName, removeChild, setAttr, text,
} from './xml.js'
import { formatCellRef, parseCellRef } from './refs.js'
import { insertWorksheetElement } from './workbook.js'

const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'
const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing'
const DEFAULT_AUTHOR = 'DSH'
const VML_NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"'

function nextNumberedPart(workbook, prefix, suffix) {
  const pattern = new RegExp(`^${prefix.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&')}(\\d+)${suffix.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&')}$`, 'u')
  let maximum = 0
  for (const name of workbook.entries.keys()) {
    const match = pattern.exec(name)
    if (match !== null) maximum = Math.max(maximum, Number(match[1]))
  }
  let candidate = maximum + 1
  while (workbook.hasPart(`${prefix}${candidate}${suffix}`)) candidate++
  return `${prefix}${candidate}${suffix}`
}

function existingCommentsRelation(workbook, sheet) {
  return workbook.relationshipPart(sheet.partName, relation => relation.type.endsWith('/comments'))
}

function existingLegacyDrawing(workbook, sheet) {
  const relation = workbook.relationshipPart(sheet.partName, item => item.type.endsWith('/vmlDrawing'))
  return relation
}

/**
 * Parse an existing comments part into a mutable model.
 * @param {any} workbook
 * @param {string} partName
 */
function readCommentsModel(workbook, partName) {
  const model = { authors: [], entries: [] }
  if (!workbook.hasPart(partName)) return model
  let doc
  try {
    doc = workbook.parsePart(partName)
  } catch {
    return model
  }
  const root = doc.children.find(node => node.type === 'element' && localName(node.name) === 'comments')
  if (root === undefined) return model
  model.authors = children(child(root, 'authors'), 'author').map(element => getText(element))
  for (const comment of children(child(root, 'commentList'), 'comment')) {
    const reference = attr(comment, 'ref') ?? ''
    if (reference === '') continue
    model.entries.push({
      ref: reference,
      authorId: Number(attr(comment, 'authorId') ?? 0),
      text: getText(child(comment, 'text')),
      shapeId: attr(comment, 'shapeId'),
    })
  }
  return model
}

function writeCommentsDoc(workbook, model) {
  const authors = [...model.authors]
  const authorIdFor = name => {
    const index = authors.indexOf(name)
    if (index !== -1) return index
    authors.push(name)
    return authors.length - 1
  }
  const commentList = []
  for (const entry of model.entries) {
    const author = model.authors[entry.authorId] ?? DEFAULT_AUTHOR
    const authorId = authorIdFor(author)
    const textNode = el('t', { 'xml:space': 'preserve' }, [text(entry.text)])
    commentList.push(el('comment', {
      ref: entry.ref,
      authorId: String(authorId),
      ...(entry.shapeId === undefined ? {} : { shapeId: entry.shapeId }),
    }, [el('text', {}, [textNode])]))
  }
  const authorsElement = el('authors', {}, authors.map(author => el('author', {}, [text(author)])))
  const listElement = el('commentList', {}, commentList)
  return el('comments', { xmlns: workbook.mainNs }, [authorsElement, listElement])
}

function noteShapeXml(entry, index, idBase) {
  const parsed = parseCellRef(entry.ref)
  const row = parsed.row - 1
  const column = parsed.col - 1
  const shapeId = `_x0000_s${idBase + index}`
  const zIndex = index + 1
  return `<v:shape id="${shapeId}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:104pt;height:74pt;z-index:${zIndex};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${column}, 15, ${row}, 2, ${column + 2}, 15, ${row + 3}, 5</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`
}

function stripNoteShapes(vml) {
  const shapePattern = /<(?:v:)?shape\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:v:)?shape>)/gu
  return vml.replace(shapePattern, match => (/ObjectType\s*=\s*["']Note["']/u.test(match) ? '' : match))
}

function ensureVmlNamespaces(vml) {
  return vml.replace(/<((?:\w+:)?xml)\b([^>]*)>/u, (whole, tag, attrs) => {
    let next = attrs
    for (const declaration of ['xmlns:v="urn:schemas-microsoft-com:vml"', 'xmlns:o="urn:schemas-microsoft-com:office:office"', 'xmlns:x="urn:schemas-microsoft-com:office:excel"']) {
      const prefix = declaration.slice(0, declaration.indexOf('='))
      if (!new RegExp(`\\b${prefix}\\s*=`, 'u').test(next)) next += ` ${declaration}`
    }
    return `<${tag}${next}>`
  })
}

function buildVml(existing, entries) {
  const stripped = existing === undefined ? '' : stripNoteShapes(existing)
  let idBase = 1025
  const idPattern = /id\s*=\s*["']_x0000_s(\d+)["']/gu
  let idMatch
  while ((idMatch = idPattern.exec(stripped)) !== null) {
    idBase = Math.max(idBase, Number(idMatch[1]) + 1)
  }
  const shapes = entries.map((entry, index) => noteShapeXml(entry, index, idBase)).join('')
  if (existing === undefined || existing.trim() === '') {
    return `<xml ${VML_NS}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`
  }
  let output = stripped
  output = ensureVmlNamespaces(output)
  if (!/id\s*=\s*["']_x0000_t202["']/u.test(output)) {
    const shapeType = `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`
    const layoutMatch = /<(?:o:)?shapelayout\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:o:)?shapelayout>)/u.exec(output)
    if (layoutMatch !== null) {
      output = output.slice(0, layoutMatch.index + layoutMatch[0].length) + shapeType + output.slice(layoutMatch.index + layoutMatch[0].length)
    } else {
      output = output.replace(/<((?:\w+:)?xml)\b[^>]*>/u, whole => `${whole}${shapeType}`)
    }
  }
  const closing = /<\/((?:\w+:)?xml)\s*>\s*$/u.exec(output)
  if (closing !== null) {
    return output.slice(0, closing.index) + shapes + output.slice(closing.index)
  }
  return output + shapes
}

function normalizeCommentEntries(operation) {
  const entries = []
  const raw = []
  const cellEntries = operation.commentCells ?? operation.cells
  if (cellEntries !== undefined) {
    if (!Array.isArray(cellEntries) || cellEntries.length === 0) {
      fail('INVALID_OPERATION', 'comment cells must be a non-empty array of {ref, text} objects')
    }
    for (const item of cellEntries) {
      if (item === null || typeof item !== 'object' || Array.isArray(item)) {
        fail('INVALID_OPERATION', 'each comment cells entry must be an object such as {"ref":"A1","text":"..."}')
      }
      raw.push(item)
    }
  }
  if (operation.ref !== undefined || operation.text !== undefined || operation.remove === true) {
    if (typeof operation.ref !== 'string' || operation.ref.trim() === '') {
      fail('INVALID_OPERATION', 'comment needs ref (a cell reference such as A1) when text/remove is given')
    }
    raw.push({
      ref: operation.ref,
      ...(operation.text === undefined ? {} : { text: operation.text }),
      ...(operation.remove === undefined ? {} : { remove: operation.remove }),
      ...(operation.author === undefined ? {} : { author: operation.author }),
    })
  }
  if (raw.length === 0) {
    fail('INVALID_OPERATION', 'comment needs commentCells (an array of {ref, text}) or ref plus text/remove')
  }
  if (raw.length > 5000) fail('INVALID_OPERATION', 'at most 5000 comment cells are allowed per operation')
  const seen = new Set()
  for (const item of raw) {
    if (typeof item.ref !== 'string' || item.ref.trim() === '') {
      fail('INVALID_OPERATION', 'each comment entry needs ref (a cell reference such as A1)')
    }
    let parsed
    try {
      parsed = parseCellRef(item.ref)
    } catch (error) {
      fail('INVALID_OPERATION', `comment ref "${item.ref}" is invalid: ${error instanceof Error ? error.message : String(error)}`)
    }
    const reference = formatCellRef(parsed.row, parsed.col)
    if (seen.has(reference)) fail('INVALID_OPERATION', `comment cells contains ${reference} more than once`)
    seen.add(reference)
    const remove = item.remove === true || item.text === null
    if (!remove) {
      if (typeof item.text !== 'string') {
        fail('INVALID_OPERATION', `comment ${reference} needs a string text (or text:null / remove:true to delete it)`)
      }
      if (item.text.length > 32_767) fail('INVALID_OPERATION', `comment ${reference} exceeds the 32767 character limit`)
    }
    if (item.author !== undefined && (typeof item.author !== 'string' || item.author.trim() === '')) {
      fail('INVALID_OPERATION', `comment ${reference} author must be a non-empty string`)
    }
    entries.push({
      ref: reference,
      remove,
      text: remove ? undefined : item.text,
      author: typeof item.author === 'string' && item.author.trim() !== '' ? item.author.trim() : undefined,
      rawAuthor: item.author,
    })
  }
  return entries
}

/**
 * Apply one `comment` operation to a worksheet. Returns whether anything
 * changed. The caller owns marking the worksheet root dirty.
 * @param {any} workbook
 * @param {any} sheet
 * @param {any} root
 * @param {any} operation
 * @param {{defaultAuthor?: string}} [options]
 */
export function applyComments(workbook, sheet, root, operation, options = {}) {
  const entries = normalizeCommentEntries(operation)
  let changed = false
  const commentsRelation = existingCommentsRelation(workbook, sheet)
  const commentsPart = commentsRelation?.partName ?? nextNumberedPart(workbook, 'xl/comments', '.xml')
  const model = readCommentsModel(workbook, commentsPart)
  const defaultAuthor = typeof operation.author === 'string' && operation.author.trim() !== ''
    ? operation.author.trim()
    : typeof options.defaultAuthor === 'string' && options.defaultAuthor !== ''
      ? options.defaultAuthor
      : DEFAULT_AUTHOR

  for (const entry of entries) {
    const index = model.entries.findIndex(item => item.ref === entry.ref)
    if (entry.remove) {
      if (index !== -1) {
        model.entries.splice(index, 1)
        changed = true
      }
      continue
    }
    const authorName = entry.author ?? defaultAuthor
    let authorId = model.authors.indexOf(authorName)
    if (authorId === -1) {
      model.authors.push(authorName)
      authorId = model.authors.length - 1
    }
    if (index !== -1) {
      if (model.entries[index].text === entry.text && model.authors[model.entries[index].authorId] === authorName) continue
      model.entries[index].text = entry.text
      model.entries[index].authorId = authorId
      changed = true
    } else {
      model.entries.push({ ref: entry.ref, text: entry.text, authorId, author: authorName })
      changed = true
    }
  }
  if (!changed) return { changed: false }

  // Keep a single shape per comment; reassign shape ids in ref order.
  const sorted = [...model.entries].sort((a, b) => {
    const left = parseCellRef(a.ref)
    const right = parseCellRef(b.ref)
    return left.row - right.row || left.col - right.col
  })
  model.entries = sorted

  if (model.entries.length > 0) {
    const commentsDoc = writeCommentsDoc(workbook, model)
    if (commentsRelation === undefined) {
      const relationId = workbook.nextRelationshipId(sheet.partName)
      workbook.addRelationship(sheet.partName, relationId, workbook.strict ? workbook.rNs + '/comments' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', posix.relative(posix.dirname(sheet.partName), commentsPart))
    }
    workbook.addXmlPart(commentsPart, commentsDoc)
    workbook.setContentType(commentsPart, CT_COMMENTS)

    // VML drawing / legacyDrawing
    const vmlRelation = existingLegacyDrawing(workbook, sheet)
    const vmlPart = vmlRelation?.partName ?? nextNumberedPart(workbook, 'xl/drawings/vmlDrawing', '.vml')
    const existingVml = workbook.hasPart(vmlPart) ? workbook.textPart(vmlPart) ?? '' : undefined
    workbook.addRawPart(vmlPart, Buffer.from(buildVml(existingVml, model.entries), 'utf8'))
    workbook.setContentType(vmlPart, CT_VML)
    let legacy = child(root, 'legacyDrawing')
    if (vmlRelation === undefined) {
      const relationId = workbook.nextRelationshipId(sheet.partName)
      workbook.addRelationship(sheet.partName, relationId, `${workbook.rNs}/vmlDrawing`, posix.relative(posix.dirname(sheet.partName), vmlPart))
      if (attr(root, 'xmlns:r') === undefined) setAttr(root, 'xmlns:r', workbook.rNs)
      if (legacy === undefined) {
        legacy = el('legacyDrawing', { 'r:id': relationId })
        insertWorksheetElement(root, legacy)
      } else {
        setAttr(legacy, 'r:id', relationId)
      }
    } else if (legacy === undefined) {
      if (attr(root, 'xmlns:r') === undefined) setAttr(root, 'xmlns:r', workbook.rNs)
      legacy = el('legacyDrawing', { 'r:id': vmlRelation.id })
      insertWorksheetElement(root, legacy)
    } else {
      setAttr(legacy, 'r:id', vmlRelation.id)
    }
  } else {
    // No comments left: drop the comments part and its relationship. Remove
    // the VML drawing only when it no longer contains any shapes, so controls
    // and buttons in the same legacy drawing survive.
    const vmlRelation = existingLegacyDrawing(workbook, sheet)
    if (commentsRelation !== undefined) {
      workbook.removeRelationship(sheet.partName, commentsRelation.id)
      workbook.deletePart(commentsRelation.partName)
      workbook.removeContentType(commentsRelation.partName)
    } else {
      workbook.deletePart(commentsPart)
      workbook.removeContentType(commentsPart)
    }
    if (vmlRelation !== undefined) {
      const existingVml = workbook.hasPart(vmlRelation.partName) ? workbook.textPart(vmlRelation.partName) ?? '' : ''
      const remaining = stripNoteShapes(existingVml)
      if (!/<(?:v:)?shape\b/iu.test(remaining)) {
        const legacy = child(root, 'legacyDrawing')
        if (legacy !== undefined) {
          const rid = [...legacy.attrs].find(item => localName(item.name) === 'id')?.value
          if (rid === vmlRelation.id) removeChild(root, legacy)
        }
        workbook.removeRelationship(sheet.partName, vmlRelation.id)
        workbook.deletePart(vmlRelation.partName)
        workbook.removeContentType(vmlRelation.partName)
      } else {
        workbook.addRawPart(vmlRelation.partName, remaining)
      }
    }
  }
  return { changed: true }
}

/** Convenience for tests and diagnostics: whether a worksheet has any comments. */
export function commentCount(workbook, sheet) {
  const relation = existingCommentsRelation(workbook, sheet)
  if (relation === undefined || !workbook.hasPart(relation.partName)) return 0
  const model = readCommentsModel(workbook, relation.partName)
  return model.entries.length
}
