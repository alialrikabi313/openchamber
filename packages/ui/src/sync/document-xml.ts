import { strToU8, type Unzipped } from "fflate"

const decodeXmlCodePoint = (code: string, radix: number): string => {
  const value = Number.parseInt(code, radix)
  if (value < 0 || value > 0x10FFFF || (value >= 0xD800 && value <= 0xDFFF)) return "�"
  return String.fromCodePoint(value)
}

export const decodeXml = (value: string): string => value
  .replace(/&#x([0-9a-f]+);/gi, (_, code: string) => decodeXmlCodePoint(code, 16))
  .replace(/&#([0-9]+);/g, (_, code: string) => decodeXmlCodePoint(code, 10))
  .replace(/&lt;/g, "<")
  .replace(/&gt;/g, ">")
  .replace(/&quot;/g, '"')
  .replace(/&apos;/g, "'")
  .replace(/&amp;/g, "&")

export const attribute = (tag: string, name: string): string | undefined => {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")
  const match = tag.match(new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "i"))
  return decodeXml(match?.[1] ?? match?.[2] ?? "") || undefined
}

const textDecoder = new TextDecoder()
export const xml = (archive: Unzipped, path: string): string => {
  const bytes = archive[path]
  return bytes ? textDecoder.decode(bytes) : ""
}

export const columnName = (index: number): string => {
  let value = index + 1
  let result = ""
  while (value > 0) {
    value -= 1
    result = String.fromCharCode(65 + (value % 26)) + result
    value = Math.floor(value / 26)
  }
  return result
}

export const columnIndex = (name: string): number => {
  let result = 0
  for (const character of name.toUpperCase()) result = result * 26 + character.charCodeAt(0) - 64
  return result - 1
}

const withoutNamespacePrefix = (source: string): string => {
  const root = source.match(/<[a-z_][^<>]*>/i)?.[0] ?? ""
  const prefix = root.match(/^<([\w.-]+):(?:worksheet|workbook|sst|styleSheet|table)\b/)?.[1]
  if (!prefix) return source
  const hasDefault = /\sxmlns\s*=/.test(root)
  const declaration = new RegExp(`\\sxmlns:${prefix}\\s*=\\s*("[^"]*"|'[^']*')`)
  const openRoot = root.replace(declaration, (match, value: string) => (hasDefault ? "" : ` xmlns=${value}`))
  return source.replace(root, openRoot).replace(new RegExp(`<(/?)${prefix}:`, "g"), "<$1")
}

const withCellReferences = (worksheet: string): string => {
  if (!/<(?:row|c)(?=[\s/>])(?![^<>]*\sr\s*=)/.test(worksheet)) return worksheet
  let row = 0
  return worksheet.replace(/<row(?=[\s/>])[^>]*?\/>|<row(?=[\s/>])[^>]*>[\s\S]*?<\/row>/g, (rowXml) => {
    const declaredRow = attribute(rowXml.match(/^<row\b[^>]*>/)?.[0] ?? "", "r")
      ?? rowXml.match(/<c\s(?:[^<>]*\s)?r\s*=\s*["'][a-z]+(\d+)["']/i)?.[1]
    row = Number(declaredRow) || row + 1
    let column = -1
    return rowXml.replace(/<(row|c)(?=[\s/>])[^>]*>/g, (tag, name: string) => {
      const reference = attribute(tag, "r")
      if (name === "c") column = reference ? columnIndex(reference.replace(/\d+$/, "")) : column + 1
      if (reference) return tag
      return `<${name} r="${name === "c" ? columnName(column) : ""}${row}"${tag.slice(name.length + 1)}`
    })
  })
}

export const normalizeSpreadsheetParts = (archive: Unzipped): void => {
  for (const path of Object.keys(archive)) {
    if (!/^xl\/.*\.xml$/i.test(path)) continue
    const source = xml(archive, path)
    const unprefixed = withoutNamespacePrefix(source)
    const text = /<worksheet\b/.test(unprefixed) ? withCellReferences(unprefixed) : unprefixed
    if (text !== source) archive[path] = strToU8(text)
  }
}
