package com.example.scan2office
import org.json.*
import java.io.ByteArrayOutputStream
import java.util.zip.*

object Office {
  private const val REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  private const val CT = "application/vnd.openxmlformats-officedocument."
  private const val A = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""
  private const val P = "$A xmlns:r=\"$REL\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\""
  private const val TREE = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"

  private fun esc(s: String) = s.filter { it >= ' ' || it == '\n' || it == '\t' }
    .replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;")
  private fun JSONArray.objects() = (0 until length()).map { getJSONObject(it) }
  private fun rows(b: JSONObject): List<List<String>> {
    val r = b.optJSONArray("rows") ?: return emptyList()
    return (0 until r.length()).map { i -> r.getJSONArray(i).let { row -> (0 until row.length()).map { row.optString(it) } } }
  }
  private fun rtl(s: String) = s.any { it in '\u0590'..'\u08FF' }
  private fun rels(vararg r: Pair<String, String>) =
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
    r.mapIndexed { i, (type, target) -> "<Relationship Id=\"rId${i + 1}\" Type=\"$REL/$type\" Target=\"$target\"/>" }.joinToString("") +
    "</Relationships>"

  private fun zip(files: Map<String, String>, types: Map<String, String>): ByteArray {
    val ct = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
      types.entries.joinToString("") { "<Override PartName=\"/${it.key}\" ContentType=\"$CT${it.value}+xml\"/>" } + "</Types>"
    val out = ByteArrayOutputStream()
    ZipOutputStream(out).use { z ->
      (files + ("[Content_Types].xml" to ct)).forEach { (name, xml) ->
        z.putNextEntry(ZipEntry(name)); z.write(xml.toByteArray()); z.closeEntry()
      }
    }
    return out.toByteArray()
  }

  fun build(type: String, blocks: JSONArray) = when (type) {
    "xlsx" -> xlsx(blocks.objects()); "pptx" -> pptx(blocks.objects()); else -> docx(blocks.objects())
  }

  private fun para(text: String, align: String, bold: Boolean, size: Int): String {
    val r = rtl(text)
    // in right-to-left paragraphs Word treats "left" as the start (right) side
    val jc = when { align == "center" -> "center"; (align == "right") != r -> "right"; else -> "left" }
    val pr = (if (r) "<w:bidi/>" else "") + "<w:jc w:val=\"$jc\"/>"
    val run = (if (bold) "<w:b/><w:bCs/>" else "") + "<w:sz w:val=\"$size\"/><w:szCs w:val=\"$size\"/>" + (if (r) "<w:rtl/>" else "")
    return "<w:p><w:pPr>$pr</w:pPr>" + text.split("\n").mapIndexed { i, line ->
      "<w:r><w:rPr>$run</w:rPr>" + (if (i > 0) "<w:br/>" else "") + "<w:t xml:space=\"preserve\">${esc(line)}</w:t></w:r>"
    }.joinToString("") + "</w:p>"
  }

  private fun docx(blocks: List<JSONObject>): ByteArray {
    val body = blocks.joinToString("") { b ->
      when (b.optString("kind")) {
        "table" -> {
          val t = rows(b); val n = t.maxOfOrNull { it.size } ?: 0
          if (n == 0) "" else "<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblBorders>" +
            listOf("top", "left", "bottom", "right", "insideH", "insideV").joinToString("") { "<w:$it w:val=\"single\" w:sz=\"4\"/>" } +
            "</w:tblBorders></w:tblPr><w:tblGrid>" + "<w:gridCol w:w=\"${9000 / n}\"/>".repeat(n) + "</w:tblGrid>" +
            t.joinToString("") { row -> "<w:tr>" + (0 until n).joinToString("") { "<w:tc>" + para(row.getOrElse(it) { "" }, "left", false, 22) + "</w:tc>" } + "</w:tr>" } +
            "</w:tbl><w:p/>"
        }
        "page" -> "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>"
        else -> { val h = b.optString("kind") == "heading"; para(b.optString("text"), b.optString("align"), h || b.optBoolean("bold"), if (h) 32 else 22) }
      }
    }
    return zip(mapOf("_rels/.rels" to rels("officeDocument" to "word/document.xml"),
      "word/document.xml" to "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>$body</w:body></w:document>"),
      mapOf("word/document.xml" to "wordprocessingml.document.main"))
  }

  private fun xlsx(blocks: List<JSONObject>): ByteArray {
    val all = blocks.flatMap { if (it.optString("kind") == "table") rows(it) else listOf(listOf(it.optString("text"))) }
    // every cell stays text, so leading zeros and ID numbers are kept as written
    val data = all.joinToString("") { row -> "<row>" + row.joinToString("") { "<c t=\"inlineStr\"><is><t xml:space=\"preserve\">${esc(it)}</t></is></c>" } + "</row>" }
    val view = if (all.any { r -> r.any { rtl(it) } }) "<sheetViews><sheetView workbookViewId=\"0\" rightToLeft=\"1\"/></sheetViews>" else ""
    val ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
    return zip(mapOf("_rels/.rels" to rels("officeDocument" to "xl/workbook.xml"),
      "xl/workbook.xml" to "<workbook $ns xmlns:r=\"$REL\"><sheets><sheet name=\"Scan\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
      "xl/_rels/workbook.xml.rels" to rels("worksheet" to "worksheets/sheet1.xml"),
      "xl/worksheets/sheet1.xml" to "<worksheet $ns>$view<sheetData>$data</sheetData></worksheet>"),
      mapOf("xl/workbook.xml" to "spreadsheetml.sheet.main", "xl/worksheets/sheet1.xml" to "spreadsheetml.worksheet"))
  }

  private fun slidePara(line: String, align: String, bold: Boolean, size: Int): String {
    val al = when (align) { "center" -> "ctr"; "right" -> "r"; else -> if (rtl(line)) "r" else "l" }
    return "<a:p><a:pPr algn=\"$al\" rtl=\"${if (rtl(line)) 1 else 0}\"/><a:r><a:rPr sz=\"$size\" b=\"${if (bold) 1 else 0}\"/><a:t>${esc(line)}</a:t></a:r></a:p>"
  }

  private fun frame(t: List<List<String>>, y: Int): String {
    val n = t.maxOfOrNull { it.size } ?: 0
    if (n == 0) return ""
    val line = listOf("lnL", "lnR", "lnT", "lnB").joinToString("") { "<a:$it w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:$it>" }
    val body = t.joinToString("") { row ->
      "<a:tr h=\"370000\">" + (0 until n).joinToString("") {
        "<a:tc><a:txBody><a:bodyPr/>" + slidePara(row.getOrElse(it) { "" }, "left", false, 1400) + "</a:txBody><a:tcPr>$line</a:tcPr></a:tc>"
      } + "</a:tr>"
    }
    val dir = if (t.any { r -> r.any { rtl(it) } }) " rtl=\"1\"" else ""
    return "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"3\" name=\"Table\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>" +
      "<p:xfrm><a:off x=\"457200\" y=\"$y\"/><a:ext cx=\"11277600\" cy=\"${370000 * t.size}\"/></p:xfrm>" +
      "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr$dir/><a:tblGrid>" +
      "<a:gridCol w=\"${11277600 / n}\"/>".repeat(n) + "</a:tblGrid>$body</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
  }

  private fun pptx(blocks: List<JSONObject>): ByteArray {
    // each table gets its own slide (12 rows each), titled by a heading just before it
    val slides = mutableListOf<List<JSONObject>>()
    var cur = mutableListOf<JSONObject>()
    fun flush() { if (cur.isNotEmpty()) slides.add(cur); cur = mutableListOf() }
    blocks.forEach { b ->
      when (b.optString("kind")) {
        "page" -> flush()
        "table" -> {
          val title = cur.lastOrNull()?.takeIf { it.optString("kind") == "heading" }
          if (title != null) cur.removeAt(cur.lastIndex)
          flush()
          rows(b).chunked(12).forEach { part ->
            val t = JSONObject().put("kind", "table").put("rows", JSONArray(part.map { JSONArray(it) }))
            slides.add(listOfNotNull(title, t))
          }
        }
        else -> cur.add(b)
      }
    }
    flush()
    if (slides.isEmpty()) slides.add(emptyList())
    val color = listOf("dk1" to "000000", "lt1" to "FFFFFF", "dk2" to "1F1F1F", "lt2" to "EEEEEE", "accent1" to "4472C4", "accent2" to "ED7D31",
      "accent3" to "A5A5A5", "accent4" to "FFC000", "accent5" to "5B9BD5", "accent6" to "70AD47", "hlink" to "0563C1", "folHlink" to "954F72")
      .joinToString("") { "<a:${it.first}><a:srgbClr val=\"${it.second}\"/></a:${it.first}>" }
    val font = "<a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"Arial\"/>"
    val fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    val theme = "<a:theme $A name=\"t\"><a:themeElements><a:clrScheme name=\"c\">$color</a:clrScheme>" +
      "<a:fontScheme name=\"f\"><a:majorFont>$font</a:majorFont><a:minorFont>$font</a:minorFont></a:fontScheme><a:fmtScheme name=\"s\">" +
      "<a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${"<a:ln>$fill</a:ln>".repeat(3)}</a:lnStyleLst>" +
      "<a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst>" +
      "<a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"
    val map = "bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" " + listOf("accent1","accent2","accent3","accent4","accent5","accent6","hlink","folHlink").joinToString(" ") { "$it=\"$it\"" }
    val files = mutableMapOf("_rels/.rels" to rels("officeDocument" to "ppt/presentation.xml"),
      "ppt/theme/theme1.xml" to theme,
      "ppt/slideMasters/slideMaster1.xml" to "<p:sldMaster $P><p:cSld><p:spTree>$TREE</p:spTree></p:cSld><p:clrMap $map/><p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>",
      "ppt/slideMasters/_rels/slideMaster1.xml.rels" to rels("slideLayout" to "../slideLayouts/slideLayout1.xml", "theme" to "../theme/theme1.xml"),
      "ppt/slideLayouts/slideLayout1.xml" to "<p:sldLayout $P><p:cSld><p:spTree>$TREE</p:spTree></p:cSld></p:sldLayout>",
      "ppt/slideLayouts/_rels/slideLayout1.xml.rels" to rels("slideMaster" to "../slideMasters/slideMaster1.xml"))
    val types = mutableMapOf("ppt/presentation.xml" to "presentationml.presentation.main", "ppt/theme/theme1.xml" to "theme",
      "ppt/slideMasters/slideMaster1.xml" to "presentationml.slideMaster", "ppt/slideLayouts/slideLayout1.xml" to "presentationml.slideLayout")
    slides.forEachIndexed { i, slide ->
      val table = slide.firstOrNull { it.optString("kind") == "table" }
      val text = slide.filter { it !== table }.joinToString("") { b ->
        val h = b.optString("kind") == "heading"
        b.optString("text").split("\n").joinToString("") { slidePara(it, b.optString("align"), h || b.optBoolean("bold"), if (h) 3200 else 1800) }
      }
      val height = if (table == null) 5943600 else 900000
      val box = if (text.isEmpty()) "" else "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Text\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr><a:xfrm><a:off x=\"457200\" y=\"457200\"/><a:ext cx=\"11277600\" cy=\"$height\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
        "<p:txBody><a:bodyPr wrap=\"square\"><a:normAutofit/></a:bodyPr>$text</p:txBody></p:sp>"
      val grid = if (table == null) "" else frame(rows(table), if (text.isEmpty()) 457200 else 1500000)
      val name = "ppt/slides/slide${i + 1}.xml"
      files[name] = "<p:sld $P><p:cSld><p:spTree>$TREE$box$grid</p:spTree></p:cSld></p:sld>"
      files["ppt/slides/_rels/slide${i + 1}.xml.rels"] = rels("slideLayout" to "../slideLayouts/slideLayout1.xml")
      types[name] = "presentationml.slide"
    }
    val ids = slides.indices.joinToString("") { "<p:sldId id=\"${256 + it}\" r:id=\"rId${it + 2}\"/>" }
    files["ppt/presentation.xml"] = "<p:presentation $P><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst>$ids</p:sldIdLst><p:sldSz cx=\"12192000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"
    files["ppt/_rels/presentation.xml.rels"] = rels(*(listOf("slideMaster" to "slideMasters/slideMaster1.xml") +
      slides.indices.map { "slide" to "slides/slide${it + 1}.xml" }).toTypedArray())
    return zip(files, types)
  }
}
