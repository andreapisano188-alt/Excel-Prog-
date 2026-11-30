package com.example.exceleditor

import android.util.Xml
import org.xmlpull.v1.XmlPullParser
import java.io.ByteArrayInputStream
import java.io.InputStream
import java.io.OutputStream
import java.text.SimpleDateFormat
import java.util.Locale
import java.util.TimeZone
import java.util.zip.ZipEntry
import java.util.zip.ZipInputStream
import java.util.zip.ZipOutputStream

/** Lettura/scrittura minimale di .xlsx (un foglio), senza librerie esterne. */
object XlsxIO {

    fun read(input: InputStream): List<List<String>> {
        val parts = HashMap<String, ByteArray>()
        ZipInputStream(input).use { z ->
            var e = z.nextEntry
            while (e != null) {
                val n = e.name
                if (n == "xl/sharedStrings.xml" || n == "xl/styles.xml" ||
                    (n.startsWith("xl/worksheets/") && n.endsWith(".xml"))
                ) {
                    parts[n] = z.readBytes()
                }
                e = z.nextEntry
            }
        }
        val shared = parts["xl/sharedStrings.xml"]?.let { parseShared(it) } ?: emptyList()
        val dateStyles = parts["xl/styles.xml"]?.let { parseDateStyles(it) } ?: emptySet()
        val sheet = parts.keys.filter { it.startsWith("xl/worksheets/") }.minOrNull()
            ?: throw IllegalArgumentException("Nessun foglio trovato: serve un file .xlsx")
        val rows = parseSheet(parts[sheet]!!, shared, dateStyles)
        while (rows.isNotEmpty() && rows.last().all { it.isEmpty() }) rows.removeAt(rows.size - 1)
        val w = rows.maxOfOrNull { it.size } ?: 0
        return rows.map { r -> List(w) { c -> r.getOrElse(c) { "" } } }
    }

    private fun parser(b: ByteArray): XmlPullParser {
        val p = Xml.newPullParser()
        p.setInput(ByteArrayInputStream(b), null)
        return p
    }

    private fun parseShared(b: ByteArray): List<String> {
        val p = parser(b)
        val out = ArrayList<String>()
        var sb: StringBuilder? = null
        var inT = false
        var inPh = false
        var ev = p.eventType
        while (ev != XmlPullParser.END_DOCUMENT) {
            when (ev) {
                XmlPullParser.START_TAG -> when (p.name) {
                    "si" -> sb = StringBuilder()
                    "rPh" -> inPh = true
                    "t" -> inT = true
                }
                XmlPullParser.TEXT -> if (inT && !inPh) sb?.append(p.text)
                XmlPullParser.END_TAG -> when (p.name) {
                    "t" -> inT = false
                    "rPh" -> inPh = false
                    "si" -> { out.add(sb?.toString() ?: ""); sb = null }
                }
            }
            ev = p.next()
        }
        return out
    }

    /** Restituisce gli indici di stile (attributo s delle celle) che rappresentano date/ore. */
    private fun parseDateStyles(b: ByteArray): Set<Int> {
        val p = parser(b)
        val custom = HashMap<Int, String>()
        val xfs = ArrayList<Int>()
        var inCellXfs = false
        var ev = p.eventType
        while (ev != XmlPullParser.END_DOCUMENT) {
            when (ev) {
                XmlPullParser.START_TAG -> when (p.name) {
                    "numFmt" -> {
                        val id = p.getAttributeValue(null, "numFmtId")?.toIntOrNull()
                        val code = p.getAttributeValue(null, "formatCode")
                        if (id != null && code != null) custom[id] = code
                    }
                    "cellXfs" -> inCellXfs = true
                    "xf" -> if (inCellXfs) xfs.add(p.getAttributeValue(null, "numFmtId")?.toIntOrNull() ?: 0)
                }
                XmlPullParser.END_TAG -> if (p.name == "cellXfs") inCellXfs = false
            }
            ev = p.next()
        }
        val out = HashSet<Int>()
        xfs.forEachIndexed { i, id -> if (isDateFormat(id, custom[id])) out.add(i) }
        return out
    }

    private val DATE_LETTERS = Regex("[dmyhsDMYHS]")

    private fun isDateFormat(id: Int, code: String?): Boolean {
        if (code == null) {
            return id in 14..22 || id in 27..36 || id in 45..47 || id in 50..58
        }
        val c = code
            .replace(Regex("\"[^\"]*\""), "")
            .replace(Regex("\\[[^\\]]*\\]"), "")
            .replace(Regex("\\\\."), "")
        return DATE_LETTERS.containsMatchIn(c)
    }

    private fun serialToDate(v: Double): String {
        val totalSec = Math.round(v * 86400.0)
        val days = Math.floorDiv(totalSec, 86400L)
        val ms = (totalSec - 25569L * 86400L) * 1000L
        val pattern = when {
            days == 0L -> "HH:mm"
            totalSec % 86400L == 0L -> "dd/MM/yyyy"
            else -> "dd/MM/yyyy HH:mm"
        }
        val f = SimpleDateFormat(pattern, Locale.ITALY)
        f.timeZone = TimeZone.getTimeZone("UTC")
        return f.format(java.util.Date(ms))
    }

    private fun parseSheet(
        b: ByteArray,
        shared: List<String>,
        dateStyles: Set<Int>
    ): MutableList<MutableList<String>> {
        val p = parser(b)
        val rows = ArrayList<MutableList<String>>()
        var row: MutableList<String>? = null
        var col = 0
        var type = ""
        var style = -1
        val text = StringBuilder()
        var inText = false
        var ev = p.eventType
        while (ev != XmlPullParser.END_DOCUMENT) {
            when (ev) {
                XmlPullParser.START_TAG -> when (p.name) {
                    "row" -> {
                        val r = p.getAttributeValue(null, "r")?.toIntOrNull()
                        if (r != null) while (rows.size < r - 1) rows.add(mutableListOf())
                        row = mutableListOf()
                        rows.add(row)
                    }
                    "c" -> {
                        val ref = p.getAttributeValue(null, "r")
                        col = if (ref.isNullOrEmpty()) (row?.size ?: 0) else colIndex(ref)
                        type = p.getAttributeValue(null, "t") ?: ""
                        style = p.getAttributeValue(null, "s")?.toIntOrNull() ?: -1
                        text.setLength(0)
                    }
                    "v", "t" -> inText = true
                }
                XmlPullParser.TEXT -> if (inText) text.append(p.text)
                XmlPullParser.END_TAG -> when (p.name) {
                    "v", "t" -> inText = false
                    "c" -> {
                        val s = when (type) {
                            "s" -> shared.getOrElse(text.toString().trim().toIntOrNull() ?: -1) { "" }
                            "b" -> if (text.toString().trim() == "1") "TRUE" else "FALSE"
                            "", "n" -> {
                                val raw = text.toString().trim()
                                if (style in dateStyles) (raw.toDoubleOrNull()?.let { serialToDate(it) } ?: raw) else raw
                            }
                            else -> text.toString()
                        }
                        row?.let { rw ->
                            while (rw.size < col) rw.add("")
                            if (rw.size == col) rw.add(s) else rw[col] = s
                        }
                    }
                }
            }
            ev = p.next()
        }
        return rows
    }

    private fun colIndex(ref: String): Int {
        var n = 0
        for (ch in ref) if (ch.isLetter()) n = n * 26 + (ch.uppercaseChar() - 'A' + 1)
        return n - 1
    }

    private fun colName(c: Int): String {
        var n = c + 1
        var s = ""
        while (n > 0) { n--; s = ('A' + n % 26) + s; n /= 26 }
        return s
    }

    private val NUM = Regex("^-?(0|[1-9][0-9]*)(\\.[0-9]+)?$")

    private fun esc(v: String): String {
        val sb = StringBuilder()
        for (ch in v) {
            when {
                ch == '&' -> sb.append("&amp;")
                ch == '<' -> sb.append("&lt;")
                ch == '>' -> sb.append("&gt;")
                ch.code >= 32 || ch == '\n' || ch == '\t' -> sb.append(ch)
            }
        }
        return sb.toString()
    }

    fun write(data: List<List<String>>, out: OutputStream) {
        val w = data.maxOfOrNull { it.size } ?: 0
        ZipOutputStream(out).use { z ->
            fun put(name: String, content: String) {
                z.putNextEntry(ZipEntry(name))
                z.write(content.toByteArray(Charsets.UTF_8))
                z.closeEntry()
            }
            val head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            put("[Content_Types].xml", head +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "</Types>")
            put("_rels/.rels", head +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>")
            put("xl/workbook.xml", head +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets><sheet name=\"Foglio1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>")
            put("xl/_rels/workbook.xml.rels", head +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "</Relationships>")

            val sb = StringBuilder(head)
            sb.append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>")
            data.forEachIndexed { r, row ->
                sb.append("<row r=\"${r + 1}\">")
                for (c in 0 until w) {
                    val v = row.getOrElse(c) { "" }
                    if (v.isEmpty()) continue
                    val ref = colName(c) + (r + 1)
                    if (v.length <= 15 && NUM.matches(v)) {
                        sb.append("<c r=\"$ref\"><v>$v</v></c>")
                    } else {
                        sb.append("<c r=\"$ref\" t=\"inlineStr\"><is><t xml:space=\"preserve\">${esc(v)}</t></is></c>")
                    }
                }
                sb.append("</row>")
            }
            sb.append("</sheetData></worksheet>")
            put("xl/worksheets/sheet1.xml", sb.toString())
        }
    }
}
