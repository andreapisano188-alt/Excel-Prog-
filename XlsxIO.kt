package com.example.exceleditor

import android.util.Xml
import org.xmlpull.v1.XmlPullParser
import java.io.ByteArrayInputStream
import java.io.InputStream
import java.io.OutputStream
import java.math.BigDecimal
import java.math.MathContext
import java.math.RoundingMode
import java.text.SimpleDateFormat
import java.util.GregorianCalendar
import java.util.Locale
import java.util.TimeZone
import java.util.zip.ZipEntry
import java.util.zip.ZipInputStream
import java.util.zip.ZipOutputStream

/** Dati del foglio + formato Excel (formatCode) di ogni colonna, se presente. */
class Sheet(val rows: List<List<String>>, val colFormats: List<String?>)

/** Lettura/scrittura minimale di .xlsx (un foglio), senza librerie esterne. */
object XlsxIO {

    private class NumFmt(
        val decimals: Int,
        val thousands: Boolean,
        val symbol: String,
        val symbolBefore: Boolean,
        val percent: Boolean
    )

    // ------------------------------------------------------------------ LETTURA

    fun read(input: InputStream): Sheet {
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
        val styleCodes = parts["xl/styles.xml"]?.let { parseStyles(it) } ?: emptyMap()
        val sheet = parts.keys.filter { it.startsWith("xl/worksheets/") }.minOrNull()
            ?: throw IllegalArgumentException("Nessun foglio trovato: serve un file .xlsx")
        val colFmt = HashMap<Int, String>()
        val rows = parseSheet(parts[sheet]!!, shared, styleCodes, colFmt)
        while (rows.isNotEmpty() && rows.last().all { it.isEmpty() }) rows.removeAt(rows.size - 1)
        val w = rows.maxOfOrNull { it.size } ?: 0
        return Sheet(
            rows.map { r -> List(w) { c -> r.getOrElse(c) { "" } } },
            List(w) { colFmt[it] }
        )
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

    /** indice di stile (attributo s delle celle) -> formatCode, solo per formati non "Generale". */
    private fun parseStyles(b: ByteArray): Map<Int, String> {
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
        val out = HashMap<Int, String>()
        xfs.forEachIndexed { i, id ->
            val code = custom[id] ?: builtinCode(id)
            if (code != null) out[i] = code
        }
        return out
    }

    private fun builtinCode(id: Int): String? = when (id) {
        1 -> "0"
        2 -> "0.00"
        3, 37, 38, 41 -> "#,##0"
        4, 39, 40, 43 -> "#,##0.00"
        9 -> "0%"
        10 -> "0.00%"
        5, 6, 42 -> "#,##0 \"€\""
        7, 8, 44 -> "#,##0.00 \"€\""
        14, 15, 16, 17, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
        50, 51, 52, 53, 54, 55, 56, 57, 58 -> "dd/mm/yyyy"
        22 -> "dd/mm/yyyy hh:mm"
        18, 19, 20, 21, 45, 46, 47 -> "hh:mm"
        else -> null
    }

    private val DATE_LETTERS = Regex("[dmyhsDMYHS]")
    private val dateCache = HashMap<String, Boolean>()
    private val fmtCache = HashMap<String, NumFmt>()

    private fun isDateCode(code: String): Boolean = dateCache.getOrPut(code) {
        val c = code
            .replace(Regex("\"[^\"]*\""), "")
            .replace(Regex("\\[[^\\]]*\\]"), "")
            .replace(Regex("\\\\."), "")
        DATE_LETTERS.containsMatchIn(c)
    }

    private fun parseNumFmt(code: String): NumFmt = fmtCache.getOrPut(code) {
        val q = code.substringBefore(';')
        val masked = StringBuilder(q)
        var symbol = ""
        var symIdx = -1
        Regex("\\[\\$([^\\]\\-]*)[^\\]]*\\]").find(q)?.let {
            symbol = it.groupValues[1]
            symIdx = it.range.first
        }
        Regex("\\[[^\\]]*\\]|\"[^\"]*\"").findAll(q).forEach { m ->
            if (symbol.isEmpty() && q[m.range.first] == '"') {
                symbol = m.value.trim('"')
                symIdx = m.range.first
            }
            for (i in m.range) masked.setCharAt(i, 'x')
        }
        if (symbol.isEmpty()) {
            val i = q.indexOfFirst { it in "€\$£¥" }
            if (i >= 0) { symbol = q[i].toString(); symIdx = i }
        }
        symbol = symbol.trim()
        val m = masked.toString()
        val digitIdx = m.indexOfFirst { it == '0' || it == '#' || it == '?' }
        val before = symbol.isNotEmpty() && symIdx >= 0 && (digitIdx < 0 || symIdx < digitIdx)
        var dec = 0
        val dot = m.indexOf('.')
        if (dot >= 0) {
            var i = dot + 1
            while (i < m.length && (m[i] == '0' || m[i] == '#' || m[i] == '?')) { dec++; i++ }
        }
        NumFmt(dec, m.contains(','), symbol, before, m.contains('%'))
    }

    private fun formatNumber(v: Double, f: NumFmt): String {
        val x = if (f.percent) v * 100 else v
        val bd = BigDecimal.valueOf(Math.abs(x)).setScale(f.decimals, RoundingMode.HALF_UP)
        val plain = bd.toPlainString()
        val intPart = plain.substringBefore('.')
        val frac = if (plain.contains('.')) plain.substringAfter('.') else ""
        val ip = if (f.thousands) intPart.reversed().chunked(3).joinToString(".").reversed() else intPart
        var s = if (frac.isNotEmpty()) "$ip,$frac" else ip
        if (f.percent) s += "%"
        if (f.symbol.isNotEmpty()) s = if (f.symbolBefore) "${f.symbol} $s" else "$s ${f.symbol}"
        return if (x < 0 && bd.signum() != 0) "-$s" else s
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

    private fun formatCell(d: Double, code: String, raw: String): String = try {
        if (isDateCode(code)) serialToDate(d) else formatNumber(d, parseNumFmt(code))
    } catch (e: Exception) {
        raw
    }

    /** Toglie i rumori di virgola mobile (es. 0.30000000000000004) dai numeri "Generale". */
    private fun cleanNumber(raw: String): String {
        if (raw.length < 14 || !raw.contains('.')) return raw
        return try {
            BigDecimal(raw).round(MathContext(12)).stripTrailingZeros().toPlainString()
        } catch (e: Exception) {
            raw
        }
    }

    private fun parseSheet(
        b: ByteArray,
        shared: List<String>,
        styleCodes: Map<Int, String>,
        colFmt: MutableMap<Int, String>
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
                                val code = styleCodes[style]
                                val d = raw.toDoubleOrNull()
                                if (code != null && d != null) {
                                    if (!colFmt.containsKey(col)) colFmt[col] = code
                                    formatCell(d, code, raw)
                                } else {
                                    cleanNumber(raw)
                                }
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

    // ------------------------------------------------------------------ SCRITTURA

    private fun colName(c: Int): String {
        var n = c + 1
        var s = ""
        while (n > 0) { n--; s = ('A' + n % 26) + s; n /= 26 }
        return s
    }

    private val NUM = Regex("^-?(0|[1-9][0-9]*)(\\.[0-9]+)?$")
    private val NUM_STR = Regex("^\\(?-?\\s*[€\$£¥]?\\s*[0-9][0-9.,]*\\s*(%|[€\$£¥])?\\s*\\)?$")
    private val THOUSANDS = Regex("^\\d{1,3}(\\.\\d{3})+$")
    private val DATE_RE = Regex("^(\\d{1,2})/(\\d{1,2})/(\\d{4})(?:\\s+(\\d{1,2}):(\\d{2}))?$")
    private val TIME_RE = Regex("^(\\d{1,2}):(\\d{2})$")

    /** "1.234,50 €" / "1234.5" / "12%" -> numero; null se il testo non è un numero. */
    private fun parseNumber(s: String, percentCol: Boolean): Double? {
        val t0 = s.trim()
        if (t0.isEmpty() || !NUM_STR.matches(t0)) return null
        val neg = t0.contains('-') || t0.startsWith("(")
        val pct = t0.contains('%')
        var t = t0.filter { it.isDigit() || it == ',' || it == '.' }
        val lastComma = t.lastIndexOf(',')
        val lastDot = t.lastIndexOf('.')
        t = when {
            lastComma >= 0 && lastDot >= 0 ->
                if (lastComma > lastDot) t.replace(".", "").replace(',', '.') else t.replace(",", "")
            lastComma >= 0 ->
                if (t.count { it == ',' } > 1) t.replace(",", "") else t.replace(',', '.')
            THOUSANDS.matches(t) -> t.replace(".", "")
            else -> t
        }
        var d = t.toDoubleOrNull() ?: return null
        if (pct || percentCol) d /= 100
        return if (neg) -d else d
    }

    /** "15/03/2024", "15/03/2024 14:30" o "14:30" -> numero seriale di Excel. */
    private fun parseDate(s: String): Double? {
        val t = s.trim()
        val m = DATE_RE.find(t)
        if (m != null) {
            return try {
                val cal = GregorianCalendar(TimeZone.getTimeZone("UTC"))
                cal.isLenient = false
                cal.clear()
                cal.set(m.groupValues[3].toInt(), m.groupValues[2].toInt() - 1, m.groupValues[1].toInt())
                val days = cal.timeInMillis / 86400000L + 25569L
                val h = m.groupValues[4].ifEmpty { "0" }.toInt()
                val mi = m.groupValues[5].ifEmpty { "0" }.toInt()
                days + (h * 60 + mi) / 1440.0
            } catch (e: Exception) {
                null
            }
        }
        val tm = TIME_RE.find(t)
        if (tm != null) {
            return (tm.groupValues[1].toInt() * 60 + tm.groupValues[2].toInt()) / 1440.0
        }
        return null
    }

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

    private fun attr(v: String): String = esc(v).replace("\"", "&quot;")

    fun write(data: List<List<String>>, colFormats: List<String?>, out: OutputStream) {
        val w = data.maxOfOrNull { it.size } ?: 0
        val codes = colFormats.filterNotNull().distinct()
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
                "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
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
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "</Relationships>")

            // stili: 0 = predefinito, 1..n = un formato per ogni formatCode usato dalle colonne
            val st = StringBuilder(head)
            st.append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
            if (codes.isNotEmpty()) {
                st.append("<numFmts count=\"${codes.size}\">")
                codes.forEachIndexed { i, c -> st.append("<numFmt numFmtId=\"${164 + i}\" formatCode=\"${attr(c)}\"/>") }
                st.append("</numFmts>")
            }
            st.append("<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>")
            st.append("<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>")
            st.append("<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>")
            st.append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>")
            st.append("<cellXfs count=\"${codes.size + 1}\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>")
            codes.forEachIndexed { i, _ ->
                st.append("<xf numFmtId=\"${164 + i}\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>")
            }
            st.append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>")
            put("xl/styles.xml", st.toString())

            val sb = StringBuilder(head)
            sb.append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>")
            data.forEachIndexed { r, row ->
                sb.append("<row r=\"${r + 1}\">")
                for (c in 0 until w) {
                    val v = row.getOrElse(c) { "" }
                    if (v.isEmpty()) continue
                    val ref = colName(c) + (r + 1)
                    val code = colFormats.getOrNull(c)
                    var num: String? = null
                    if (code != null) {
                        val d = if (isDateCode(code)) parseDate(v)
                        else parseNumber(v, parseNumFmt(code).percent)
                        if (d != null) num = BigDecimal.valueOf(d).toPlainString()
                    }
                    if (num != null) {
                        val s = codes.indexOf(code) + 1
                        sb.append("<c r=\"$ref\" s=\"$s\"><v>$num</v></c>")
                    } else if (v.length <= 15 && NUM.matches(v)) {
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
