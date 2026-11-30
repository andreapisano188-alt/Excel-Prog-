package com.example.exceleditor

import android.graphics.Color
import android.graphics.Paint
import android.graphics.pdf.PdfDocument
import java.io.OutputStream

/** Esporta la tabella in PDF A4 orizzontale; la prima riga è l'intestazione, ripetuta su ogni pagina. */
object PdfExport {
    private const val PAGE_W = 842
    private const val PAGE_H = 595
    private const val MARGIN = 28f
    private const val ROW_H = 22f
    private const val PAD = 4f

    fun write(data: List<List<String>>, out: OutputStream) {
        require(data.isNotEmpty()) { "Nessun dato da esportare" }
        val w = data.maxOf { it.size }.coerceAtLeast(1)
        val text = Paint().apply { textSize = 9f; color = Color.BLACK; isAntiAlias = true }
        val bold = Paint(text).apply { isFakeBoldText = true }
        val line = Paint().apply { color = Color.GRAY; strokeWidth = 0.5f; style = Paint.Style.STROKE }

        val avail = PAGE_W - 2 * MARGIN
        val widths = FloatArray(w) { c ->
            val m = data.maxOf { bold.measureText(it.getOrElse(c) { "" }.replace('\n', ' ')) }
            (m + 2 * PAD).coerceIn(30f, minOf(160f, avail))
        }
        val groups = ArrayList<IntRange>()
        var start = 0
        var acc = 0f
        for (c in 0 until w) {
            if (acc + widths[c] > avail && c > start) { groups.add(start until c); start = c; acc = 0f }
            acc += widths[c]
        }
        groups.add(start until w)

        val perPage = ((PAGE_H - 2 * MARGIN) / ROW_H).toInt()
        val doc = PdfDocument()
        var pageNo = 1
        try {
            for (g in groups) {
                var r = 1
                do {
                    val page = doc.startPage(PdfDocument.PageInfo.Builder(PAGE_W, PAGE_H, pageNo++).create())
                    val cv = page.canvas
                    var y = MARGIN
                    fun drawRow(row: List<String>, p: Paint) {
                        var x = MARGIN
                        for (c in g) {
                            cv.drawRect(x, y, x + widths[c], y + ROW_H, line)
                            cv.drawText(fit(row.getOrElse(c) { "" }, widths[c] - 2 * PAD, p), x + PAD, y + ROW_H - 7f, p)
                            x += widths[c]
                        }
                        y += ROW_H
                    }
                    drawRow(data[0], bold)
                    var n = 1
                    while (n < perPage && r < data.size) { drawRow(data[r], text); r++; n++ }
                    doc.finishPage(page)
                } while (r < data.size)
            }
            doc.writeTo(out)
        } finally {
            doc.close()
        }
    }

    private fun fit(raw: String, maxW: Float, p: Paint): String {
        val t = raw.replace('\n', ' ')
        if (p.measureText(t) <= maxW) return t
        var s = t
        while (s.isNotEmpty() && p.measureText("$s…") > maxW) s = s.dropLast(1)
        return "$s…"
    }
}
