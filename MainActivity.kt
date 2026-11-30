package com.example.exceleditor

import android.net.Uri
import android.os.Bundle
import android.widget.Toast
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.itemsIndexed
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material3.Button
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.derivedStateOf
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateListOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberCoroutineScope
import androidx.compose.runtime.setValue
import androidx.compose.runtime.snapshots.SnapshotStateList
import androidx.compose.runtime.toMutableStateList
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import kotlinx.coroutines.launch

private const val XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent { MaterialTheme { App() } }
    }

    private fun toast(m: String) = Toast.makeText(this, m, Toast.LENGTH_LONG).show()

    @Composable
    fun App() {
        val rows = remember { mutableStateListOf<SnapshotStateList<String>>() }
        val colFmts = remember { mutableStateListOf<String?>() }
        fun snapshot() = rows.map { it.toList() }
        fun cols() = rows.maxOfOrNull { it.size } ?: 0

        // ---- ricerca ----
        var searchOpen by remember { mutableStateOf(false) }
        var query by remember { mutableStateOf("") }
        var matchIdx by remember { mutableStateOf(0) }
        val matches by remember {
            derivedStateOf {
                val q = query.trim()
                if (q.isEmpty()) emptyList<Pair<Int, Int>>()
                else buildList<Pair<Int, Int>> {
                    rows.forEachIndexed { r, row ->
                        row.forEachIndexed { c, v ->
                            if (v.contains(q, ignoreCase = true)) add(r to c)
                        }
                    }
                }
            }
        }
        val matchSet by remember { derivedStateOf { matches.toHashSet() } }
        val listState = rememberLazyListState()
        val hScroll = rememberScrollState()
        val scope = rememberCoroutineScope()
        val density = LocalDensity.current

        fun jumpTo(i: Int) {
            if (matches.isEmpty()) return
            val idx = ((i % matches.size) + matches.size) % matches.size
            matchIdx = idx
            val (r, c) = matches[idx]
            scope.launch {
                listState.animateScrollToItem(r)
                val x = with(density) { (120 * c).dp.toPx() }.toInt()
                hScroll.animateScrollTo(x)
            }
        }
        LaunchedEffect(query) { if (query.isNotBlank()) jumpTo(0) }
        val current = if (matches.isEmpty()) null else matches[matchIdx.coerceIn(0, matches.lastIndex)]

        // ---- import / export ----
        val importer = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri: Uri? ->
            if (uri != null) {
                try {
                    val sheet = contentResolver.openInputStream(uri)!!.use { XlsxIO.read(it) }
                    rows.clear()
                    sheet.rows.forEach { rows.add(it.toMutableStateList()) }
                    colFmts.clear()
                    colFmts.addAll(sheet.colFormats)
                    toast("Importate ${sheet.rows.size} righe")
                } catch (e: Exception) {
                    toast("Errore import: ${e.message}")
                }
            }
        }
        val xlsxExporter = rememberLauncherForActivityResult(ActivityResultContracts.CreateDocument(XLSX)) { uri: Uri? ->
            if (uri != null) {
                try {
                    contentResolver.openOutputStream(uri)!!.use { XlsxIO.write(snapshot(), colFmts.toList(), it) }
                    toast("Excel salvato")
                } catch (e: Exception) {
                    toast("Errore export Excel: ${e.message}")
                }
            }
        }
        val pdfExporter = rememberLauncherForActivityResult(ActivityResultContracts.CreateDocument("application/pdf")) { uri: Uri? ->
            if (uri != null) {
                try {
                    contentResolver.openOutputStream(uri)!!.use { PdfExport.write(snapshot(), it) }
                    toast("PDF salvato")
                } catch (e: Exception) {
                    toast("Errore export PDF: ${e.message}")
                }
            }
        }

        Column(Modifier.fillMaxSize().padding(8.dp)) {
            Row(
                Modifier.horizontalScroll(rememberScrollState()).padding(top = 24.dp),
                horizontalArrangement = Arrangement.spacedBy(6.dp)
            ) {
                Button(onClick = { importer.launch(arrayOf("*/*")) }) { Text("Importa") }
                Button(onClick = {
                    val n = cols().coerceAtLeast(1)
                    rows.add(MutableList(n) { "" }.toMutableStateList())
                }) { Text("+ Riga") }
                Button(onClick = {
                    if (rows.isEmpty()) rows.add(mutableStateListOf("")) else rows.forEach { it.add("") }
                    while (colFmts.size < cols()) colFmts.add(null)
                }) { Text("+ Colonna") }
                Button(enabled = rows.isNotEmpty(), onClick = {
                    searchOpen = !searchOpen
                    if (!searchOpen) query = ""
                }) { Text("Cerca") }
                Button(enabled = rows.isNotEmpty(), onClick = { xlsxExporter.launch("dati.xlsx") }) { Text("Excel") }
                Button(enabled = rows.isNotEmpty(), onClick = { pdfExporter.launch("dati.pdf") }) { Text("PDF") }
            }

            if (searchOpen) {
                Row(Modifier.padding(top = 6.dp), verticalAlignment = Alignment.CenterVertically) {
                    OutlinedTextField(
                        value = query,
                        onValueChange = { query = it },
                        modifier = Modifier.weight(1f),
                        singleLine = true,
                        placeholder = { Text("Cerca testo") },
                        keyboardOptions = KeyboardOptions(imeAction = ImeAction.Search),
                        keyboardActions = KeyboardActions(onSearch = { jumpTo(matchIdx + 1) })
                    )
                    Text(
                        when {
                            query.isBlank() -> ""
                            matches.isEmpty() -> "0"
                            else -> "${matchIdx.coerceIn(0, matches.lastIndex) + 1}/${matches.size}"
                        },
                        Modifier.padding(horizontal = 6.dp)
                    )
                    TextButton(onClick = { jumpTo(matchIdx - 1) }) { Text("▲") }
                    TextButton(onClick = { jumpTo(matchIdx + 1) }) { Text("▼") }
                }
            }

            if (rows.isEmpty()) {
                Text("Importa un file .xlsx oppure aggiungi righe e colonne.", Modifier.padding(16.dp))
            } else {
                val n = cols()
                Box(Modifier.weight(1f).padding(top = 8.dp).horizontalScroll(hScroll)) {
                    LazyColumn(state = listState) {
                        itemsIndexed(rows) { r, row ->
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                Text("${r + 1}", Modifier.width(32.dp), fontSize = 12.sp)
                                for (c in 0 until n) {
                                    val key = r to c
                                    val hl = when {
                                        current == key -> 2
                                        key in matchSet -> 1
                                        else -> 0
                                    }
                                    Cell(row.getOrElse(c) { "" }, header = r == 0, highlight = hl) { v ->
                                        while (row.size <= c) row.add("")
                                        row[c] = v
                                    }
                                }
                                TextButton(onClick = { rows.removeAt(r) }) { Text("✕") }
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Cell(value: String, header: Boolean, highlight: Int, onChange: (String) -> Unit) {
    val bg = when {
        highlight == 2 -> Color(0xFFFFB74D)
        highlight == 1 -> Color(0xFFFFF59D)
        header -> Color(0xFFE3F2FD)
        else -> Color.White
    }
    BasicTextField(
        value = value,
        onValueChange = onChange,
        textStyle = TextStyle(
            fontSize = 14.sp,
            color = Color.Black,
            fontWeight = if (header) FontWeight.Bold else FontWeight.Normal
        ),
        modifier = Modifier
            .width(120.dp)
            .border(0.5.dp, Color.Gray)
            .background(bg)
            .padding(6.dp)
    )
}
