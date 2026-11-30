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
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.material3.Button
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.mutableStateListOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.snapshots.SnapshotStateList
import androidx.compose.runtime.snapshots.toMutableStateList
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp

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
        fun snapshot() = rows.map { it.toList() }
        fun cols() = rows.maxOfOrNull { it.size } ?: 0

        val importer = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri: Uri? ->
            if (uri != null) {
                try {
                    val data = contentResolver.openInputStream(uri)!!.use { XlsxIO.read(it) }
                    rows.clear()
                    data.forEach { rows.add(it.toMutableStateList()) }
                    toast("Importate ${data.size} righe")
                } catch (e: Exception) {
                    toast("Errore import: ${e.message}")
                }
            }
        }
        val xlsxExporter = rememberLauncherForActivityResult(ActivityResultContracts.CreateDocument(XLSX)) { uri: Uri? ->
            if (uri != null) {
                try {
                    contentResolver.openOutputStream(uri)!!.use { XlsxIO.write(snapshot(), it) }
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
                }) { Text("+ Colonna") }
                Button(enabled = rows.isNotEmpty(), onClick = { xlsxExporter.launch("dati.xlsx") }) { Text("Excel") }
                Button(enabled = rows.isNotEmpty(), onClick = { pdfExporter.launch("dati.pdf") }) { Text("PDF") }
            }

            if (rows.isEmpty()) {
                Text("Importa un file .xlsx oppure aggiungi righe e colonne.", Modifier.padding(16.dp))
            } else {
                val n = cols()
                Box(Modifier.weight(1f).padding(top = 8.dp).horizontalScroll(rememberScrollState())) {
                    LazyColumn {
                        itemsIndexed(rows) { r, row ->
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                Text("${r + 1}", Modifier.width(32.dp), fontSize = 12.sp)
                                for (c in 0 until n) {
                                    Cell(row.getOrElse(c) { "" }, header = r == 0) { v ->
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
private fun Cell(value: String, header: Boolean, onChange: (String) -> Unit) {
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
            .background(if (header) Color(0xFFE3F2FD) else Color.White)
            .padding(6.dp)
    )
}
