package com.arrangement.app

import android.app.Activity
import android.content.ContentValues
import android.graphics.Paint
import android.graphics.pdf.PdfDocument
import android.net.Uri
import android.os.Bundle
import android.provider.MediaStore
import androidx.activity.ComponentActivity
import androidx.activity.compose.setContent
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.layout.*
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.*
import androidx.compose.runtime.*
import androidx.compose.ui.Modifier
import androidx.compose.ui.unit.dp
import org.apache.poi.ss.usermodel.WorkbookFactory
import java.io.File
import java.io.FileOutputStream
import java.util.Locale

data class TeacherDay(val name: String, val post: String, val day: Int, val periods: List<String?>)
data class Assignment(val absent: String, val period: Int, val klass: String, val substitute: String)
data class Teacher(val name: String, val post: String, val days: Map<Int, List<String?>>)

class MainActivity : ComponentActivity() {
    private var teachers by mutableStateOf<List<Teacher>>(emptyList())
    private var selectedAbsentees by mutableStateOf(setOf<String>())
    private var excluded by mutableStateOf(setOf<String>())
    private var chosenDay by mutableIntStateOf(1)
    private var result by mutableStateOf<List<Assignment>>(emptyList())
    private var status by mutableStateOf("Upload your timetable Excel file to begin.")
    private var workbookUri by mutableStateOf<Uri?>(null)

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent { Screen() }
    }

    @Composable private fun Screen() {
        val picker = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri ->
            if (uri != null) {
                contentResolver.takePersistableUriPermission(uri, android.content.Intent.FLAG_GRANT_READ_URI_PERMISSION)
                workbookUri = uri
                try {
                    teachers = readTeachers(uri)
                    selectedAbsentees = emptySet()
                    excluded = emptySet()
                    result = emptyList()
                    status = "Loaded ${teachers.size} teachers. Select the day and absent teachers."
                } catch (e: Exception) { status = "Could not read workbook: ${e.message}" }
            }
        }
        MaterialTheme {
            Scaffold { pad ->
                Column(Modifier.padding(pad).padding(16.dp).fillMaxSize().verticalScroll(rememberScrollState()), verticalArrangement = Arrangement.spacedBy(10.dp)) {
                    Text("Arrangement", style = MaterialTheme.typography.headlineMedium)
                    Text("Teacher absence and substitute planner")
                    Button(onClick = { picker.launch(arrayOf("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.ms-excel")) }) { Text("1. Upload / change Excel timetable") }
                    Text(status, style = MaterialTheme.typography.bodyMedium)
                    if (teachers.isNotEmpty()) {
                        Text("2. Select weekday", style = MaterialTheme.typography.titleMedium)
                        Row(horizontalArrangement = Arrangement.spacedBy(6.dp)) {
                            (1..6).forEach { d -> FilterChip(selected = chosenDay == d, onClick = { chosenDay = d; result = emptyList() }, label = { Text(listOf("Mon","Tue","Wed","Thu","Fri","Sat")[d-1]) }) }
                        }
                        val names = teachers.map { it.name }.distinct().sorted()
                        Text("3. Select absent teachers", style = MaterialTheme.typography.titleMedium)
                        names.forEach { name ->
                            Row(Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.SpaceBetween) {
                                Text(name, Modifier.weight(1f))
                                Checkbox(checked = selectedAbsentees.contains(name), onCheckedChange = { checked -> selectedAbsentees = if (checked) selectedAbsentees + name else selectedAbsentees - name; result = emptyList() })
                            }
                        }
                        Text("4. Exclude present teachers from substitution", style = MaterialTheme.typography.titleMedium)
                        names.filterNot { selectedAbsentees.contains(it) }.forEach { name ->
                            Row(Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.SpaceBetween) {
                                Text(name, Modifier.weight(1f))
                                Checkbox(checked = excluded.contains(name), onCheckedChange = { checked -> excluded = if (checked) excluded + name else excluded - name; result = emptyList() })
                            }
                        }
                        Button(onClick = {
                            result = allocate(teachers, chosenDay, selectedAbsentees, excluded)
                            status = "Created ${result.size} substitute assignments. Check any unassigned periods below."
                        }, enabled = selectedAbsentees.isNotEmpty(), modifier = Modifier.fillMaxWidth()) { Text("5. Allocate substitute periods") }
                        if (result.isNotEmpty()) {
                            Text("6. Allocation result", style = MaterialTheme.typography.titleLarge)
                            (1..8).forEach { p ->
                                val entries = result.filter { it.period == p }
                                if (entries.isNotEmpty()) {
                                    Text("Period $p", style = MaterialTheme.typography.titleMedium)
                                    entries.forEach { Text("${it.absent}: ${it.klass} → ${it.substitute}") }
                                }
                                if (p == 4) Text("— RECESS —")
                            }
                            Row(horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                                Button(onClick = { saveCsv(result) }) { Text("Export Excel/CSV") }
                                Button(onClick = { savePdf(result) }) { Text("Export PDF") }
                            }
                        }
                    }
                }
            }
        }
    }

    private fun readTeachers(uri: Uri): List<Teacher> {
        val input = contentResolver.openInputStream(uri) ?: error("Cannot open file")
        val wb = WorkbookFactory.create(input)
        val sheet = wb.getSheet("Tr_seperate") ?: wb.getSheet("Tr_seperate ") ?: error("Sheet 'Tr_seperate' not found")
        val map = linkedMapOf<String, Pair<String, MutableMap<Int, List<String?>>>>()
        for (r in 0..sheet.lastRowNum) {
            val row = sheet.getRow(r) ?: continue
            val name = row.getCell(0)?.toString()?.trim().orEmpty()
            val day = row.getCell(2)?.numericCellValue?.toInt() ?: continue
            if (name.isBlank() || day !in 1..6) continue
            val post = row.getCell(1)?.toString()?.trim().orEmpty()
            val periods = (3..10).map { c -> row.getCell(c)?.toString()?.trim()?.takeIf { it.isNotBlank() && !it.equals("null", true) } }
            val entry = map.getOrPut(name) { post to mutableMapOf() }
            entry.second[day] = periods
        }
        wb.close()
        input.close()
        return map.map { Teacher(it.key, it.value.first, it.value.second.toMap()) }
    }

    private fun allocate(all: List<Teacher>, day: Int, absentees: Set<String>, excludedNames: Set<String>): List<Assignment> {
        val dayRows = all.associateBy { it.name }
        val absentSlots = absentees.flatMap { name ->
            val row = dayRows[name]?.days?.get(day) ?: List(8) { null }
            row.mapIndexedNotNull { idx, klass -> klass?.let { Assignment(name, idx + 1, it, "") } }
        }
        val present = all.filter { it.name !in absentees && it.name !in excludedNames }
        val occupied = present.associate { it.name to (it.days[day] ?: List(8) { null }).toMutableList() }.toMutableMap()
        val loads = present.associate { t -> t.name to (occupied[t.name]?.count { !it.isNullOrBlank() } ?: 0) }.toMutableMap()
        val assigned = mutableListOf<Assignment>()
        for (slot in absentSlots.sortedWith(compareBy<Assignment> { it.period }.thenBy { it.absent })) {
            val candidates = present.filter { t -> occupied[t.name]?.get(slot.period - 1).isNullOrBlank() }
                .filter { t -> !(t.name.equals("Anita LIB", true) || t.name.equals("Pradeep", true)) || slot.period != 1 }
                .filter { t -> !t.name.equals(slot.absent, true) }
            if (candidates.isEmpty()) continue
            val selected = candidates.minWithOrNull(compareBy<Teacher> {
                val special = listOf("Narender LA","Depender LA","Shakuntala LA","Mamta SET","Reena SET","Radha SET TGT","Radha SET PGT")
                val specialPenalty = if (it.name in special && (assigned.count { a -> a.substitute == it.name } >= 1)) 100 else 0
                val classPenalty = if (all.any { teacher -> teacher.name == it.name && teacher.days.values.flatten().any { c -> c?.equals(slot.klass, true) == true } }) 0 else 2
                specialPenalty + classPenalty
            }.thenBy { loads[it.name] ?: 0 }.thenBy { it.name })
            if (selected != null) {
                occupied[selected.name]?.set(slot.period - 1, "SUB: ${slot.klass}")
                loads[selected.name] = (loads[selected.name] ?: 0) + 1
                assigned += slot.copy(substitute = selected.name)
            }
        }
        return assigned
    }

    private fun saveCsv(items: List<Assignment>) {
        val names = items.map { it.absent }.distinct().sorted()
        val lines = mutableListOf("Absent teacher,Period 1,Period 2,Period 3,Period 4,RECESS,Period 5,Period 6,Period 7,Period 8")
        names.forEach { absent ->
            val cells = (1..8).map { p -> items.firstOrNull { it.absent == absent && it.period == p }?.let { "${it.klass} (${it.substitute})" } ?: "" }
            lines += listOf(absent) + cells.take(4) + listOf("RECESS") + cells.drop(4)
        }
        val csv = lines.joinToString("\n") { row -> row.joinToString(",") { "\"${it.replace("\"","\"\"")}\"" } }
        val values = ContentValues().apply { put(MediaStore.Downloads.DISPLAY_NAME, "Arrangement_Substitution.csv"); put(MediaStore.Downloads.MIME_TYPE, "text/csv"); put(MediaStore.Downloads.RELATIVE_PATH, "Download") }
        val uri = contentResolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values) ?: return
        contentResolver.openOutputStream(uri)?.bufferedWriter()?.use { it.write(csv) }
        status = "CSV saved in Downloads."
    }

    private fun savePdf(items: List<Assignment>) {
        val doc = PdfDocument()
        val page = doc.startPage(PdfDocument.PageInfo.Builder(595, 842, 1).create())
        val paint = Paint().apply { textSize = 12f }
        var y = 42f
        page.canvas.drawText("Arrangement - Substitute Allocation", 36f, y, paint); y += 28
        page.canvas.drawText("Absent teacher | Period | Class | Substitute teacher", 36f, y, paint); y += 22
        items.forEach {
            if (y > 800) return@forEach
            page.canvas.drawText("${it.absent} | ${it.period} | ${it.klass} | ${it.substitute}", 36f, y, paint); y += 18
        }
        doc.finishPage(page)
        val values = ContentValues().apply { put(MediaStore.Downloads.DISPLAY_NAME, "Arrangement_Substitution.pdf"); put(MediaStore.Downloads.MIME_TYPE, "application/pdf"); put(MediaStore.Downloads.RELATIVE_PATH, "Download") }
        val uri = contentResolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values)
        if (uri != null) contentResolver.openOutputStream(uri)?.use { doc.writeTo(it) }
        doc.close()
        status = "PDF saved in Downloads."
    }
}
