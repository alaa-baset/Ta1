package com.example.customerstatements

import android.content.Context
import android.graphics.Canvas
import android.graphics.Color
import android.graphics.Paint
import android.graphics.pdf.PdfDocument
import com.tom_roush.pdfbox.pdmodel.PDDocument
import com.tom_roush.pdfbox.text.PDFTextStripper
import com.tom_roush.pdfbox.text.TextPosition
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.io.File
import java.io.FileOutputStream
import java.text.Normalizer
import java.time.LocalDate
import java.time.format.DateTimeFormatter
import java.time.temporal.ChronoUnit
import java.util.Locale

data class LedgerEntry(
    val date: String,
    val docType: String,
    val docNumber: String,
    val description: String,
    val refNumber: String,
    val debit: Double,
    val credit: Double,
    val balance: Double
)

data class CustomerStatement(
    val accountNumber: String,
    val customerName: String,
    val currency: String = "دولار أمريكي",
    val openingBalance: Double = 0.0,
    val closingBalance: Double = 0.0,
    val entries: MutableList<LedgerEntry> = mutableListOf()
)

data class CustomerSummaryRow(
    val accountNumber: String,
    val customerName: String,
    val closingBalance: Double,
    val lastInvoiceDate: String,
    val lastInvoiceAmount: Double?,
    val lastPaymentDate: String,
    val lastPaymentAmount: Double?,
    val daysSinceLastPayment: Long?
)

data class ComparisonResult(
    val newCustomers: List<CustomerStatement>,
    val changedCustomers: List<Pair<CustomerStatement, Double>>,
    val missingOrZeroCustomers: List<CustomerStatement>
)

object ArabicNormalizer {
    private val arabicDigits = mapOf(
        '٠' to '0', '١' to '1', '٢' to '2', '٣' to '3', '٤' to '4',
        '٥' to '5', '٦' to '6', '٧' to '7', '٨' to '8', '٩' to '9'
    )

    fun normalizeDigits(input: String): String =
        input.map { arabicDigits[it] ?: it }.joinToString("")

    fun normalizeArabic(raw: String): String {
        val compat = Normalizer.normalize(normalizeDigits(raw), Normalizer.Form.NFKC)
        return compat.replace(Regex("\\s+"), " ").trim()
    }

    fun parseAmount(raw: String): Double? {
        val cleaned = normalizeDigits(raw)
            .replace("$", "")
            .replace(",", "")
            .replace("٬", "")
            .trim()
        if (cleaned.isEmpty() || cleaned == "-") return null
        return cleaned.toDoubleOrNull()
    }
}

class StatementParser {

    private data class PositionedToken(
        val x: Float,
        val y: Float,
        val text: String
    )

    fun parsePdf(file: File): Pair<String, List<CustomerStatement>> {
        val accountsById = LinkedHashMap<String, CustomerStatement>()
        var reportDateStr = ""

        PDDocument.load(file).use { doc ->
            val pageCount = doc.numberOfPages
            for (pageIndex in 1..pageCount) {
                val tokens = extractPositionedTokens(doc, pageIndex)
                if (tokens.isEmpty()) continue

                if (reportDateStr.isEmpty()) {
                    reportDateStr = extractReportDate(tokens)
                }

                val rows = groupIntoRows(tokens, yTolerance = 4.5f)
                val accountId = extractAccountId(rows) ?: continue
                val customerName = extractCustomerName(rows)

                val account = accountsById.getOrPut(accountId) {
                    CustomerStatement(
                        accountNumber = accountId,
                        customerName = customerName.ifBlank { "حساب $accountId" }
                    )
                }

                val txRows = rows.filter { it.first().y in 125f..682f }
                var lastEntry: LedgerEntry? = null

                for (row in txRows) {
                    val dateCol = collectInXRange(row, 530f, 585f)
                    val typeCol = collectInXRange(row, 458f, 535f)
                    val docNoCol = collectInXRange(row, 412f, 458f)
                    val descCol = collectInXRange(row, 275f, 412f)
                    val refCol = collectInXRange(row, 220f, 275f)
                    val debitCol = collectInXRange(row, 165f, 224f)
                    val creditCol = collectInXRange(row, 95f, 165f)
                    val balCol = collectInXRange(row, 38f, 95f)

                    val dateMatch = Regex("\\b\\d{2}/\\d{2}/\\d{4}\\b").find(dateCol)?.value
                    val debitVal = ArabicNormalizer.parseAmount(debitCol) ?: 0.0
                    val creditVal = ArabicNormalizer.parseAmount(creditCol) ?: 0.0
                    val balVal = ArabicNormalizer.parseAmount(balCol)

                    if (dateMatch != null && (typeCol.isNotBlank() || debitVal > 0.0 || creditVal > 0.0)) {
                        val entry = LedgerEntry(
                            date = dateMatch,
                            docType = typeCol,
                            docNumber = docNoCol,
                            description = descCol,
                            refNumber = refCol,
                            debit = debitVal,
                            credit = creditVal,
                            balance = balVal ?: 0.0
                        )
                        account.entries.add(entry)
                        lastEntry = entry
                    } else if (descCol.isNotBlank() && lastEntry != null && dateMatch == null) {
                        val idx = account.entries.lastIndex
                        val updated = lastEntry.copy(
                            description = "${lastEntry.description}$descCol".trim()
                        )
                        account.entries[idx] = updated
                        lastEntry = updated
                    }
                }
            }
        }

        val result = accountsById.values.map { acc ->
            val firstEntry = acc.entries.firstOrNull()
            val lastEntry = acc.entries.lastOrNull()
            val inferredOpening = if (firstEntry != null) {
                round2(firstEntry.balance - firstEntry.debit + firstEntry.credit)
            } else 0.0
            val inferredClosing = lastEntry?.balance ?: inferredOpening
            acc.copy(
                openingBalance = inferredOpening,
                closingBalance = round2(inferredClosing)
            )
        }

        return Pair(
            reportDateStr.ifBlank { LocalDate.now().format(DateTimeFormatter.ofPattern("dd/MM/yyyy")) },
            result
        )
    }

    private fun extractPositionedTokens(doc: PDDocument, pageNumber: Int): List<PositionedToken> {
        val list = mutableListOf<PositionedToken>()
        val stripper = object : PDFTextStripper() {
            init {
                startPage = pageNumber
                endPage = pageNumber
                sortByPosition = true
            }

            override fun processTextPosition(text: TextPosition) {
                val unicode = text.unicode
                if (!unicode.isNullOrBlank()) {
                    list.add(
                        PositionedToken(
                            x = text.xDirAdj,
                            y = text.yDirAdj,
                            text = ArabicNormalizer.normalizeDigits(unicode)
                        )
                    )
                }
                super.processTextPosition(text)
            }
        }
        stripper.getText(doc)
        return list
    }

    private fun groupIntoRows(tokens: List<PositionedToken>, yTolerance: Float): List<List<PositionedToken>> {
        val sorted = tokens.sortedWith(compareBy<PositionedToken> { it.y }.thenByDescending { it.x })
        val rows = mutableListOf<MutableList<PositionedToken>>()
        for (token in sorted) {
            val targetRow = rows.lastOrNull { row ->
                val avgY = row.map { it.y }.average().toFloat()
                kotlin.math.abs(token.y - avgY) <= yTolerance
            }
            if (targetRow != null) {
                targetRow.add(token)
            } else {
                rows.add(mutableListOf(token))
            }
        }
        return rows.map { row -> row.sortedByDescending { it.x } }
    }

    private fun collectInXRange(row: List<PositionedToken>, minX: Float, maxX: Float): String {
        val raw = row.filter { it.x in minX..maxX }.joinToString("") { it.text }
        return ArabicNormalizer.normalizeArabic(raw)
    }

    private fun extractReportDate(tokens: List<PositionedToken>): String {
        val full = ArabicNormalizer.normalizeDigits(tokens.joinToString(" ") { it.text })
        return Regex("\\b\\d{2}/\\d{2}/\\d{4}\\b").findAll(full)
            .map { it.value }
            .lastOrNull() ?: ""
    }

    private fun extractAccountId(rows: List<List<PositionedToken>>): String? {
        for (row in rows) {
            if (row.firstOrNull()?.y in 110f..140f) {
                val nums = row.filter { it.x in 125f..455f }.joinToString("") { it.text }
                val match = Regex("\\b(2\\d{4})\\b").find(ArabicNormalizer.normalizeDigits(nums))
                if (match != null) return match.groupValues[1]
            }
        }
        return null
    }

    private fun extractCustomerName(rows: List<List<PositionedToken>>): String {
        for (row in rows) {
            if (row.firstOrNull()?.y in 110f..140f) {
                val namePart = collectInXRange(row, 240f, 415f)
                if (namePart.isNotBlank()) return namePart
            }
        }
        return ""
    }

    private fun round2(value: Double): Double = kotlin.math.round(value * 100.0) / 100.0
}

object TransactionClassifier {

    private val dateFormatter = DateTimeFormatter.ofPattern("dd/MM/yyyy")

    fun buildSummaryRows(
        statements: List<CustomerStatement>,
        reportDateStr: String
    ): List<CustomerSummaryRow> {
        val refDate = parseDateSafe(reportDateStr) ?: LocalDate.now()

        return statements.map { acc ->
            val ordered = acc.entries.sortedBy { parseDateSafe(it.date) ?: LocalDate.MIN }

            val lastInvoice = ordered.lastOrNull { entry ->
                val t = entry.docType
                (t.contains("فاتورة") && t.contains("مبيعات") && !t.contains("مردود")) ||
                    (entry.debit > 0.0 && !t.contains("مردود"))
            }

            val lastPayment = ordered.lastOrNull { entry ->
                val combined = "${entry.docType}${entry.description}"
                val isDiscountOrReturn = combined.contains("خصم") ||
                    combined.contains("مجانية") ||
                    combined.contains("مردود")
                entry.credit > 0.0 && !isDiscountOrReturn && (
                    combined.contains("قبض") ||
                        combined.contains("تحصيل") ||
                        combined.contains("دفعة") ||
                        combined.contains("دفعه") ||
                        combined.contains("سداد") ||
                        entry.docType.contains("سند")
                )
            }

            val daysInactive = lastPayment?.let { pay ->
                parseDateSafe(pay.date)?.let { pDate ->
                    ChronoUnit.DAYS.between(pDate, refDate).coerceAtLeast(0)
                }
            }

            CustomerSummaryRow(
                accountNumber = acc.accountNumber,
                customerName = acc.customerName,
                closingBalance = acc.closingBalance,
                lastInvoiceDate = lastInvoice?.date ?: "-",
                lastInvoiceAmount = lastInvoice?.debit,
                lastPaymentDate = lastPayment?.date ?: "-",
                lastPaymentAmount = lastPayment?.credit,
                daysSinceLastPayment = daysInactive
            )
        }
    }

    private fun parseDateSafe(dateStr: String): LocalDate? = try {
        LocalDate.parse(dateStr.trim(), dateFormatter)
    } catch (_: Exception) {
        null
    }
}

object VersionComparator {
    fun compare(current: List<CustomerStatement>, previous: List<CustomerStatement>): ComparisonResult {
        val prevMap = previous.associateBy { it.accountNumber }
        val currMap = current.associateBy { it.accountNumber }

        val newCustomers = current.filter { it.accountNumber !in prevMap }
        val changedCustomers = mutableListOf<Pair<CustomerStatement, Double>>()

        for (curr in current) {
            val prev = prevMap[curr.accountNumber] ?: continue
            val diff = kotlin.math.round((curr.closingBalance - prev.closingBalance) * 100.0) / 100.0
            if (kotlin.math.abs(diff) >= 0.01) {
                changedCustomers.add(Pair(curr, diff))
            }
        }

        val missingOrZero = previous.filter { prev ->
            val curr = currMap[prev.accountNumber]
            curr == null || kotlin.math.abs(curr.closingBalance) < 0.01
        }

        return ComparisonResult(
            newCustomers = newCustomers,
            changedCustomers = changedCustomers,
            missingOrZeroCustomers = missingOrZero
        )
    }
}

object ExportManager {

    fun exportExcel(
        context: Context,
        statements: List<CustomerStatement>,
        summaryRows: List<CustomerSummaryRow>
    ): File {
        val outDir = File(context.getExternalFilesDir(null), "exports").apply { mkdirs() }
        val file = File(outDir, "statements_report_${System.currentTimeMillis()}.xlsx")

        XSSFWorkbook().use { workbook ->
            val summarySheet = workbook.createSheet("الملخص")
            val headerRow = summarySheet.createRow(0)
            val headers = listOf(
                "رقم الحساب",
                "اسم العميل",
                "الرصيد الختامي ($)",
                "تاريخ آخر فاتورة",
                "مبلغ آخر فاتورة ($)",
                "تاريخ آخر دفعة",
                "مبلغ آخر دفعة ($)",
                "أيام منذ آخر دفعة"
            )
            headers.forEachIndexed { i, title -> headerRow.createCell(i).setCellValue(title) }

            summaryRows.forEachIndexed { index, row ->
                val r = summarySheet.createRow(index + 1)
                r.createCell(0).setCellValue(row.accountNumber)
                r.createCell(1).setCellValue(row.customerName)
                r.createCell(2).setCellValue(row.closingBalance)
                r.createCell(3).setCellValue(row.lastInvoiceDate)
                r.createCell(4).setCellValue(row.lastInvoiceAmount ?: 0.0)
                r.createCell(5).setCellValue(row.lastPaymentDate)
                r.createCell(6).setCellValue(row.lastPaymentAmount ?: 0.0)
                r.createCell(7).setCellValue((row.daysSinceLastPayment ?: -1L).toDouble())
            }

            val detailSheet = workbook.createSheet("الحركات التفصيلية")
            val dHeader = detailSheet.createRow(0)
            listOf(
                "رقم الحساب", "اسم العميل", "التاريخ", "نوع المستند",
                "رقم المستند", "البيان", "مدين", "دائن", "الرصيد"
            ).forEachIndexed { i, title -> dHeader.createCell(i).setCellValue(title) }

            var rowIdx = 1
            for (acc in statements) {
                for (e in acc.entries) {
                    val r = detailSheet.createRow(rowIdx++)
                    r.createCell(0).setCellValue(acc.accountNumber)
                    r.createCell(1).setCellValue(acc.customerName)
                    r.createCell(2).setCellValue(e.date)
                    r.createCell(3).setCellValue(e.docType)
                    r.createCell(4).setCellValue(e.docNumber)
                    r.createCell(5).setCellValue(e.description)
                    r.createCell(6).setCellValue(e.debit)
                    r.createCell(7).setCellValue(e.credit)
                    r.createCell(8).setCellValue(e.balance)
                }
            }

            FileOutputStream(file).use { fos -> workbook.write(fos) }
        }
        return file
    }

    fun exportCustomerDetailPdf(context: Context, statement: CustomerStatement): File {
        val outDir = File(context.getExternalFilesDir(null), "exports").apply { mkdirs() }
        val file = File(outDir, "statement_${statement.accountNumber}_${System.currentTimeMillis()}.pdf")

        val pdfDocument = PdfDocument()
        val pageInfo = PdfDocument.PageInfo.Builder(595, 842, 1).create()
        val page = pdfDocument.startPage(pageInfo)
        val canvas: Canvas = page.canvas

        val titlePaint = Paint().apply {
            color = Color.parseColor("#173B3A")
            textSize = 16f
            isFakeBoldText = true
            textAlign = Paint.Align.RIGHT
        }
        val bodyPaint = Paint().apply {
            color = Color.parseColor("#263A39")
            textSize = 11f
            textAlign = Paint.Align.RIGHT
        }

        var y = 60f
        canvas.drawText("كشف حساب تفصيلي - ${statement.customerName} (${statement.accountNumber})", 555f, y, titlePaint)
        y += 26f
        canvas.drawText("الرصيد الختامي: ${String.format(Locale.US, "\%.2f", statement.closingBalance)} $", 555f, y, bodyPaint)
        y += 24f

        for (entry in statement.entries.takeLast(35)) {
            if (y > 790f) break
            val line = "${entry.date} | ${entry.docType} \vert{} مدين: ${entry.debit} | دائن: ${entry.credit} \vert{} رصيد: ${entry.balance}"
            canvas.drawText(line, 555f, y, bodyPaint)
            y += 18f
        }

        pdfDocument.finishPage(page)
        FileOutputStream(file).use { out -> pdfDocument.writeTo(out) }
        pdfDocument.close()
        return file
    }
}
