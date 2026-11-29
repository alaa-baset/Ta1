package com.example.customerstatements

import android.net.Uri
import android.os.Bundle
import android.view.Gravity
import android.view.ViewGroup
import android.widget.*
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.lifecycle.lifecycleScope
import com.tom_roush.pdfbox.android.PDFBoxResourceLoader
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import java.io.File
import java.io.FileOutputStream
import java.util.Locale

class MainActivity : AppCompatActivity() {

    private lateinit var status: TextView
    private lateinit var importsBox: LinearLayout
    private lateinit var summaryBox: LinearLayout
    private lateinit var comparisonBox: LinearLayout
    private lateinit var preview: TextView

    private var latestStatements: List<CustomerStatement> = emptyList()
    private var latestSummary: List<CustomerSummaryRow> = emptyList()
    private var latestReportDate: String = ""

    private val pickPdfLauncher = registerForActivityResult(
        ActivityResultContracts.OpenDocument()
    ) { uri: Uri? ->
        if (uri != null) {
            importAndAnalyzePdf(uri)
        }
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        PDFBoxResourceLoader.init(applicationContext)
        buildScreen()
        refreshImports()
        loadLatestStoredIfAvailable()
    }

    private fun buildScreen() {
        val scroll = ScrollView(this)
        val page = LinearLayout(this).apply {
            orientation = LinearLayout.VERTICAL
            layoutDirection = android.view.View.LAYOUT_DIRECTION_RTL
            setPadding(24, 28, 24, 36)
            setBackgroundColor(0xFFF5F7F8.toInt())
        }
        scroll.addView(page)
        setContentView(scroll)

        page.addView(TextView(this).apply {
            text = "محلل كشوف العملاء"
            textSize = 25f
            setTextColor(0xFF173B3A.toInt())
            gravity = Gravity.RIGHT
            setTypeface(null, android.graphics.Typeface.BOLD)
        })

        page.addView(TextView(this).apply {
            text = "تحليل كشوف الحسابات PDF، الملخص، مقارنة النسخ، وتصدير Excel و PDF"
            textSize = 14f
            setTextColor(0xFF5B6B6A.toInt())
            gravity = Gravity.RIGHT
            setPadding(0, 8, 0, 18)
        })

        val importButton = Button(this).apply {
            text = "＋  استيراد وتحليل كشف PDF"
            setOnClickListener {
                pickPdfLauncher.launch(arrayOf("application/pdf"))
            }
        }
        page.addView(importButton, matchWrap())

        val actionsRow = LinearLayout(this).apply {
            orientation = LinearLayout.HORIZONTAL
            setPadding(0, 12, 0, 8)
        }
        val exportExcelBtn = Button(this).apply {
            text = "تصدير Excel"
            layoutParams = LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f)
            setOnClickListener { handleExportExcel() }
        }
        val exportPdfBtn = Button(this).apply {
            text = "كشف أول عميل PDF"
            layoutParams = LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f)
            setOnClickListener { handleExportFirstCustomerPdf() }
        }
        actionsRow.addView(exportExcelBtn)
        actionsRow.addView(exportPdfBtn)
        page.addView(actionsRow, matchWrap())

        status = TextView(this).apply {
            text = "لم يتم استيراد أي كشف بعد."
            textSize = 14f
            setTextColor(0xFF344B49.toInt())
            gravity = Gravity.RIGHT
            setPadding(0, 14, 0, 10)
        }
        page.addView(status)

        page.addView(sectionTitle("الكشوف المحفوظة — آخر 3 نسخ"))
        importsBox = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL }
        page.addView(importsBox)

        page.addView(sectionTitle("جدول الملخص (الرصيد، آخر فاتورة، آخر دفعة)"))
        summaryBox = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL }
        page.addView(summaryBox)

        page.addView(sectionTitle("مقارنة النسخ الثلاث"))
        comparisonBox = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL }
        page.addView(comparisonBox)

        page.addView(sectionTitle("ملخص سريع / معاينة"))
        preview = TextView(this).apply {
            text = "بعد اختيار ملف PDF سيظهر هنا ملخص الحسابات المستخرجة."
            textSize = 13f
            setTextColor(0xFF263A39.toInt())
            gravity = Gravity.RIGHT
            setPadding(14, 14, 14, 14)
            setBackgroundColor(0xFFFFFFFF.toInt())
        }
        page.addView(preview, matchWrap())
    }

    private fun sectionTitle(value: String) = TextView(this).apply {
        text = value
        textSize = 17f
        setTextColor(0xFF167D70.toInt())
        gravity = Gravity.RIGHT
        setPadding(0, 22, 0, 10)
        setTypeface(null, android.graphics.Typeface.BOLD)
    }

    private fun matchWrap() = LinearLayout.LayoutParams(
        ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT
    )

    private fun loadLatestStoredIfAvailable() {
        val folder = File(filesDir, "imports")
        val latest = folder.listFiles()
            ?.filter { it.extension.equals("pdf", true) }
            ?.sortedByDescending { it.lastModified() }
            ?.firstOrNull() ?: return
        runAnalysisOnFile(latest)
    }

    private fun importAndAnalyzePdf(uri: Uri) {
        status.text = "جارٍ استيراد الملف وتحليله..."
        lifecycleScope.launch {
            try {
                val saved = withContext(Dispatchers.IO) {
                    val folder = File(filesDir, "imports").apply { mkdirs() }
                    val file = File(folder, "statement_${System.currentTimeMillis()}.pdf")
                    contentResolver.openInputStream(uri).use { input ->
                        requireNotNull(input) { "تعذر فتح الملف" }
                        FileOutputStream(file).use { output -> input.copyTo(output) }
                    }
                    folder.listFiles()?.filter { it.extension.equals("pdf", true) }
                        ?.sortedByDescending { it.lastModified() }
                        ?.drop(3)?.forEach { it.delete() }
                    file
                }
                refreshImports()
                runAnalysisOnFile(saved)
            } catch (e: Exception) {
                status.text = "تعذر قراءة الملف: ${e.localizedMessage}"
            }
        }
    }

    private fun runAnalysisOnFile(file: File) {
        lifecycleScope.launch {
            try {
                val (reportDate, statements) = withContext(Dispatchers.IO) {
                    StatementParser().parsePdf(file)
                }
                val summaryRows = withContext(Dispatchers.Default) {
                    TransactionClassifier.buildSummaryRows(statements, reportDate)
                }
                val previousStatements = withContext(Dispatchers.IO) {
                    val folder = File(filesDir, "imports")
                    val olderFile = folder.listFiles()
                        ?.filter { it.extension.equals("pdf", true) && it.absolutePath != file.absolutePath }
                        ?.sortedByDescending { it.lastModified() }
                        ?.firstOrNull()
                    if (olderFile != null) StatementParser().parsePdf(olderFile).second else emptyList()
                }
                val comp = withContext(Dispatchers.Default) {
                    VersionComparator.compare(statements, previousStatements)
                }

                latestReportDate = reportDate
                latestStatements = statements
                latestSummary = summaryRows

                status.text = "تم تحليل ${statements.size} حساباً بتاريخ تقرير $reportDate."
                renderSummary(summaryRows)
                renderComparison(comp, previousStatements.isNotEmpty())
                preview.text = summaryRows.take(10).joinToString("\n") { row ->
                    val invAmt = row.lastInvoiceAmount?.let { String.format(Locale.US, "%.2f", it) } ?: "-"
                    val payAmt = row.lastPaymentAmount?.let { String.format(Locale.US, "%.2f", it) } ?: "-"
                    "• [${row.accountNumber}] ${row.customerName} | رصيد: ${String.format(Locale.US, "%.2f", row.closingBalance)}$ | آخر فاتورة: ${row.lastInvoiceDate} ($invAmt) | آخر دفعة: ${row.lastPaymentDate} ($payAmt)"
                }.ifBlank { "لم يتم العثور على حركات ضمن الإحداثيات المتوقعة." }
            } catch (e: Exception) {
                status.text = "خطأ أثناء التحليل: ${e.localizedMessage}"
            }
        }
    }

    private fun renderSummary(rows: List<CustomerSummaryRow>) {
        summaryBox.removeAllViews()
        rows.take(15).forEach { row ->
            val cardText = buildString {
                append("الحساب: ${row.accountNumber} — ${row.customerName}\n")
                append("الرصيد الختامي: ${String.format(Locale.US, "%.2f", row.closingBalance)} $\n")
                append("آخر فاتورة: ${row.lastInvoiceDate} (${row.lastInvoiceAmount?.let { String.format(Locale.US, "%.2f $", it) } ?: "لا يوجد"})\n")
                append("آخر دفعة: ${row.lastPaymentDate} (${row.lastPaymentAmount?.let { String.format(Locale.US, "%.2f $", it) } ?: "لا يوجد"})")
                row.daysSinceLastPayment?.let { append(" | منذ $it يوم") }
            }
            summaryBox.addView(TextView(this).apply {
                text = cardText
                textSize = 13f
                gravity = Gravity.RIGHT
                setTextColor(0xFF173B3A.toInt())
                setPadding(14, 12, 14, 12)
                setBackgroundColor(0xFFFFFFFF.toInt())
            }, LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
            ).apply { setMargins(0, 0, 0, 10) })
        }
    }

    private fun renderComparison(comp: ComparisonResult, hasPrevious: Boolean) {
        comparisonBox.removeAllViews()
        val text = if (!hasPrevious) {
            "يلزم وجود نسختين محفوظتين على الأقل لإجراء المقارنة."
        } else {
            "عملاء جدد: ${comp.newCustomers.size} | عملاء متغيرو الرصيد: ${comp.changedCustomers.size} | عملاء غائبون/صفر: ${comp.missingOrZeroCustomers.size}"
        }
        comparisonBox.addView(TextView(this).apply {
            this.text = text
            textSize = 13f
            gravity = Gravity.RIGHT
            setTextColor(0xFF263A39.toInt())
            setPadding(14, 12, 14, 12)
            setBackgroundColor(0xFFFFFFFF.toInt())
        }, matchWrap())
    }

    private fun handleExportExcel() {
        if (latestStatements.isEmpty()) {
            Toast.makeText(this, "يرجى استيراد ملف PDF أولاً", Toast.LENGTH_SHORT).show()
            return
        }
        lifecycleScope.launch {
            val file = withContext(Dispatchers.IO) {
                ExportManager.exportExcel(this@MainActivity, latestStatements, latestSummary)
            }
            Toast.makeText(this, "تم حفظ ملف Excel: ${file.name}", Toast.LENGTH_LONG).show()
        }
    }

    private fun handleExportFirstCustomerPdf() {
        val first = latestStatements.firstOrNull()
        if (first == null) {
            Toast.makeText(this, "لا توجد بيانات عملاء للتصدير", Toast.LENGTH_SHORT).show()
            return
        }
        lifecycleScope.launch {
            val file = withContext(Dispatchers.IO) {
                ExportManager.exportCustomerDetailPdf(this@MainActivity, first)
            }
            Toast.makeText(this, "تم إنشاء كشف PDF: ${file.name}", Toast.LENGTH_LONG).show()
        }
    }

    private fun refreshImports() {
        importsBox.removeAllViews()
        val folder = File(filesDir, "imports")
        val items = folder.listFiles()?.filter { it.extension.equals("pdf", true) }
            ?.sortedByDescending { it.lastModified() }.orEmpty()
        if (items.isEmpty()) {
            importsBox.addView(TextView(this).apply {
                text = "لا توجد ملفات محفوظة."
                gravity = Gravity.RIGHT
                setTextColor(0xFF6A7776.toInt())
            })
        } else {
            items.forEachIndexed { index, file ->
                importsBox.addView(TextView(this).apply {
                    text = "${index + 1}. ${file.name}"
                    textSize = 13f
                    gravity = Gravity.RIGHT
                    setTextColor(0xFF263A39.toInt())
                    setPadding(12, 12, 12, 12)
                    setBackgroundColor(0xFFFFFFFF.toInt())
                }, LinearLayout.LayoutParams(
                    ViewGroup.LayoutParams.MATCH_PARENT,
                    ViewGroup.LayoutParams.WRAP_CONTENT
                ).apply { setMargins(0, 0, 0, 8) })
            }
        }
    }
}
