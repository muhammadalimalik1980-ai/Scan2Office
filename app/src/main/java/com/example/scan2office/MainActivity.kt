package com.example.scan2office
import android.app.Activity
import android.content.Intent
import android.graphics.*
import android.net.Uri
import android.os.Bundle
import android.text.InputType
import android.util.Base64
import android.widget.*
import androidx.core.content.FileProvider
import org.json.*
import java.io.*
import java.net.*

class MainActivity : Activity() {
  private lateinit var status: TextView
  private lateinit var key: EditText
  private var result: ByteArray? = null
  private var scanned: JSONArray? = null
  private var busy = false
  private lateinit var append: CheckBox
  private lateinit var fast: CheckBox
  private val photo by lazy { File(cacheDir, "photo.jpg") }
  private val photoUri by lazy { FileProvider.getUriForFile(this, "$packageName.files", photo) }

  override fun onCreate(b: Bundle?) {
    super.onCreate(b)
    val prefs = getSharedPreferences("p", MODE_PRIVATE)
    val box = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setPadding(48, 120, 48, 48) }
    key = EditText(this).apply {
      hint = "Gemini API key"; setText(prefs.getString("g", ""))
      inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_VARIATION_PASSWORD
    }
    status = TextView(this).apply { textSize = 16f; text = "Take or choose a photo of a page." }
    fun button(label: String, run: () -> Unit) = Button(this).apply {
      text = label
      setOnClickListener { prefs.edit().putString("g", key.text.toString().trim()).apply(); run() }
    }
    box.addView(key)
    append = CheckBox(this).apply { text = "Add next scan as a new page" }
    box.addView(append)
    fast = CheckBox(this).apply { text = "Fast mode (best for printed text)"; isChecked = prefs.getBoolean("f", false) }
    fast.setOnCheckedChangeListener { _, on -> prefs.edit().putBoolean("f", on).apply() }
    box.addView(fast)
    box.addView(button("Take photo") {
      startActivityForResult(Intent(android.provider.MediaStore.ACTION_IMAGE_CAPTURE)
        .putExtra(android.provider.MediaStore.EXTRA_OUTPUT, photoUri)
        .addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION), 1)
    })
    box.addView(button("Choose image") {
      startActivityForResult(Intent(Intent.ACTION_GET_CONTENT).setType("image/*"), 2)
    })
    listOf("Word" to "docx", "Excel" to "xlsx", "PowerPoint" to "pptx").forEach { (name, type) ->
      box.addView(button("Save as $name") { save(type) })
    }
    box.addView(button("Share (WhatsApp etc.)") { share() })
    box.addView(status)
    setContentView(ScrollView(this).apply { addView(box) })
  }

  override fun onActivityResult(req: Int, res: Int, data: Intent?) {
    if (res != RESULT_OK) return
    when (req) {
      1 -> convert(photoUri)
      2 -> data?.data?.let { convert(it) }
      3 -> data?.data?.let { uri ->
        contentResolver.openOutputStream(uri)?.use { it.write(result ?: return) }
        status.text = "Saved."
      }
    }
  }

  private fun save(type: String) {
    val blocks = scanned ?: run { status.text = "Scan a page first."; return }
    result = Office.build(type, blocks)
    startActivityForResult(Intent(Intent.ACTION_CREATE_DOCUMENT).addCategory(Intent.CATEGORY_OPENABLE)
      .setType("application/octet-stream").putExtra(Intent.EXTRA_TITLE, "scan.$type"), 3)
  }

  private fun share() {
    val blocks = scanned ?: run { status.text = "Scan a page first."; return }
    val types = listOf("docx" to "wordprocessingml.document", "xlsx" to "spreadsheetml.sheet", "pptx" to "presentationml.presentation")
    android.app.AlertDialog.Builder(this).setTitle("Share as")
      .setItems(arrayOf("Word", "Excel", "PowerPoint")) { _, i ->
        val (ext, mime) = types[i]
        val file = File(cacheDir, "scan.$ext").apply { writeBytes(Office.build(ext, blocks)) }
        val uri = FileProvider.getUriForFile(this, "$packageName.files", file)
        val send = Intent(Intent.ACTION_SEND).setType("application/vnd.openxmlformats-officedocument.$mime")
          .putExtra(Intent.EXTRA_STREAM, uri).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        startActivity(Intent.createChooser(send, "Share file"))
      }.show()
  }

  private fun convert(uri: Uri) {
    if (busy) { status.text = "Still reading the last page. Please wait."; return }
    busy = true
    val add = append.isChecked
    val quick = fast.isChecked
    status.text = "Reading the page…"
    val apiKey = key.text.toString().trim()
    Thread {
      try {
        val doc = read(uri, apiKey, quick)
        val type = doc.getString("type").let { if (it in listOf("xlsx", "pptx")) it else "docx" }
        val blocks = doc.getJSONArray("blocks")
        runOnUiThread {
          busy = false
          val old = scanned
          if (add && old != null) {
            old.put(JSONObject().put("kind", "page"))
            for (i in 0 until blocks.length()) old.put(blocks.get(i))
          } else scanned = blocks
          val best = when (type) { "xlsx" -> "Excel"; "pptx" -> "PowerPoint"; else -> "Word" }
          status.text = "Done. Tap a Save button ($best suits this page)."
        }
      } catch (e: Exception) { runOnUiThread { busy = false; status.text = "Error: ${e.message}" } }
    }.start()
  }

  private fun read(uri: Uri, apiKey: String, quick: Boolean): JSONObject {
    val bmp = ImageDecoder.decodeBitmap(ImageDecoder.createSource(contentResolver, uri)) { d, info, _ ->
      val s = minOf(1f, 2000f / maxOf(info.size.width, info.size.height))
      d.setTargetSize((info.size.width * s).toInt(), (info.size.height * s).toInt())
      d.allocator = ImageDecoder.ALLOCATOR_SOFTWARE
    }
    val jpg = ByteArrayOutputStream().also { bmp.compress(Bitmap.CompressFormat.JPEG, 85, it) }.toByteArray()
    val prompt = """Transcribe this page (handwritten or printed, any language) without translating or correcting it.
Reply with JSON only: {"type":"docx|xlsx|pptx","blocks":[...]}
Use xlsx for mainly tabular data, pptx for slides or posters, otherwise docx.
Blocks, in reading order:
{"kind":"heading"|"para","text":"...","align":"left|center|right","bold":true|false}
{"kind":"table","rows":[["cell","cell"]]}
{"kind":"page"} starts a new slide.
Mark unreadable words as [?]."""
    val image = JSONObject().put("inline_data", JSONObject()
      .put("mime_type", "image/jpeg").put("data", Base64.encodeToString(jpg, Base64.NO_WRAP)))
    val parts = JSONArray().put(image).put(JSONObject().put("text", prompt))
    val body = JSONObject()
      .put("contents", JSONArray().put(JSONObject().put("parts", parts)))
      .put("generationConfig", JSONObject().put("responseMimeType", "application/json"))
    // try each model in turn while Google reports busy or rate-limited
    val models = if (quick) listOf("gemini-3.5-flash-lite", "gemini-3.5-flash-lite", "gemini-3.6-flash", "gemini-3.8-flash")
      else listOf("gemini-3.8-flash", "gemini-3.8-flash", "gemini-3.6-flash", "gemini-3.5-flash-lite")
    var found: HttpURLConnection? = null
    var problem = ""
    for ((i, model) in models.withIndex()) {
      runOnUiThread { status.text = "Reading the page… (try ${i + 1} of ${models.size})" }
      val c = URL("https://generativelanguage.googleapis.com/v1beta/models/$model:generateContent").openConnection() as HttpURLConnection
      c.requestMethod = "POST"; c.doOutput = true; c.connectTimeout = 30000; c.readTimeout = 180000
      c.setRequestProperty("x-goog-api-key", apiKey)
      c.setRequestProperty("content-type", "application/json")
      c.outputStream.use { it.write(body.toString().toByteArray()) }
      val code = c.responseCode
      if (code == 200) { found = c; break }
      problem = "$code: ${c.errorStream?.bufferedReader()?.readText()}"
      if (code !in listOf(404, 429, 500, 503)) break
      if (i < models.lastIndex) Thread.sleep(3000L * (i + 1))
    }
    val c = found ?: error(problem)
    val reply = JSONObject(c.inputStream.bufferedReader().readText())
    val first = reply.getJSONArray("candidates").getJSONObject(0)
    if (first.optString("finishReason") == "MAX_TOKENS") error("Page too long. Photograph it in two parts.")
    val out = first.getJSONObject("content").getJSONArray("parts")
    val text = (0 until out.length()).joinToString("") { out.getJSONObject(it).optString("text") }
    return JSONObject(text.substring(text.indexOf('{'), text.lastIndexOf('}') + 1))
  }
}
