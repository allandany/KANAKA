package id.kua.kamerakua

import android.Manifest
import android.annotation.SuppressLint
import android.content.ContentValues
import android.content.Context
import android.content.Intent
import android.content.pm.PackageManager
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Canvas
import android.graphics.Color
import android.graphics.Matrix
import android.graphics.Paint
import android.graphics.RectF
import android.graphics.Typeface
import android.location.Location
import android.location.LocationListener
import android.location.LocationManager
import android.net.Uri
import android.os.Bundle
import android.os.Handler
import android.os.Looper
import android.provider.MediaStore
import android.text.InputType
import android.view.OrientationEventListener
import android.view.Surface
import android.view.View
import android.view.WindowManager
import android.widget.EditText
import android.widget.ImageView
import android.widget.LinearLayout
import android.widget.TextView
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AlertDialog
import androidx.appcompat.app.AppCompatActivity
import androidx.camera.core.CameraSelector
import androidx.camera.core.ImageCapture
import androidx.camera.core.ImageCaptureException
import androidx.camera.core.ImageProxy
import androidx.camera.core.Preview
import androidx.camera.core.resolutionselector.AspectRatioStrategy
import androidx.camera.core.resolutionselector.ResolutionSelector
import androidx.camera.lifecycle.ProcessCameraProvider
import androidx.camera.view.PreviewView
import androidx.core.content.ContextCompat
import androidx.appcompat.widget.SwitchCompat
import org.json.JSONArray
import org.json.JSONObject
import android.widget.RadioGroup
import java.util.Calendar
import java.io.ByteArrayOutputStream
import java.text.SimpleDateFormat
import java.util.Date
import java.util.Locale
import java.util.concurrent.Executors

data class Catin(val tgl: String, val p: String, val w: String)

class MainActivity : AppCompatActivity() {
    private lateinit var preview: PreviewView
    private lateinit var tvInfo: TextView
    private lateinit var tvMsg: TextView
    private lateinit var thumb: ImageView
    private var capture: ImageCapture? = null
    private var loc: Location? = null
    private var lastUri: Uri? = null
    private val io = Executors.newSingleThreadExecutor()
    private val ui = Handler(Looper.getMainLooper())
    private val idLocale = Locale("id", "ID")
    private val prefs by lazy { getSharedPreferences("kua", MODE_PRIVATE) }
    private lateinit var tvNama: TextView
    private lateinit var logoLive: ImageView
    private var catin: List<Catin> = emptyList()
    private var selP = ""
    private var selW = ""

    private val izin = registerForActivityResult(ActivityResultContracts.RequestMultiplePermissions()) { mulai() }

    private val gpsListener = object : LocationListener {
        override fun onLocationChanged(l: Location) { terima(l) }
        override fun onProviderEnabled(provider: String) {}
        override fun onProviderDisabled(provider: String) {}
        @Deprecated("Deprecated in Java")
        override fun onStatusChanged(provider: String?, status: Int, extras: Bundle?) {}
    }

    private val orient by lazy {
        object : OrientationEventListener(this) {
            override fun onOrientationChanged(o: Int) {
                if (o == ORIENTATION_UNKNOWN) return
                capture?.targetRotation = when {
                    o in 45..134 -> Surface.ROTATION_270
                    o in 135..224 -> Surface.ROTATION_180
                    o in 225..314 -> Surface.ROTATION_90
                    else -> Surface.ROTATION_0
                }
            }
        }
    }

    override fun onResume() { super.onResume(); orient.enable() }
    override fun onPause() { super.onPause(); orient.disable() }

    private val tick = object : Runnable {
        override fun run() {
            val d = Date()
            val tgl = SimpleDateFormat("EEEE, d MMMM yyyy", idLocale).format(d)
            val jam = SimpleDateFormat("HH:mm:ss z", idLocale).format(d)
            tvInfo.text = jam + "\n" + tgl + "\n" + teksLokasi(loc)
            ui.postDelayed(this, 1000)
        }
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        window.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON)
        setContentView(R.layout.activity_main)
        preview = findViewById(R.id.preview)
        tvInfo = findViewById(R.id.info)
        tvNama = findViewById(R.id.nama)
        logoLive = findViewById(R.id.logoLive)
        tvMsg = findViewById(R.id.msg)
        thumb = findViewById(R.id.thumb)
        findViewById<View>(R.id.btnCatin).setOnClickListener { pilihCatin() }
        findViewById<View>(R.id.btnSetting).setOnClickListener { bukaSetting() }
        findViewById<View>(R.id.shutter).setOnClickListener { ambil() }
        thumb.setOnClickListener {
            lastUri?.let { u ->
                startActivity(Intent(Intent.ACTION_VIEW).setDataAndType(u, "image/jpeg").addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION))
            }
        }
        muatCatin()
        tampilNama()
        terapkan()
        tick.run()
        izin.launch(arrayOf(Manifest.permission.CAMERA, Manifest.permission.ACCESS_FINE_LOCATION, Manifest.permission.ACCESS_COARSE_LOCATION))
    }

    override fun onDestroy() {
        super.onDestroy()
        ui.removeCallbacks(tick)
        try { (getSystemService(Context.LOCATION_SERVICE) as LocationManager).removeUpdates(gpsListener) } catch (e: Exception) {}
    }

    private fun say(t: String) { tvMsg.text = t }

    private fun mulai() {
        if (granted(Manifest.permission.CAMERA)) bukaKamera() else say("Izinkan akses kamera di pengaturan aplikasi.")
        mulaiGps()
    }

    private fun granted(p: String) = ContextCompat.checkSelfPermission(this, p) == PackageManager.PERMISSION_GRANTED

    private fun bukaKamera() {
        val f = ProcessCameraProvider.getInstance(this)
        f.addListener({
            try {
                val p = f.get()
                val rs = ResolutionSelector.Builder().setAspectRatioStrategy(AspectRatioStrategy.RATIO_4_3_FALLBACK_AUTO_STRATEGY).build()
                preview.scaleType = PreviewView.ScaleType.FIT_START
                val pv = Preview.Builder().setResolutionSelector(rs).build().also { it.setSurfaceProvider(preview.surfaceProvider) }
                val ic = ImageCapture.Builder().setResolutionSelector(rs).setCaptureMode(ImageCapture.CAPTURE_MODE_MINIMIZE_LATENCY).build()
                capture = ic
                p.unbindAll()
                val cam = p.bindToLifecycle(this, CameraSelector.DEFAULT_BACK_CAMERA, pv, ic)
                cam.cameraControl.setZoomRatio(1f)
            } catch (e: Exception) { say("Kamera gagal dibuka: " + e.message) }
        }, ContextCompat.getMainExecutor(this))
    }

    @SuppressLint("MissingPermission")
    private fun mulaiGps() {
        if (!granted(Manifest.permission.ACCESS_FINE_LOCATION) && !granted(Manifest.permission.ACCESS_COARSE_LOCATION)) return
        val lm = getSystemService(Context.LOCATION_SERVICE) as LocationManager
        for (p in listOf(LocationManager.GPS_PROVIDER, LocationManager.NETWORK_PROVIDER)) {
            try {
                lm.getLastKnownLocation(p)?.let { terima(it) }
                lm.requestLocationUpdates(p, 2000L, 0f, gpsListener)
            } catch (e: Exception) {}
        }
    }

    private fun terima(l: Location) {
        val c = loc
        if (c == null || l.accuracy <= c.accuracy || l.time - c.time > 15000) loc = l
    }

    private fun teksLokasi(l: Location?): String {
        if (l == null) return "GPS belum tersedia"
        return String.format(Locale.US, "%.6f, %.6f (±%d m)", l.latitude, l.longitude, Math.round(l.accuracy))
    }

    // ---------- Daftar catin (disimpan di HP) ----------
    private fun fmt(c: Calendar) = SimpleDateFormat("yyyy-MM-dd", Locale.US).format(c.time)
    private fun hariPlus(n: Int): String { val c = Calendar.getInstance(); c.add(Calendar.DAY_OF_YEAR, n); return fmt(c) }
    private fun hariIni() = hariPlus(0)
    private fun awal(s: String): String = s.trim().split(Regex("\\s+")).first().replaceFirstChar { it.uppercase() }
    private fun skala(): Float = when (prefs.getInt("font", 1)) { 0 -> 0.85f; 2 -> 1.25f; else -> 1f }

    private fun muatCatin() {
        val arr = JSONArray(prefs.getString("catin2", "[]"))
        val batas = hariPlus(-1)
        catin = (0 until arr.length()).map { val o = arr.getJSONObject(it); Catin(o.getString("t"), o.getString("p"), o.getString("w")) }.filter { it.tgl >= batas }
        selP = prefs.getString("selP", "") ?: ""
        selW = prefs.getString("selW", "") ?: ""
    }

    private fun simpanCatin() {
        val a = JSONArray()
        catin.forEach { a.put(JSONObject().put("t", it.tgl).put("p", it.p).put("w", it.w)) }
        prefs.edit().putString("catin2", a.toString()).apply()
    }

    private fun tampilNama() { tvNama.text = if (selP.isEmpty()) "Pilih catin  →" else "$selP & $selW" }

    private fun terapkan() {
        val s = skala()
        tvInfo.textSize = 15f * s
        tvNama.textSize = 20f * s
        logoLive.visibility = if (prefs.getBoolean("logo", true)) View.VISIBLE else View.GONE
    }

    private fun pilih(c: Catin) {
        selP = c.p; selW = c.w
        prefs.edit().putString("selP", selP).putString("selW", selW).apply()
        tampilNama()
    }

    private fun pilihCatin() {
        val h = hariIni()
        val hariIniList = catin.filter { it.tgl == h }
        val nanti = catin.filter { it.tgl > h && it.tgl <= hariPlus(3) }
        val daftar = hariIniList + nanti
        val label = hariIniList.map { it.p + " & " + it.w } + nanti.map { "(" + it.tgl.takeLast(5) + ") " + it.p + " & " + it.w } + "＋ Isi manual"
        AlertDialog.Builder(this)
            .setTitle(if (hariIniList.isEmpty()) "Belum ada catin hari ini" else "Catin hari ini")
            .setItems(label.toTypedArray()) { _, i -> if (i == daftar.size) tambahCatin() else pilih(daftar[i]) }
            .setNegativeButton("Tutup", null).show()
    }

    private fun tambahCatin() {
        val lay = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setPadding(48, 24, 48, 0) }
        val a = EditText(this).apply { hint = "Nama pria"; inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_CAP_WORDS }
        val b = EditText(this).apply { hint = "Nama wanita"; inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_CAP_WORDS }
        lay.addView(a); lay.addView(b)
        AlertDialog.Builder(this).setTitle("Isi manual (nama awal saja)").setView(lay)
            .setPositiveButton("Simpan") { _, _ ->
                if (a.text.isNotBlank() && b.text.isNotBlank()) {
                    val c = Catin(hariIni(), awal(a.text.toString()), awal(b.text.toString()))
                    catin = catin + c
                    simpanCatin(); pilih(c)
                }
            }
            .setNegativeButton("Batal", null).show()
    }

    // ---------- Pengaturan ----------
    private fun bukaSetting() {
        val v = layoutInflater.inflate(R.layout.dialog_setting, null)
        val st = v.findViewById<TextView>(R.id.stKoneksi)
        fun segar() {
            val k = prefs.getString("kode", "") ?: ""
            st.text = if (k.isEmpty()) "Belum ada kode penghubung." else "Kode tersimpan: " + k.take(4) + "…" + k.takeLast(4) + "\n(Sambungan aktif di pembaruan berikutnya.)"
        }
        segar()
        v.findViewById<View>(R.id.btnKode).setOnClickListener { isiKode { segar() } }
        val rg = v.findViewById<RadioGroup>(R.id.rgFont)
        rg.check(when (prefs.getInt("font", 1)) { 0 -> R.id.rbK; 2 -> R.id.rbB; else -> R.id.rbS })
        rg.setOnCheckedChangeListener { _, id ->
            prefs.edit().putInt("font", when (id) { R.id.rbK -> 0; R.id.rbB -> 2; else -> 1 }).apply()
            terapkan()
        }
        val sw = v.findViewById<SwitchCompat>(R.id.swLogo)
        sw.isChecked = prefs.getBoolean("logo", true)
        sw.setOnCheckedChangeListener { _, c -> prefs.edit().putBoolean("logo", c).apply(); terapkan() }
        AlertDialog.Builder(this).setTitle("Pengaturan").setView(v).setPositiveButton("Tutup", null).show()
    }

    private fun isiKode(selesai: () -> Unit) {
        val e = EditText(this).apply { hint = "Kode dari ekstensi"; setSingleLine(); setText(prefs.getString("kode", "")) }
        AlertDialog.Builder(this).setTitle("Kode penghubung").setView(e)
            .setPositiveButton("Simpan") { _, _ -> prefs.edit().putString("kode", e.text.toString().trim().removePrefix("kamerakua:")).apply(); selesai() }
            .setNeutralButton("Hapus kode") { _, _ -> prefs.edit().remove("kode").apply(); selesai() }
            .setNegativeButton("Batal", null).show()
    }

    // ---------- Ambil foto ----------
    private fun ambil() {
        val c = capture ?: return say("Kamera belum siap.")
        if (selP.isEmpty()) { say("Pilih catin dulu."); pilihCatin(); return }
        val pria = selP
        val wanita = selW
        val lokasi = loc
        val waktu = Date()
        c.takePicture(io, object : ImageCapture.OnImageCapturedCallback() {
            override fun onCaptureSuccess(image: ImageProxy) {
                try { proses(image, pria, wanita, lokasi, waktu) }
                catch (e: Exception) { ui.post { say("Gagal menyimpan: " + e.message) } }
                finally { image.close() }
            }
            override fun onError(exception: ImageCaptureException) { ui.post { say("Gagal memotret: " + exception.message) } }
        })
    }

    private fun proses(img: ImageProxy, pria: String, wanita: String, l: Location?, w: Date) {
        val buf = img.planes[0].buffer
        val bytes = ByteArray(buf.remaining()); buf.get(bytes)
        val rot = img.imageInfo.rotationDegrees
        val o = BitmapFactory.Options().apply { inJustDecodeBounds = true }
        BitmapFactory.decodeByteArray(bytes, 0, bytes.size, o)
        var s = 1
        while (maxOf(o.outWidth, o.outHeight) / s > 4600) s *= 2
        val src = BitmapFactory.decodeByteArray(bytes, 0, bytes.size, BitmapFactory.Options().apply { inSampleSize = s; inMutable = true })
        val out: Bitmap
        if (rot == 0) out = src else {
            val sw = src.width
            val sh = src.height
            val tukar = rot == 90 || rot == 270
            out = Bitmap.createBitmap(if (tukar) sh else sw, if (tukar) sw else sh, Bitmap.Config.ARGB_8888)
            val mm = Matrix().apply {
                postRotate(rot.toFloat())
                when (rot) { 90 -> postTranslate(sh.toFloat(), 0f); 180 -> postTranslate(sw.toFloat(), sh.toFloat()); 270 -> postTranslate(0f, sw.toFloat()) }
            }
            Canvas(out).drawBitmap(src, mm, Paint(Paint.FILTER_BITMAP_FLAG))
            src.recycle()
        }

        val baris = listOf(
            pria + " & " + wanita,
            SimpleDateFormat("EEEE, d MMMM yyyy", idLocale).format(w),
            SimpleDateFormat("HH:mm:ss z", idLocale).format(w),
            teksLokasi(l)
        )
        val fs = minOf(out.width, out.height) / 28f * skala()
        val lh = fs * 1.3f
        val logo = if (prefs.getBoolean("logo", true)) BitmapFactory.decodeResource(resources, R.drawable.logo_kemenag) else null
        val lgH = if (logo != null) fs * 3.4f else 0f
        val lgW = if (logo != null) lgH * logo.width / logo.height else 0f
        val p = Paint(Paint.ANTI_ALIAS_FLAG).apply { color = Color.WHITE; textSize = fs; typeface = Typeface.DEFAULT_BOLD; setShadowLayer(3f, 0f, 0f, Color.BLACK) }
        val h = lgH + lh * baris.size + fs * 0.6f
        val top = out.height - h
        val boxW = if (out.width > out.height) minOf(out.width.toFloat(), maxOf(lgW, baris.maxOf { p.measureText(it) }) + fs) else out.width.toFloat()
        val cv = Canvas(out)
        cv.drawRect(0f, top, boxW, out.height.toFloat(), Paint().apply { color = Color.argb(150, 0, 0, 0) })
        if (logo != null) cv.drawBitmap(logo, null, RectF(fs * 0.5f, top + fs * 0.3f, fs * 0.5f + lgW, top + fs * 0.3f + lgH), Paint(Paint.FILTER_BITMAP_FLAG))
        baris.forEachIndexed { i, t -> cv.drawText(t, fs * 0.5f, top + fs * 0.3f + lgH + lh * (i + 1) - fs * 0.2f, p) }

        var bm = out
        var q = 90
        var data: ByteArray
        while (true) {
            val bo = ByteArrayOutputStream()
            bm.compress(Bitmap.CompressFormat.JPEG, q, bo)
            data = bo.toByteArray()
            if (data.size <= 2_000_000) break
            if (q > 60) q -= 6 else {
                val nb = Bitmap.createScaledBitmap(bm, (bm.width * 0.85f).toInt(), (bm.height * 0.85f).toInt(), true)
                if (bm !== out) bm.recycle()
                bm = nb; q = 80
            }
        }
        if (bm !== out) bm.recycle()

        val nama = pria + "-" + wanita + "_" + SimpleDateFormat("yyyyMMdd_HHmmss", Locale.US).format(w) + ".jpg"
        val cvv = ContentValues().apply {
            put(MediaStore.Images.Media.DISPLAY_NAME, nama)
            put(MediaStore.Images.Media.MIME_TYPE, "image/jpeg")
            put(MediaStore.Images.Media.RELATIVE_PATH, "Pictures/KameraKUA")
            put(MediaStore.Images.Media.DATE_TAKEN, w.time)
            put(MediaStore.Images.Media.IS_PENDING, 1)
        }
        val uri = contentResolver.insert(MediaStore.Images.Media.EXTERNAL_CONTENT_URI, cvv) ?: throw Exception("galeri menolak")
        contentResolver.openOutputStream(uri)!!.use { it.write(data) }
        cvv.clear()
        cvv.put(MediaStore.Images.Media.IS_PENDING, 0)
        contentResolver.update(uri, cvv, null, null)

        val th = Bitmap.createScaledBitmap(out, maxOf(1, (out.width * 160f / out.height).toInt()), 160, true)
        out.recycle()
        val kb = data.size / 1024
        ui.post {
            thumb.setImageBitmap(th)
            thumb.visibility = View.VISIBLE
            lastUri = uri
            say("Tersimpan di galeri ✓ (" + kb + " KB)")
        }
    }
}
