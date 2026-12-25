package com.rrcashbook.app

import android.content.Context
import org.json.JSONObject
import java.io.OutputStreamWriter
import java.net.HttpURLConnection
import java.net.URL
import java.util.concurrent.Executors

object WebhookSender {
    private const val WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbwNLFV6dpnVMBGP65avHCbXz5FOwe7V3rHyo8nr_05ArTYd-ZfWMXwHeyeMnu9iRHRj/exec"
    private val executor = Executors.newSingleThreadExecutor()

    fun send(context: Context, source: String, text: String) {
        if (!Regex("(rs\\.?|inr|₹|credited|debited|paid|spent|received|upi)", RegexOption.IGNORE_CASE).containsMatchIn(text)) return
        val prefs = context.getSharedPreferences("rr_prefs", Context.MODE_PRIVATE)
        val owner = prefs.getString("owner", "Rajeev") ?: "Rajeev"

        executor.execute {
            try {
                val conn = (URL(WEBHOOK_URL).openConnection() as HttpURLConnection).apply {
                    requestMethod = "POST"
                    doOutput = true
                    setRequestProperty("Content-Type", "application/json")
                    connectTimeout = 10000
                    readTimeout = 10000
                }
                val body = JSONObject().apply {
                    put("action", "ingestWebhook")
                    put("person", owner)
                    put("source", source)
                    put("text", text.take(300))
                }
                OutputStreamWriter(conn.outputStream).use { it.write(body.toString()) }
                conn.responseCode
                conn.disconnect()
            } catch (_: Exception) {}
        }
    }
}
