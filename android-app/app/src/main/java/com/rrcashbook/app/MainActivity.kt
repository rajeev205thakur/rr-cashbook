package com.rrcashbook.app

import android.Manifest
import android.annotation.SuppressLint
import android.app.AlertDialog
import android.content.ComponentName
import android.content.Context
import android.content.Intent
import android.content.pm.PackageManager
import android.os.Build
import android.os.Bundle
import android.provider.Settings
import android.webkit.WebView
import android.webkit.WebViewClient
import androidx.appcompat.app.AppCompatActivity
import androidx.core.app.ActivityCompat

class MainActivity : AppCompatActivity() {
    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        val webView = WebView(this)
        setContentView(webView)
        webView.settings.javaScriptEnabled = true
        webView.settings.domStorageEnabled = true
        webView.webViewClient = WebViewClient()
        webView.loadUrl("https://rajeev205thakur.github.io/rr-cashbook/")

        val prefs = getSharedPreferences("rr_prefs", Context.MODE_PRIVATE)
        DailyReminderReceiver.scheduleDaily(this)
        if (!prefs.contains("owner")) {
            AlertDialog.Builder(this)
                .setTitle("Select Phone Owner")
                .setMessage("Whose phone is this? All SMS & UPI notifications will be tagged under this name.")
                .setPositiveButton("Rajeev") { _, _ -> prefs.edit().putString("owner", "Rajeev").apply(); checkPermissions() }
                .setNegativeButton("Ruchi") { _, _ -> prefs.edit().putString("owner", "Ruchi").apply(); checkPermissions() }
                .setCancelable(false)
                .show()
        } else {
            checkPermissions()
        }
    }

    private fun checkPermissions() {
        val perms = mutableListOf(Manifest.permission.RECEIVE_SMS, Manifest.permission.READ_SMS)
        if (Build.VERSION.SDK_INT >= 33) perms.add(Manifest.permission.POST_NOTIFICATIONS)
        val missing = perms.filter { ActivityCompat.checkSelfPermission(this, it) != PackageManager.PERMISSION_GRANTED }
        if (missing.isNotEmpty()) {
            ActivityCompat.requestPermissions(this, missing.toTypedArray(), 101)
        }
        val flat = Settings.Secure.getString(contentResolver, "enabled_notification_listeners") ?: ""
        val cn = ComponentName(this, NotificationCaptureService::class.java).flattenToString()
        if (!flat.contains(cn)) {
            AlertDialog.Builder(this)
                .setTitle("Enable Auto-Tracking")
                .setMessage("Allow Notification Access for R&R Cashbook so CRED, GPay, PhonePe & sub-₹500 UPI payments are captured automatically.")
                .setPositiveButton("Open Settings") { _, _ -> startActivity(Intent(Settings.ACTION_NOTIFICATION_LISTENER_SETTINGS)) }
                .setNegativeButton("Later", null)
                .show()
        }
    }
}
