package com.rrcashbook.app

import android.app.Notification
import android.service.notification.NotificationListenerService
import android.service.notification.StatusBarNotification

class NotificationCaptureService : NotificationListenerService() {
    private val trackedApps = mapOf(
        "com.dreamplug.androidapp" to "CRED",
        "com.google.android.apps.nbu.paisa.user" to "Google Pay",
        "com.phonepe.app" to "PhonePe",
        "net.one97.paytm" to "Paytm",
        "in.amazon.mShop.android.shopping" to "Amazon Pay",
        "in.org.npci.upiapp" to "BHIM UPI",
        "com.sbi.lotusintouch" to "SBI YONO",
        "com.snapwork.hdfc" to "HDFC Bank"
    )

    override fun onNotificationPosted(sbn: StatusBarNotification) {
        val appName = trackedApps[sbn.packageName] ?: return
        val extras = sbn.notification.extras
        val title = extras.getCharSequence(Notification.EXTRA_TITLE)?.toString() ?: ""
        val text = extras.getCharSequence(Notification.EXTRA_TEXT)?.toString() ?: ""
        val bigText = extras.getCharSequence(Notification.EXTRA_BIG_TEXT)?.toString() ?: ""
        val combined = "$title $bigText $text".trim()
        if (combined.isNotEmpty()) {
            WebhookSender.send(applicationContext, appName, combined)
        }
    }
}
