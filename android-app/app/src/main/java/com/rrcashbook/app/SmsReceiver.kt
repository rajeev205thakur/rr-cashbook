package com.rrcashbook.app

import android.content.BroadcastReceiver
import android.content.Context
import android.content.Intent
import android.provider.Telephony

class SmsReceiver : BroadcastReceiver() {
    override fun onReceive(context: Context, intent: Intent) {
        if (intent.action != Telephony.Sms.Intents.SMS_RECEIVED_ACTION) return
        val msgs = Telephony.Sms.Intents.getMessagesFromIntent(intent)
        val fullBody = StringBuilder()
        var sender = "Bank SMS"
        for (m in msgs) {
            sender = m.originatingAddress ?: sender
            fullBody.append(m.messageBody ?: "")
        }
        WebhookSender.send(context, "SMS ($sender)", fullBody.toString())
    }
}
