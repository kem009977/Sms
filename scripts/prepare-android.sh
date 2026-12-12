#!/usr/bin/env bash
set -euo pipefail
mkdir -p android/app/src/main/java/com/waselsms/app
cat > android/app/src/main/java/com/waselsms/app/BulkSmsPlugin.java <<'JAVA'
package com.waselsms.app;

import android.Manifest;
import android.content.Context;
import android.telephony.SmsManager;
import android.telephony.SubscriptionInfo;
import android.telephony.SubscriptionManager;
import android.content.pm.PackageManager;
import androidx.core.content.ContextCompat;
import com.getcapacitor.*;
import com.getcapacitor.annotation.*;
import java.util.*;

@CapacitorPlugin(name = "BulkSms", permissions = {
 @Permission(alias = "sms", strings = { Manifest.permission.SEND_SMS }),
 @Permission(alias = "phone", strings = { Manifest.permission.READ_PHONE_STATE }),
 @Permission(alias = "storage", strings = { Manifest.permission.READ_EXTERNAL_STORAGE })
})
public class BulkSmsPlugin extends Plugin {
 @PluginMethod public void requestStoragePermission(PluginCall call) {
  // Android 10+ uses scoped storage and the system document picker; no broad storage permission is needed.
  if (android.os.Build.VERSION.SDK_INT > 28) { call.resolve(); return; }
  if (ContextCompat.checkSelfPermission(getContext(), Manifest.permission.READ_EXTERNAL_STORAGE) == PackageManager.PERMISSION_GRANTED) { call.resolve(); return; }
  requestPermissionForAlias("storage", call, "storagePermissionCallback");
 }
 @PermissionCallback private void storagePermissionCallback(PluginCall call) {
  if (getPermissionState("storage") == PermissionState.GRANTED) call.resolve();
  else call.reject("يلزم السماح بالوصول إلى الملفات على الجهاز لاستيراد Excel وCSV وقاعدة البيانات.");
 }
 @PluginMethod public void requestSmsPermission(PluginCall call) {
  if (ContextCompat.checkSelfPermission(getContext(), Manifest.permission.SEND_SMS) == PackageManager.PERMISSION_GRANTED) { call.resolve(); return; }
  requestPermissionForAlias("sms", call, "permissionCallback");
 }
 @PermissionCallback private void permissionCallback(PluginCall call) {
  if (getPermissionState("sms") == PermissionState.GRANTED) call.resolve();
  else call.reject("لم يتم منح صلاحية إرسال الرسائل SMS");
 }
 @PluginMethod public void listSims(PluginCall call) {
  if (ContextCompat.checkSelfPermission(getContext(), Manifest.permission.READ_PHONE_STATE) != PackageManager.PERMISSION_GRANTED) {
   requestPermissionForAlias("phone", call, "phonePermissionCallback"); return;
  }
  resolveSims(call);
 }
 @PermissionCallback private void phonePermissionCallback(PluginCall call) { resolveSims(call); }
 private void resolveSims(PluginCall call) {
  JSArray sims = new JSArray();
  try {
   if (ContextCompat.checkSelfPermission(getContext(), Manifest.permission.READ_PHONE_STATE) == PackageManager.PERMISSION_GRANTED) {
    SubscriptionManager sm = (SubscriptionManager)getContext().getSystemService(Context.TELEPHONY_SUBSCRIPTION_SERVICE);
    List<SubscriptionInfo> list = sm.getActiveSubscriptionInfoList();
    if (list != null) for (SubscriptionInfo info : list) {
     JSObject item = new JSObject(); item.put("subscriptionId", info.getSubscriptionId());
     item.put("slotIndex", info.getSimSlotIndex()); item.put("displayName", info.getDisplayName().toString()); sims.put(item);
    }
   }
   JSObject out = new JSObject(); out.put("sims", sims); call.resolve(out);
  } catch (Exception e) { call.reject("تعذر قراءة شرائح الاتصال", e); }
 }
 @PluginMethod public void send(PluginCall call) {
  String phone = call.getString("phone"), message = call.getString("message");
  int subId = call.getInt("subscriptionId", -1);
  if (phone == null || phone.trim().isEmpty() || message == null || message.isEmpty()) { call.reject("رقم الهاتف أو نص الرسالة فارغ"); return; }
  if (ContextCompat.checkSelfPermission(getContext(), Manifest.permission.SEND_SMS) != PackageManager.PERMISSION_GRANTED) { call.reject("صلاحية SMS غير ممنوحة"); return; }
  try {
   SmsManager manager;
   if (subId >= 0 && android.os.Build.VERSION.SDK_INT >= 22) manager = SmsManager.getSmsManagerForSubscriptionId(subId);
   else manager = SmsManager.getDefault();
   ArrayList<String> parts = manager.divideMessage(message);
   if (parts.size() == 1) manager.sendTextMessage(phone, null, message, null, null);
   else manager.sendMultipartTextMessage(phone, null, parts, null, null);
   JSObject result = new JSObject(); result.put("queued", true); call.resolve(result);
  } catch (Exception e) { call.reject("تعذر تسليم الرسالة لنظام Android: " + e.getMessage(), e); }
 }
}
JAVA
cat > android/app/src/main/java/com/waselsms/app/MainActivity.java <<'JAVA'
package com.waselsms.app;
import android.os.Bundle;
import com.getcapacitor.BridgeActivity;
public class MainActivity extends BridgeActivity {
 @Override public void onCreate(Bundle savedInstanceState) {
  registerPlugin(BulkSmsPlugin.class);
  super.onCreate(savedInstanceState);
 }
}
JAVA
python3 - <<'PY'
p='android/app/src/main/AndroidManifest.xml'
s=open(p).read()
needle='<manifest xmlns:android="http://schemas.android.com/apk/res/android">'
perms='\n    <uses-permission android:name="android.permission.SEND_SMS" />\n    <uses-permission android:name="android.permission.READ_PHONE_STATE" />'
if 'android.permission.SEND_SMS' not in s: s=s.replace(needle,needle+perms)
storage_perm='    <uses-permission android:name="android.permission.READ_EXTERNAL_STORAGE" android:maxSdkVersion="28" />'
if 'android.permission.READ_EXTERNAL_STORAGE' not in s: s=s.replace(needle,needle+'\n'+storage_perm)
open(p,'w').write(s)
PY

mkdir -p android/app/src/main/java/com/waselsms/app
cp scripts/android-src/SmsBackgroundPlugin.java android/app/src/main/java/com/waselsms/app/SmsBackgroundPlugin.java
python3 - <<'PY'
p='android/app/src/main/java/com/waselsms/app/MainActivity.java'
s=open(p).read()
if 'SmsBackgroundPlugin.class' not in s:
 s=s.replace('registerPlugin(BulkSmsPlugin.class);','registerPlugin(BulkSmsPlugin.class);\n  registerPlugin(SmsBackgroundPlugin.class);')
open(p,'w').write(s)
p='android/app/src/main/AndroidManifest.xml'
s=open(p).read()
if 'android.permission.FOREGROUND_SERVICE' not in s:
 s=s.replace('</manifest>','    <uses-permission android:name="android.permission.FOREGROUND_SERVICE" />\n    <uses-permission android:name="android.permission.FOREGROUND_SERVICE_DATA_SYNC" />\n    <uses-permission android:name="android.permission.POST_NOTIFICATIONS" />\n</manifest>')
if 'QueueService' not in s:
 s=s.replace('</application>','    <service android:name=".SmsBackgroundPlugin$QueueService" android:exported="false" android:foregroundServiceType="dataSync" />\n    <receiver android:name=".SmsBackgroundPlugin$SentReceiver" android:exported="false" />\n</application>')
open(p,'w').write(s)
PY

# Install the Wasel SMS launcher icon in all Android density buckets.
mkdir -p scripts/android-src android/app/src/main/res/mipmap-mdpi android/app/src/main/res/mipmap-hdpi android/app/src/main/res/mipmap-xhdpi android/app/src/main/res/mipmap-xxhdpi android/app/src/main/res/mipmap-xxxhdpi
for density in mdpi hdpi xhdpi xxhdpi xxxhdpi; do
  cp scripts/android-src/wasel-launcher.png "android/app/src/main/res/mipmap-${density}/ic_launcher.png"
  cp scripts/android-src/wasel-launcher.png "android/app/src/main/res/mipmap-${density}/ic_launcher_round.png"
done
python3 - <<'PY'
p='android/app/src/main/AndroidManifest.xml'
s=open(p).read()
s=s.replace('android:icon="@mipmap/ic_launcher"', 'android:icon="@mipmap/ic_launcher"')
s=s.replace('android:roundIcon="@mipmap/ic_launcher_round"', 'android:roundIcon="@mipmap/ic_launcher_round"')
# Force the custom raster launcher assets instead of template adaptive icons.
import os
os.makedirs('android/app/src/main/res/mipmap-anydpi-v26', exist_ok=True)
for n in ('ic_launcher.xml','ic_launcher_round.xml'):
 f='android/app/src/main/res/mipmap-anydpi-v26/'+n
 if os.path.exists(f): os.remove(f)
PY
