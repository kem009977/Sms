package com.waselsms.app;

import android.Manifest;
import android.app.*;
import android.content.*;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.database.sqlite.*;
import android.os.*;
import android.telephony.SmsManager;
import androidx.core.app.NotificationCompat;
import androidx.core.content.ContextCompat;
import com.getcapacitor.*;
import com.getcapacitor.annotation.*;
import org.json.*;
import java.util.*;
import java.util.concurrent.*;
import java.util.concurrent.atomic.AtomicBoolean;

@CapacitorPlugin(name="SmsBackground", permissions={
 @Permission(alias="smsbg", strings={Manifest.permission.SEND_SMS}),
 @Permission(alias="notifications", strings={Manifest.permission.POST_NOTIFICATIONS})
})
public class SmsBackgroundPlugin extends Plugin {
 @PluginMethod public void startBackgroundQueue(PluginCall c){
  JSArray rows=c.getArray("rows");
  if(rows==null||rows.length()==0){c.reject("لا توجد رسائل");return;}
  if(ContextCompat.checkSelfPermission(getContext(),Manifest.permission.SEND_SMS)!=PackageManager.PERMISSION_GRANTED){c.reject("صلاحية SMS غير ممنوحة");return;}
  if(Build.VERSION.SDK_INT>=33 && getContext().checkSelfPermission(Manifest.permission.POST_NOTIFICATIONS)!=PackageManager.PERMISSION_GRANTED){requestPermissionForAlias("notifications",c,"notificationPermissionCallback");return;}
  launchQueue(c);
 }
 @PermissionCallback private void notificationPermissionCallback(PluginCall c){launchQueue(c);}
 private void launchQueue(PluginCall c){
  JSArray rows=c.getArray("rows");if(rows==null||rows.length()==0){c.reject("لا توجد رسائل");return;}
  Intent i=new Intent(getContext(),QueueService.class);i.setAction("START");i.putExtra("rows",rows.toString());i.putExtra("sim",c.getInt("subscriptionId",-1));i.putExtra("delay",c.getInt("delayMs",500));
  if(Build.VERSION.SDK_INT>=26)getContext().startForegroundService(i);else getContext().startService(i);c.resolve();
 }
 @PluginMethod public void pauseBackgroundQueue(PluginCall c){command("PAUSE");c.resolve();}
 @PluginMethod public void resumeBackgroundQueue(PluginCall c){command("RESUME");c.resolve();}
 @PluginMethod public void cancelBackgroundQueue(PluginCall c){command("CANCEL");c.resolve();}
 private void command(String a){Intent i=new Intent(getContext(),QueueService.class);i.setAction(a);if(Build.VERSION.SDK_INT>=26)getContext().startForegroundService(i);else getContext().startService(i);}
 @PluginMethod public void getQueueStatus(PluginCall c){
  android.content.SharedPreferences p=getContext().getSharedPreferences("wasel_sms_bg",0);JSObject o=new JSObject();
  o.put("sent",p.getInt("sent",0));o.put("failed",p.getInt("failed",0));o.put("total",p.getInt("total",0));o.put("paused",p.getBoolean("paused",false));o.put("cancelled",p.getBoolean("cancel",false));o.put("finished",p.getBoolean("finished",false));o.put("startedAt",p.getLong("startedAt",0));c.resolve(o);
 }
 @PluginMethod public void getSentHistory(PluginCall c){
  JSArray a=new JSArray();Cursor cur=new HistoryDb(getContext()).getReadableDatabase().rawQuery("SELECT phone,message,sent_at FROM sent_messages ORDER BY sent_at DESC",null);
  while(cur.moveToNext()){JSObject o=new JSObject();o.put("phone",cur.getString(0));o.put("message",cur.getString(1));o.put("sent_at",cur.getLong(2));a.put(o);}cur.close();JSObject out=new JSObject();out.put("rows",a);c.resolve(out);
 }
 public static class HistoryDb extends SQLiteOpenHelper{
  HistoryDb(Context c){super(c,"wasel_sent_history.db",null,1);}
  public void onCreate(SQLiteDatabase d){d.execSQL("CREATE TABLE sent_messages(id INTEGER PRIMARY KEY AUTOINCREMENT,phone TEXT NOT NULL,message TEXT NOT NULL,sent_at INTEGER NOT NULL)");}
  public void onUpgrade(SQLiteDatabase d,int o,int n){}
  void add(String p,String m){getWritableDatabase().execSQL("INSERT INTO sent_messages(phone,message,sent_at) VALUES(?,?,?)",new Object[]{p,m,System.currentTimeMillis()});}
 }
 public static class SentReceiver extends BroadcastReceiver{
  static CountDownLatch latch;static AtomicBoolean ok;static int count,total;static String phone,message;
  public void onReceive(Context c,Intent i){if(getResultCode()!=Activity.RESULT_OK)ok.set(false);synchronized(SentReceiver.class){count++;if(count>=total){if(ok.get())new HistoryDb(c).add(phone,message);while(latch.getCount()>0)latch.countDown();}else latch.countDown();}}
 }
 public static class QueueService extends Service{
  static final String PREF="wasel_sms_bg";static final String CHANNEL="wasel_sms_bg_channel";int sent=0,failed=0,total=0;
  public void onCreate(){super.onCreate();if(Build.VERSION.SDK_INT>=26)((NotificationManager)getSystemService(NOTIFICATION_SERVICE)).createNotificationChannel(new NotificationChannel(CHANNEL,"إرسال الرسائل",NotificationManager.IMPORTANCE_LOW));}
  public int onStartCommand(Intent i,int f,int id){
   String a=i==null?"":i.getAction();
   if("PAUSE".equals(a)){prefs().edit().putBoolean("paused",true).apply();status("متوقف مؤقتاً");return START_STICKY;}
   if("RESUME".equals(a)){prefs().edit().putBoolean("paused",false).apply();return START_STICKY;}
   if("CANCEL".equals(a)){prefs().edit().putBoolean("cancel",true).apply();return START_STICKY;}
   if("START".equals(a)){prefs().edit().putBoolean("paused",false).putBoolean("cancel",false).putBoolean("finished",false).putInt("sent",0).putInt("failed",0).putInt("total",0).putLong("startedAt",System.currentTimeMillis()).apply();startForeground(77,notification("جارٍ بدء الإرسال"));String data=i.getStringExtra("rows");int sim=i.getIntExtra("sim",-1),delay=i.getIntExtra("delay",500);new Thread(()->sendQueue(data,sim,delay)).start();}
   return START_STICKY;
  }
  android.content.SharedPreferences prefs(){return getSharedPreferences(PREF,0);}
  Notification notification(String t){return new NotificationCompat.Builder(this,CHANNEL).setSmallIcon(android.R.drawable.sym_action_email).setContentTitle("واصل SMS").setContentText(t).setOngoing(true).setOnlyAlertOnce(true).build();}
  void status(String s){String time=new java.text.SimpleDateFormat("HH:mm:ss",Locale.ENGLISH).format(new Date());((NotificationManager)getSystemService(NOTIFICATION_SERVICE)).notify(77,notification(s+" | "+sent+" sent | "+Math.max(0,total-sent-failed)+" remaining | "+time));}
  void sendQueue(String json,int sim,int delay){
   try{JSONArray rows=new JSONArray(json);total=rows.length();prefs().edit().putInt("total",total).apply();SmsManager sm=sim>=0&&Build.VERSION.SDK_INT>=22?SmsManager.getSmsManagerForSubscriptionId(sim):SmsManager.getDefault();
    for(int n=0;n<rows.length();n++){
     while(prefs().getBoolean("paused",false)&&!prefs().getBoolean("cancel",false)){status("متوقف مؤقتاً");Thread.sleep(600);}
     if(prefs().getBoolean("cancel",false))break;
     JSONObject r=rows.getJSONObject(n);String p=r.getString("phone"),m=r.getString("message");ArrayList<String> parts=sm.divideMessage(m);
     SentReceiver.phone=p;SentReceiver.message=m;SentReceiver.count=0;SentReceiver.total=parts.size();SentReceiver.ok=new AtomicBoolean(true);SentReceiver.latch=new CountDownLatch(parts.size());ArrayList<PendingIntent> intents=new ArrayList<>();
     for(int k=0;k<parts.size();k++){Intent si=new Intent(this,SentReceiver.class);int fl=PendingIntent.FLAG_UPDATE_CURRENT|(Build.VERSION.SDK_INT>=23?PendingIntent.FLAG_IMMUTABLE:0);intents.add(PendingIntent.getBroadcast(this,n*1000+k+1,si,fl));}
     if(parts.size()==1)sm.sendTextMessage(p,null,m,intents.get(0),null);else sm.sendMultipartTextMessage(p,null,parts,intents,null);
     boolean completed=SentReceiver.latch.await(120,TimeUnit.SECONDS);if(completed&&SentReceiver.ok.get())sent++;else failed++;prefs().edit().putInt("sent",sent).putInt("failed",failed).apply();status("جارٍ الإرسال");if(delay>0&&n+1<rows.length())Thread.sleep(delay);
    }
    status("انتهى الإرسال");
   }catch(Exception e){status("تعذر الإرسال: "+e.getMessage());}
   finally{prefs().edit().putBoolean("finished",true).apply();stopForeground(true);stopSelf();}
  }
  public IBinder onBind(Intent i){return null;}
 }
}