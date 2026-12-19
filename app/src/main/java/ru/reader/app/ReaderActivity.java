package ru.reader.app;

import android.app.Activity;
import android.content.*;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.webkit.*;
import android.view.*;
import java.io.*;
import org.json.*;

public class ReaderActivity extends Activity {
    private static final String ROOT="https://reader.invalid/";
    private WebView web;
    private SharedPreferences prefs;
    private volatile Uri current;
    private boolean viewing;
    private int generation;
    private File draft;
    private OutputStream writer;

    @Override public void onCreate(Bundle state) {
        super.onCreate(state);
        prefs=getSharedPreferences("history",MODE_PRIVATE);
        web=new WebView(this);
        android.widget.FrameLayout frame=new android.widget.FrameLayout(this);
        frame.addView(web);
        frame.setOnApplyWindowInsetsListener((v,i)->{
            v.setPadding(i.getSystemWindowInsetLeft(),i.getSystemWindowInsetTop(),
                         i.getSystemWindowInsetRight(),i.getSystemWindowInsetBottom());
            return i.consumeSystemWindowInsets();
        });
        getWindow().getDecorView().setSystemUiVisibility(View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR);
        getWindow().setStatusBarColor(0xfff6f7fb);
        setContentView(frame);
        WebSettings s=web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(false);
        s.setBuiltInZoomControls(false);
        s.setDisplayZoomControls(false);
        web.addJavascriptInterface(new Controls(),"Reader");
        web.setWebViewClient(new WebViewClient(){
            @Override public boolean shouldOverrideUrlLoading(WebView w,WebResourceRequest r){return true;}
            @Override public WebResourceResponse shouldInterceptRequest(WebView w,WebResourceRequest r){
                String url=r.getUrl().toString();
                try {
                    Uri uri=current;
                    if(url.equals(ROOT+"document") && uri!=null) {
                        InputStream in=getContentResolver().openInputStream(uri);
                        if(in!=null)return new WebResourceResponse("application/octet-stream",null,in);
                    }
                    if(url.startsWith(ROOT)){
                        String file=url.substring(ROOT.length());
                        if(file.matches("blank[.](docx|xlsx|pptx)"))
                            return new WebResourceResponse("application/octet-stream",null,getAssets().open(file));
                        if(file.matches("[a-z]+[.](html|js|css)")){
                            String mime=file.endsWith(".js")?"application/javascript":file.endsWith(".css")?"text/css":"text/html";
                            return new WebResourceResponse(mime,"utf-8",getAssets().open(file));
                        }
                    }
                }catch(Exception ignored){}
                return new WebResourceResponse("text/plain","utf-8",404,"Missing",null,new ByteArrayInputStream(new byte[0]));
            }
            @Override public void onPageFinished(WebView w,String url){
                Intent intent=getIntent();
                if(Intent.ACTION_VIEW.equals(intent.getAction())) open(intent.getData(),false);
            }
        });
        web.setWebChromeClient(new WebChromeClient());
        web.loadUrl(ROOT+"index.html");
    }
    private JSONArray history(){
        try{return new JSONArray(prefs.getString("files","[]"));}catch(Exception e){return new JSONArray();}
    }
    private void save(JSONArray list){
        prefs.edit().putString("files",list.toString()).apply();
        for(UriPermission grant:getContentResolver().getPersistedUriPermissions()){
            boolean keep=false;
            for(int i=0;i<list.length();i++)keep|=grant.getUri().toString().equals(list.optJSONObject(i).optString("uri"));
            if(!keep)try{getContentResolver().releasePersistableUriPermission(grant.getUri(),1);}catch(SecurityException ignored){}
        }
    }
    public class Controls {
        @JavascriptInterface public void newFile(){runOnUiThread(()->viewing=true);}
        @JavascriptInterface public void pick(){runOnUiThread(()->{
            Intent i=new Intent(Intent.ACTION_OPEN_DOCUMENT).setType("*/*").addCategory(Intent.CATEGORY_OPENABLE);
            startActivityForResult(i,1);
        });}
        @JavascriptInterface public String recent(){return history().toString();}
        @JavascriptInterface public void clear(){runOnUiThread(()->save(new JSONArray()));}
        @JavascriptInterface public void reopen(int index){runOnUiThread(()->{
            JSONObject item=history().optJSONObject(index);
            if(item!=null)open(Uri.parse(item.optString("uri")),false);
        });}
        @JavascriptInterface public void home(){runOnUiThread(()->goHome());}
        @JavascriptInterface public boolean beginCopy(){
            try{
                discardDraft();
                draft=File.createTempFile("copy-", ".tmp",getCacheDir());
                writer=new BufferedOutputStream(new FileOutputStream(draft));
                return true;
            }catch(IOException e){return false;}
        }
        @JavascriptInterface public boolean appendCopy(String part){
            try{
                if(writer==null || part.length()>262144)return false;
                writer.write(android.util.Base64.decode(part,android.util.Base64.DEFAULT));
                return true;
            }catch(Exception e){discardDraft();return false;}
        }
        @JavascriptInterface public boolean chooseCopy(String name){
            if(writer==null)return false;
            try{writer.close();writer=null;}catch(IOException e){discardDraft();return false;}
            String ext=name.substring(name.lastIndexOf('.')+1).toLowerCase(java.util.Locale.ROOT);
            String kind;
            switch(ext){
                case "docx":kind="wordprocessingml.document";break;
                case "pptx":kind="presentationml.presentation";break;
                case "xlsx":kind="spreadsheetml.sheet";break;
                default:discardDraft();return false;
            }
            Intent create=new Intent(Intent.ACTION_CREATE_DOCUMENT)
                .addCategory(Intent.CATEGORY_OPENABLE)
                .setType("application/vnd.openxmlformats-officedocument."+kind)
                .putExtra(Intent.EXTRA_TITLE,name);
            runOnUiThread(()->{
                try{startActivityForResult(create,2);}
                catch(ActivityNotFoundException e){discardDraft();web.evaluateJavascript("copyDone(-1)",null);}
            });
            return true;
        }
    }
    private void discardDraft(){
        if(writer!=null)try{writer.close();}catch(IOException ignored){}
        writer=null;
        if(draft!=null)draft.delete();
        draft=null;
    }
    private void exportCopy(Uri destination){
        File file=draft;
        draft=null;
        new Thread(()->{
            int result=-1;
            if(file!=null && destination!=null && !destination.equals(current) && "content".equals(destination.getScheme())){
                try(InputStream in=new FileInputStream(file);
                    OutputStream out=getContentResolver().openOutputStream(destination,"wt")){
                    byte[] buffer=new byte[65536];
                    int n;
                    while((n=in.read(buffer))!=-1)out.write(buffer,0,n);
                    result=1;
                }catch(Exception e){result=-1;}
            }
            if(file!=null)file.delete();
            if(result==1 && android.provider.DocumentsContract.isDocumentUri(this,destination)){
                try(Cursor c=getContentResolver().query(destination,new String[]{OpenableColumns.DISPLAY_NAME},null,null,null)){
                    if(c!=null && c.moveToFirst() && c.getString(0)!=null){
                        JSONObject item=new JSONObject().put("name",c.getString(0)).put("uri",destination.toString());
                        runOnUiThread(()->remember(destination,item,true));
                    }
                }catch(Exception ignored){}
            }
            String callback="copyDone("+result+")";
            runOnUiThread(()->{if(!isDestroyed())web.evaluateJavascript(callback,null);});
        }).start();
    }
    private void remember(Uri uri,JSONObject item,boolean persist){
        if(persist)try{getContentResolver().takePersistableUriPermission(uri,1);}catch(SecurityException ignored){}
        JSONArray list=new JSONArray().put(item),old=history();
        for(int i=0;i<old.length() && list.length()<12;i++){
            JSONObject entry=old.optJSONObject(i);
            if(!uri.toString().equals(entry.optString("uri")))list.put(entry);
        }
        save(list);
    }
    @Override protected void onActivityResult(int request,int result,Intent data){
        super.onActivityResult(request,result,data);
        if(request==1 && result==RESULT_OK && data!=null)open(data.getData(),true);
        if(request==2){
            if(result==RESULT_OK && data!=null)exportCopy(data.getData());
            else{discardDraft();web.evaluateJavascript("copyDone(0)",null);}
        }
    }
    private void open(Uri uri,boolean persist){
        if(uri==null || !"content".equals(uri.getScheme()))return;
        int ticket=++generation;
        viewing=true;
        web.evaluateJavascript("loading()",null);
        new Thread(()->{
            try{
                String name=uri.getLastPathSegment();
                try(Cursor c=getContentResolver().query(uri,new String[]{OpenableColumns.DISPLAY_NAME},null,null,null)){
                    if(c!=null && c.moveToFirst() && c.getString(0)!=null)name=c.getString(0);
                }
                if(name==null || !name.matches("(?i).+[.](docx?|pptx?|xlsx?)")) {
                    runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("unsupported()",null);});
                    return;
                }
                final String title=name;
                JSONObject item=new JSONObject().put("name",name).put("uri",uri.toString());
                runOnUiThread(()->{
                    if(ticket!=generation)return;
                    remember(uri,item,persist);
                    current=uri;
                    web.evaluateJavascript("readFile("+JSONObject.quote(title)+")",null);
                });
            }catch(Exception e){runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("failed()",null);});}
        }).start();
    }
    private void goHome(){
        generation++;
        viewing=false;
        current=null;
        setIntent(new Intent());
        web.loadUrl(ROOT+"index.html");
    }
    @Override protected void onDestroy(){discardDraft();super.onDestroy();}
    @Override public void onBackPressed(){
        if(viewing)web.evaluateJavascript("leaveDocument()",null);
        else super.onBackPressed();
    }
}
