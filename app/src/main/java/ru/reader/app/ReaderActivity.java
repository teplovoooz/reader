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
    private volatile File localCopy;
    private volatile boolean originalEditable;
    private String draftName;
    private volatile PdfBook pdf;
    private JSONObject pending;
    private boolean viewing;
    private int generation;
    private File draft;
    private OutputStream writer;

    @Override public void onCreate(Bundle state) {
        super.onCreate(state);
        prefs=getSharedPreferences("history",MODE_PRIVATE);
        RecentCache.schedule(this);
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
                    File copy=localCopy;
                    if(url.equals(ROOT+"document") && (uri!=null || copy!=null)) {
                        InputStream in=copy!=null?new FileInputStream(copy):getContentResolver().openInputStream(uri);
                        if(in!=null)return new WebResourceResponse("application/octet-stream",null,in);
                    }
                    if(url.startsWith(ROOT)){
                        String file=url.substring(ROOT.length());
                        PdfBook book=pdf;
                        if(book!=null && file.startsWith("find/")){
                            String[] path=file.split("/",4);
                            if(path.length==4 && book.ticket==Integer.parseInt(path[1]))
                                return new WebResourceResponse("application/json","utf-8",
                                    book.find(Integer.parseInt(path[2]),Uri.decode(path[3])));
                        }
                        if(book!=null && file.matches("pdf/[0-9]+/[0-9]+/[0-9]+")){
                            String[] path=file.split("/");
                            if(book.ticket==Integer.parseInt(path[1]))
                                return new WebResourceResponse("image/jpeg",null,
                                    book.draw(Integer.parseInt(path[2]),Integer.parseInt(path[3])));
                        }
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
    @Override protected void onResume(){
        super.onResume();
        new Thread(()->RecentCache.prune(getCacheDir())).start();
    }
    private JSONArray history(){
        try{return new JSONArray(prefs.getString("files","[]"));}catch(Exception e){return new JSONArray();}
    }
    private void save(JSONArray list){
        prefs.edit().putString("files",list.toString()).apply();
        File[] copies=getCacheDir().listFiles((dir,name)->name.startsWith("recent-") && name.endsWith(".bin"));
        if(copies!=null)for(File file:copies){
            boolean used=false;
            for(int i=0;i<list.length();i++)used|=file.getName().equals(list.optJSONObject(i).optString("copy"));
            if(!used && !file.equals(localCopy))file.delete();
        }
        for(UriPermission grant:getContentResolver().getPersistedUriPermissions()){
            boolean keep=false;
            for(int i=0;i<list.length();i++)keep|=grant.getUri().toString().equals(list.optJSONObject(i).optString("uri"));
            if(!keep)try{getContentResolver().releasePersistableUriPermission(grant.getUri(),accessFlags(grant));}catch(SecurityException ignored){}
        }
    }
    private static int accessFlags(UriPermission grant){
        return (grant.isReadPermission()?Intent.FLAG_GRANT_READ_URI_PERMISSION:0)
            | (grant.isWritePermission()?Intent.FLAG_GRANT_WRITE_URI_PERMISSION:0);
    }
    private boolean writable(Uri uri){
        return uri!=null && checkUriPermission(uri,android.os.Process.myPid(),android.os.Process.myUid(),
            Intent.FLAG_GRANT_WRITE_URI_PERMISSION)==android.content.pm.PackageManager.PERMISSION_GRANTED;
    }
    private void persistAccess(Uri uri,boolean editable){
        int read=Intent.FLAG_GRANT_READ_URI_PERMISSION;
        if(editable && writable(uri))try{
            getContentResolver().takePersistableUriPermission(uri,read|Intent.FLAG_GRANT_WRITE_URI_PERMISSION);
            return;
        }catch(SecurityException ignored){}
        try{getContentResolver().takePersistableUriPermission(uri,read);}catch(SecurityException ignored){}
    }
    public class Controls {
        @JavascriptInterface public void newFile(){runOnUiThread(()->viewing=true);}
        @JavascriptInterface public void pick(){runOnUiThread(()->{
            Intent i=new Intent(Intent.ACTION_OPEN_DOCUMENT).setType("*/*").addCategory(Intent.CATEGORY_OPENABLE);
            i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION|Intent.FLAG_GRANT_WRITE_URI_PERMISSION
                |Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
            startActivityForResult(i,1);
        });}
        @JavascriptInterface public String recent(){return history().toString();}
        @JavascriptInterface public void clear(){runOnUiThread(()->save(new JSONArray()));}
        @JavascriptInterface public void reopen(int index){runOnUiThread(()->{
            JSONObject item=history().optJSONObject(index);
            if(item!=null)open(Uri.parse(item.optString("uri")),false,item);
        });}
        @JavascriptInterface public void opened(int ticket){runOnUiThread(()->{
            if(ticket!=generation || pending==null || current==null)return;
            RecentCache.opened(localCopy);
            remember(current,pending,false);
            pending=null;
        });}
        @JavascriptInterface public void home(){runOnUiThread(()->goHome());}
        @JavascriptInterface public boolean canOverwrite(){return originalEditable && writable(current);}
        @JavascriptInterface public boolean overwrite(String expected){
            Uri uri=current;
            if(!canOverwrite() || writer==null){discardDraft();return false;}
            final byte[] fingerprint;
            try{
                fingerprint=android.util.Base64.decode(expected,android.util.Base64.DEFAULT);
                writer.close();
                writer=null;
            }catch(Exception e){discardDraft();return false;}
            File file=draft,cache=localCopy;
            draft=null;
            new Thread(()->{
                int result=DocumentWriter.replace(getContentResolver(),uri,file,fingerprint);
                if(result==DocumentWriter.SAVED && cache!=null){
                    // A temporary attachment may later reopen from its private copy.
                    if(!file.renameTo(cache))cache.delete();
                }
                file.delete();
                runOnUiThread(()->{
                    if(!isDestroyed() && uri.equals(current))
                        web.evaluateJavascript("copyDone("+result+")",null);
                });
            }).start();
            return true;
        }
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
            draftName=name;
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
    private boolean sameDocument(Uri a,Uri b){
        if(a.equals(b))return true;
        if(b==null || !java.util.Objects.equals(a.getAuthority(),b.getAuthority()))return false;
        try{
            return android.provider.DocumentsContract.getDocumentId(a)
                .equals(android.provider.DocumentsContract.getDocumentId(b));
        }catch(IllegalArgumentException ignored){return false;}
    }
    private void exportCopy(Uri destination){
        File file=draft;
        String suggested=draftName;
        draft=null;
        new Thread(()->{
            int result=-1;
            if(file!=null && destination!=null && "content".equals(destination.getScheme()) && !sameDocument(destination,current)){
                try(InputStream in=new FileInputStream(file);
                    OutputStream out=getContentResolver().openOutputStream(destination,"wt")){
                    byte[] buffer=new byte[65536];
                    int n;
                    while((n=in.read(buffer))!=-1)out.write(buffer,0,n);
                    result=1;
                }catch(Exception e){result=-1;}
            }
            if(file!=null)file.delete();
            String name=suggested;
            if(result==1){
                try(Cursor c=getContentResolver().query(destination,new String[]{OpenableColumns.DISPLAY_NAME},null,null,null)){
                    if(c!=null && c.moveToFirst() && c.getString(0)!=null)name=c.getString(0);
                }catch(Exception ignored){}
            }
            final String savedName=name;
            final int status=result;
            runOnUiThread(()->{
                if(isDestroyed())return;
                if(status==1){
                    current=destination;
                    originalEditable=true;
                    RecentCache.use(this,null);
                    localCopy=null;
                    try{
                        JSONObject item=new JSONObject().put("name",savedName).put("uri",destination.toString());
                        remember(destination,item,true);
                    }catch(JSONException ignored){}
                }
                web.evaluateJavascript("copyDone("+status+","+JSONObject.quote(savedName)+")",null);
            });
        }).start();
    }
    private void remember(Uri uri,JSONObject item,boolean persist){
        if(persist)persistAccess(uri,true);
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
    private void open(Uri uri,boolean persist){open(uri,persist,null);}
    private void closePdf(){
        PdfBook old=pdf;
        pdf=null;
        if(old!=null)new Thread(old::close).start();
    }
    private void open(Uri uri,boolean persist,JSONObject previous){
        if(uri==null || !"content".equals(uri.getScheme()))return;
        int ticket=++generation;
        closePdf();
        pending=null;
        RecentCache.use(this,null);
        localCopy=null;
        current=null;
        viewing=true;
        web.evaluateJavascript("loading()",null);
        new Thread(()->{
            try{
                String name=previous==null?uri.getLastPathSegment():previous.optString("name");
                if(previous==null)try(Cursor c=getContentResolver().query(uri,new String[]{OpenableColumns.DISPLAY_NAME},null,null,null)){
                    if(c!=null && c.moveToFirst() && c.getString(0)!=null)name=c.getString(0);
                }catch(Exception ignored){}
                String supported="(?i).+[.](docx?|pptx?|xlsx?|pdf|txt|md|markdown)";
                if(name==null || !name.matches(supported)){
                    String mime=getContentResolver().getType(uri);
                    if(name==null)name="Документ";
                    if("application/pdf".equals(mime))name+=".pdf";
                    else if("text/plain".equals(mime))name+=".txt";
                    else if("text/markdown".equals(mime)||"text/x-markdown".equals(mime)||"application/markdown".equals(mime))name+=".md";
                }
                if(!name.matches(supported)) {
                    runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("unsupported()",null);});
                    return;
                }
                final String title=name;
                boolean isPdf=title.toLowerCase(java.util.Locale.ROOT).endsWith(".pdf");
                JSONObject item=new JSONObject().put("name",name).put("uri",uri.toString());
                boolean editable=title.matches("(?i).+[.](docx|xlsx|pptx)");
                if(persist || previous==null)persistAccess(uri,editable);
                boolean durable=false;
                for(UriPermission permission:getContentResolver().getPersistedUriPermissions())
                    if(permission.isReadPermission() && uri.equals(permission.getUri()))durable=true;
                File copy=null;
                boolean fallback=false;
                if(!durable || isPdf){
                    // Incoming attachments often carry a one-time grant. Keep only a
                    // bounded private cache, and always prefer the live document.
                    File temp=null;
                    try(InputStream in=getContentResolver().openInputStream(uri)){
                        if(in==null)throw new FileNotFoundException();
                        temp=File.createTempFile("recent-",".bin",getCacheDir());
                        try(OutputStream out=new FileOutputStream(temp)){
                            byte[] buf=new byte[65536];
                            int n,total=0;
                            while((n=in.read(buf))!=-1){
                                total+=n;
                                if(total>40*1024*1024){
                                    temp.delete();
                                    runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("tooLarge()",null);});
                                    return;
                                }
                                out.write(buf,0,n);
                            }
                            if(total==0)throw new IOException();
                        }
                        copy=temp;
                    }catch(Exception e){
                        if(temp!=null)temp.delete();
                        String saved=previous==null?"":previous.optString("copy");
                        if(!saved.matches("recent-[a-zA-Z0-9_-]+[.]bin"))throw e;
                        copy=new File(getCacheDir(),saved);
                        if(!RecentCache.available(copy))throw e;
                        fallback=true;
                    }
                    item.put("copy",copy.getName());
                }
                final File source=copy;
                final boolean cached=fallback;
                PdfBook opened=null;
                String sizes=null;
                if(isPdf){
                    try{
                        opened=new PdfBook(source,ticket);
                        sizes=opened.dimensions();
                    }catch(Exception error){
                        if(opened!=null)opened.close();
                        if(!cached)source.delete();
                        runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("failed()",null);});
                        return;
                    }
                }
                final PdfBook ready=opened;
                final String pages=sizes;
                runOnUiThread(()->{
                    if(ticket!=generation){
                        if(ready!=null)ready.close();
                        if(source!=null && !cached)source.delete();
                        return;
                    }
                    pending=item;
                    RecentCache.use(this,source);
                    localCopy=source;
                    originalEditable=!cached && editable;
                    current=uri;
                    pdf=ready;
                    if(ready!=null)web.evaluateJavascript("readPdf("+JSONObject.quote(title)+","+ticket+","+cached+","+pages+")",null);
                    else web.evaluateJavascript("readFile("+JSONObject.quote(title)+",false,"+ticket+","+cached+")",null);
                });
            }catch(Exception e){runOnUiThread(()->{if(ticket==generation)web.evaluateJavascript("unavailable()",null);});}
        }).start();
    }
    private void goHome(){
        generation++;
        closePdf();
        viewing=false;
        current=null;
        RecentCache.use(this,null);
        localCopy=null;
        pending=null;
        setIntent(new Intent());
        web.loadUrl(ROOT+"index.html");
    }
    @Override protected void onDestroy(){generation++;RecentCache.use(this,null);closePdf();discardDraft();super.onDestroy();}
    @Override public void onBackPressed(){
        if(viewing)web.evaluateJavascript("leaveDocument()",null);
        else super.onBackPressed();
    }
}
