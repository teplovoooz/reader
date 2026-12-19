package ru.reader.app;

import android.graphics.Bitmap;
import android.graphics.Color;
import android.graphics.pdf.PdfRenderer;
import android.os.ParcelFileDescriptor;
import java.io.*;

final class PdfBook implements AutoCloseable {
    private final PdfRenderer renderer;
    final int ticket;
    private boolean closed;

    PdfBook(File file,int ticket) throws IOException {
        this.ticket=ticket;
        ParcelFileDescriptor fd=ParcelFileDescriptor.open(file,ParcelFileDescriptor.MODE_READ_ONLY);
        try{
            renderer=new PdfRenderer(fd);
        }catch(IOException | RuntimeException e){
            fd.close();
            throw e;
        }
    }

    // Only one PdfRenderer.Page may be open for this document at a time.
    synchronized String dimensions() throws IOException {
        if(closed || renderer.getPageCount()==0)throw new IOException();
        StringBuilder json=new StringBuilder("[");
        for(int i=0;i<renderer.getPageCount();i++){
            try(PdfRenderer.Page page=renderer.openPage(i)){
                if(i!=0)json.append(',');
                json.append('[').append(page.getWidth()).append(',').append(page.getHeight()).append(']');
            }
        }
        return json.append(']').toString();
    }

    synchronized InputStream find(int index,String query) throws IOException {
        if(closed || index<0 || index>=renderer.getPageCount() || query.isEmpty() || query.length()>160)
            throw new IOException();
        if(android.os.Build.VERSION.SDK_INT<35)return new ByteArrayInputStream("null".getBytes());
        org.json.JSONArray hits=new org.json.JSONArray();
        try(PdfRenderer.Page page=renderer.openPage(index)){
            for(android.graphics.pdf.models.PageMatchBounds match:page.searchText(query)){
                org.json.JSONArray boxes=new org.json.JSONArray();
                for(android.graphics.RectF r:match.getBounds())
                    boxes.put(new org.json.JSONArray().put((Object)r.left).put((Object)r.top)
                        .put((Object)r.width()).put((Object)r.height()));
                if(boxes.length()>0)hits.put(boxes);
            }
        }
        return new ByteArrayInputStream(hits.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8));
    }

    synchronized InputStream draw(int index,int requested) throws IOException {
        if(closed || index<0 || index>=renderer.getPageCount())throw new IOException();
        try(PdfRenderer.Page page=renderer.openPage(index)){
            double aspect=(double)page.getHeight()/page.getWidth();
            int w=Math.max(1,(int)Math.min(Math.min(requested,2560),
                Math.min(4096/aspect,Math.sqrt(4000000/aspect))));
            int h=Math.max(1,Math.min(4096,(int)Math.round(w*aspect)));
            Bitmap bitmap=Bitmap.createBitmap(w,h,Bitmap.Config.ARGB_8888);
            try{
                bitmap.eraseColor(Color.WHITE);
                page.render(bitmap,null,null,PdfRenderer.Page.RENDER_MODE_FOR_DISPLAY);
                ByteArrayOutputStream data=new ByteArrayOutputStream();
                if(!bitmap.compress(Bitmap.CompressFormat.JPEG,94,data))throw new IOException();
                return new ByteArrayInputStream(data.toByteArray());
            }finally{bitmap.recycle();}
        }
    }

    @Override public synchronized void close(){
        if(!closed){closed=true;renderer.close();}
    }
}
