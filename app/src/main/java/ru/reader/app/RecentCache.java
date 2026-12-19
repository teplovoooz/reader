package ru.reader.app;

import android.app.job.*;
import android.content.ComponentName;
import android.content.Context;
import java.io.File;
import java.util.WeakHashMap;
import java.util.concurrent.TimeUnit;

public final class RecentCache extends JobService {
    private static final long WEEK=TimeUnit.DAYS.toMillis(7);
    private static final int JOB=701;
    // Keep an open document readable even if another window triggers cleanup.
    private static final WeakHashMap<ReaderActivity,File> active=new WeakHashMap<>();

    static void schedule(Context context){
        JobScheduler jobs=context.getSystemService(JobScheduler.class);
        if(jobs.getPendingJob(JOB)==null){
            jobs.schedule(new JobInfo.Builder(JOB,new ComponentName(context,RecentCache.class))
                .setPeriodic(TimeUnit.HOURS.toMillis(12)).setPersisted(true).build());
        }
    }

    static synchronized void use(ReaderActivity owner,File file){
        if(file==null)active.remove(owner);
        else active.put(owner,file);
    }

    // Existing copies already carry their creation time. Refresh only after
    // the viewer confirms that the document opened successfully.
    static synchronized void opened(File file){
        if(file!=null)file.setLastModified(System.currentTimeMillis());
    }

    static synchronized boolean available(File file){
        return file.isFile() && file.lastModified()>System.currentTimeMillis()-WEEK;
    }

    static synchronized void prune(File directory){
        File[] files=directory.listFiles((dir,name)->name.matches("recent-[a-zA-Z0-9_-]+[.]bin"));
        if(files==null)return;
        long cutoff=System.currentTimeMillis()-WEEK;
        for(File file:files){
            if(file.isFile() && file.lastModified()<=cutoff && !active.containsValue(file))file.delete();
        }
    }

    @Override public boolean onStartJob(JobParameters params){
        new Thread(()->{
            try{prune(getCacheDir());}
            finally{jobFinished(params,false);}
        }).start();
        return true;
    }
    @Override public boolean onStopJob(JobParameters params){return false;}
}
