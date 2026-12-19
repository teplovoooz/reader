package ru.reader.app;

import android.content.ContentResolver;
import android.net.Uri;
import android.os.ParcelFileDescriptor;
import android.system.Os;
import java.io.*;
import java.security.MessageDigest;
import java.util.Arrays;

final class DocumentWriter {
    static final int SAVED=1, FAILED=-1, CONFLICT=-2, RECOVERY=-3;
    static final long LIMIT=40L*1024*1024;

    // "rw" does not truncate on open. Reject pipes and changed documents before
    // touching any bytes. Use the same descriptor for backup, write and verification.
    static int replace(ContentResolver resolver,Uri uri,File draft,byte[] expected){
        File backup=null;
        boolean keep=false;
        try(ParcelFileDescriptor handle=resolver.openFileDescriptor(uri,"rw")){
            if(handle==null || expected.length!=32)return FAILED;
            FileDescriptor fd=handle.getFileDescriptor();
            long size=Os.fstat(fd).st_size;
            if(size<=0 || size>LIMIT)return CONFLICT;
            backup=File.createTempFile("original-",".tmp",draft.getParentFile());
            try(FileOutputStream out=new FileOutputStream(backup)){
                if(!Arrays.equals(expected,read(fd,size,out)))return CONFLICT;
                out.getFD().sync();
            }
            if(Os.fstat(fd).st_size!=size)return CONFLICT;
            try{
                write(fd,draft);
            }catch(Exception error){
                try{
                    // Some providers grant write access but return a read-only
                    // descriptor. Avoid a needless restore if nothing changed.
                    if(Os.fstat(fd).st_size==size && Arrays.equals(expected,read(fd,size,null)))
                        return FAILED;
                }catch(Exception ignored){}
                try{write(fd,backup);}
                catch(Exception rollback){
                    keep=true;
                    return RECOVERY;
                }
                return FAILED;
            }
            return SAVED;
        }catch(Exception error){return keep?RECOVERY:FAILED;}
        finally{if(!keep && backup!=null)backup.delete();}
    }

    private static byte[] read(FileDescriptor fd,long size,OutputStream backup) throws Exception {
        byte[] buffer=new byte[65536];
        MessageDigest hash=MessageDigest.getInstance("SHA-256");
        for(long offset=0;offset<size;){
            int count=Os.pread(fd,buffer,0,(int)Math.min(buffer.length,size-offset),offset);
            if(count<=0)throw new EOFException();
            hash.update(buffer,0,count);
            if(backup!=null)backup.write(buffer,0,count);
            offset+=count;
        }
        return hash.digest();
    }

    private static void write(FileDescriptor fd,File file) throws Exception {
        MessageDigest hash=MessageDigest.getInstance("SHA-256");
        byte[] buffer=new byte[65536];
        long offset=0;
        try(InputStream in=new FileInputStream(file)){
            int count;
            while((count=in.read(buffer))!=-1){
                hash.update(buffer,0,count);
                for(int start=0;start<count;){
                    int n=Os.pwrite(fd,buffer,start,count-start,offset);
                    if(n<=0)throw new IOException();
                    start+=n;
                    offset+=n;
                }
            }
        }
        if(offset==0 || offset!=file.length())throw new IOException();
        Os.ftruncate(fd,offset);
        Os.fsync(fd);
        if(Os.fstat(fd).st_size!=offset || !Arrays.equals(hash.digest(),read(fd,offset,null)))
            throw new IOException("Incomplete write");
    }
}
