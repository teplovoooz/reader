"""Local build with unpacked Android SDK 35 and JDK 17."""
from pathlib import Path
import subprocess, os, secrets, zipfile
base=Path('.build')
jdk=next((base/'jdk').glob('*/bin'))
tools=base/'tools/android-15'
android=base/'platform/android-35/android.jar'
src=Path('app/src/main')
def run(*args):
    subprocess.run(list(map(str,args)),check=True)
manifest=(src/'AndroidManifest.xml').read_text(encoding='utf8')
(base/'AndroidManifest.xml').write_text(manifest.replace('<manifest ','<manifest package="ru.reader.app" android:versionCode="1" android:versionName="1.0" '),encoding='utf8')
run(tools/'aapt2.exe','compile','--dir',src/'res','-o',base/'res.zip')
run(tools/'aapt2.exe','link','-o',base/'raw.apk','-I',android,'--manifest',base/'AndroidManifest.xml','--min-sdk-version',26,'--target-sdk-version',35,'-A',src/'assets',base/'res.zip')
classes=base/'classes'
classes.mkdir(exist_ok=True)
run(jdk/'javac.exe','-encoding','UTF-8','--release',8,'-classpath',android,'-d',classes,*src.rglob('*.java'))
run(jdk/'java.exe','-cp',tools/'lib/d8.jar','com.android.tools.r8.D8','--min-api',26,'--lib',android,'--output',base,*classes.rglob('*.class'))
with zipfile.ZipFile(base/'raw.apk','a') as z:z.write(base/'classes.dex','classes.dex')
run(tools/'zipalign.exe','-f',4,base/'raw.apk',base/'aligned.apk')
key=base/'reader.jks'
secret=base/'signing.txt'
if not key.exists():
    secret.write_text(secrets.token_hex(24))
    os.environ['READER_PASS']=secret.read_text()
    run(jdk/'keytool.exe','-genkeypair','-keystore',key,'-alias','reader','-storepass:env','READER_PASS','-keyalg','RSA','-keysize',2048,'-validity',10000,'-dname','CN=Reader')
sign=[jdk/'java.exe','-jar',tools/'lib/apksigner.jar']
run(*sign,'sign','--ks',key,'--ks-pass','file:'+str(secret),'--v4-signing-enabled','false','--out','AllRead.apk',base/'aligned.apk')
run(*sign,'verify','--verbose','AllRead.apk')



