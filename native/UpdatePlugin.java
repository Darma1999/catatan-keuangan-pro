package id.minesoftware.catatankeuangan;

import android.content.Intent;
import android.net.Uri;
import android.os.Build;
import android.provider.Settings;
import androidx.core.content.FileProvider;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import java.io.File;

/**
 * Pemasang APK pembaruan (dipakai www/pembaruan.js).
 * APK diunduh ke folder data aplikasi (files/upd/), lalu installer Android dibuka lewat FileProvider.
 * APK baru ditandatangani kunci yang sama sehingga terpasang menimpa versi lama.
 */
@CapacitorPlugin(name = "CKUpdate")
public class UpdatePlugin extends Plugin {

    private boolean bolehPasang() {
        return Build.VERSION.SDK_INT < Build.VERSION_CODES.O || getContext().getPackageManager().canRequestPackageInstalls();
    }

    @PluginMethod
    public void canInstall(PluginCall call) {
        JSObject r = new JSObject();
        r.put("ok", bolehPasang());
        call.resolve(r);
    }

    @PluginMethod
    public void install(PluginCall call) {
        String path = call.getString("path");
        if (path == null || path.isEmpty()) { call.reject("path APK kosong"); return; }
        if (path.startsWith("file:")) path = Uri.parse(path).getPath();
        File f = new File(path);
        if (!f.exists()) { call.reject("file APK tidak ditemukan"); return; }
        try {
            if (!bolehPasang()) {
                Intent s = new Intent(Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES, Uri.parse("package:" + getContext().getPackageName()));
                s.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
                getActivity().startActivity(s);
                JSObject r = new JSObject(); r.put("perm", false); call.resolve(r);
                return;
            }
            Uri u = FileProvider.getUriForFile(getContext(), getContext().getPackageName() + ".fileprovider", f);
            Intent i = new Intent(Intent.ACTION_VIEW);
            i.setDataAndType(u, "application/vnd.android.package-archive");
            i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);
            getActivity().startActivity(i);
            JSObject r = new JSObject(); r.put("perm", true); call.resolve(r);
        } catch (Exception e) {
            call.reject("gagal membuka installer: " + e.getMessage());
        }
    }
}
