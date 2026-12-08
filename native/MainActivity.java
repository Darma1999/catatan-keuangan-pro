package id.minesoftware.catatankeuangan;

import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.WebResourceRequest;
import android.webkit.WebView;
import com.getcapacitor.BridgeActivity;
import com.getcapacitor.BridgeWebViewClient;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginHandle;
import ee.forgr.capacitor.social.login.GoogleProvider;
import ee.forgr.capacitor.social.login.ModifiedMainActivityForSocialLoginPlugin;
import ee.forgr.capacitor.social.login.SocialLoginPlugin;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.util.Iterator;
import org.json.JSONObject;

public class MainActivity extends BridgeActivity implements ModifiedMainActivityForSocialLoginPlugin {

    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(UpdatePlugin.class); // pemasang APK pembaruan (www/pembaruan.js)
        super.onCreate(savedInstanceState);
        WebView wv = bridge.getWebView();
        // Jembatan HTTP sinkron untuk kode Apps Script yang dijalankan di HP (tanpa batasan CORS).
        wv.addJavascriptInterface(new NativeHttp(), "NativeHttp");
        // Link antar-halaman dari kode asli (script.google.com/macros/...) dibuka di tab aplikasi.
        bridge.setWebViewClient(new BridgeWebViewClient(bridge) {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                Uri u = request.getUrl();
                if ("script.google.com".equals(u.getHost()) && u.getPath() != null && u.getPath().startsWith("/macros/s/APLIKASI")) {
                    view.evaluateJavascript("window.bukaUrl && window.bukaUrl(" + JSONObject.quote(u.toString()) + ")", null);
                    return true;
                }
                return super.shouldOverrideUrlLoading(view, request);
            }
        });
    }

    // Login Google dengan izin tambahan (Drive) memerlukan hasil aktivitas diteruskan ke plugin.
    @Override
    public void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode >= GoogleProvider.REQUEST_AUTHORIZE_GOOGLE_MIN && requestCode < GoogleProvider.REQUEST_AUTHORIZE_GOOGLE_MAX) {
            PluginHandle handle = getBridge().getPlugin("SocialLogin");
            if (handle == null) return;
            Plugin plugin = handle.getInstance();
            if (plugin instanceof SocialLoginPlugin) {
                ((SocialLoginPlugin) plugin).handleGoogleLoginIntent(requestCode, data);
            }
        }
    }

    @Override
    public void IHaveModifiedTheMainActivityForTheUseWithSocialLoginPlugin() {}

    /** Permintaan HTTP sinkron: {url, method, headers, body | bodyBase64, responseBase64} */
    public static class NativeHttp {
        @JavascriptInterface
        public String request(String json) {
            JSONObject out = new JSONObject();
            HttpURLConnection c = null;
            try {
                JSONObject req = new JSONObject(json);
                String url = req.getString("url");
                if (!url.startsWith("https://")) throw new Exception("Hanya alamat https yang diizinkan");
                c = (HttpURLConnection) new URL(url).openConnection();
                c.setConnectTimeout(30000);
                c.setReadTimeout(180000);
                String method = req.optString("method", "GET").toUpperCase();
                if ("PATCH".equals(method)) {
                    c.setRequestMethod("POST");
                    c.setRequestProperty("X-HTTP-Method-Override", "PATCH");
                } else {
                    c.setRequestMethod(method);
                }
                JSONObject h = req.optJSONObject("headers");
                if (h != null) {
                    Iterator<String> it = h.keys();
                    while (it.hasNext()) {
                        String k = it.next();
                        c.setRequestProperty(k, h.getString(k));
                    }
                }
                byte[] body = null;
                if (req.has("bodyBase64") && !req.isNull("bodyBase64")) body = Base64.decode(req.getString("bodyBase64"), Base64.DEFAULT);
                else if (req.has("body") && !req.isNull("body")) body = req.getString("body").getBytes(StandardCharsets.UTF_8);
                if (body != null) {
                    c.setDoOutput(true);
                    c.setFixedLengthStreamingMode(body.length);
                    OutputStream os = c.getOutputStream();
                    os.write(body);
                    os.close();
                }
                int status = c.getResponseCode();
                InputStream is = status >= 400 ? c.getErrorStream() : c.getInputStream();
                byte[] data = new byte[0];
                if (is != null) {
                    ByteArrayOutputStream bo = new ByteArrayOutputStream();
                    byte[] buf = new byte[16384];
                    int n;
                    while ((n = is.read(buf)) > 0) bo.write(buf, 0, n);
                    is.close();
                    data = bo.toByteArray();
                }
                out.put("status", status);
                out.put("contentType", c.getContentType() == null ? "" : c.getContentType());
                if (req.optBoolean("responseBase64", false)) out.put("bodyBase64", Base64.encodeToString(data, Base64.NO_WRAP));
                else out.put("body", new String(data, StandardCharsets.UTF_8));
            } catch (Exception e) {
                try {
                    out.put("status", 0);
                    out.put("body", "");
                    out.put("error", String.valueOf(e.getMessage()));
                } catch (Exception ignored) {}
            } finally {
                if (c != null) c.disconnect();
            }
            return out.toString();
        }
    }
}
