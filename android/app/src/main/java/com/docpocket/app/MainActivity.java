package com.docpocket.app;

import android.app.Activity;
import android.content.ClipData;
import android.content.Intent;
import android.content.pm.ApplicationInfo;
import android.content.pm.PackageManager;
import android.content.res.Configuration;
import android.database.Cursor;
import android.graphics.Color;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.view.View;
import android.view.WindowInsets;
import android.view.WindowInsetsController;
import android.webkit.JavascriptInterface;
import android.webkit.MimeTypeMap;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.window.OnBackInvokedDispatcher;

import org.json.JSONException;
import org.json.JSONObject;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.HashMap;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;

/**
 * DocPocket: a thin native shell around the offline document engine in assets/.
 * The engine is served from a private https origin that never touches the network.
 * Every other URL is blocked, and the app has no INTERNET permission at all.
 */
public class MainActivity extends Activity {
    static final String HOST = "appassets.androidplatform.net";
    static final String BASE = "https://" + HOST + "/";
    static final int REQ_OPEN = 1, REQ_CREATE = 2;
    static final String[] MIMES = {
            "application/pdf",
            "application/msword",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "application/vnd.ms-excel",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "application/vnd.oasis.opendocument.spreadsheet",
            "application/vnd.ms-powerpoint",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "text/*", "image/*", "application/octet-stream"
    };

    private WebView web;
    private boolean pageReady = false;
    private Intent pendingIntent;
    private final Map<String, Uri> fileTokens = new ConcurrentHashMap<>();
    private final Map<String, ByteArrayOutputStream> saveBufs = new ConcurrentHashMap<>();
    private byte[] pendingSaveBytes;
    private String pendingSaveCb;
    private String pendingSaveNote = "Saved";

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        boolean dark = (getResources().getConfiguration().uiMode & Configuration.UI_MODE_NIGHT_MASK) == Configuration.UI_MODE_NIGHT_YES;

        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(dark ? Color.parseColor("#1B2026") : Color.WHITE);
        web = new WebView(this);
        web.setBackgroundColor(dark ? Color.parseColor("#111418") : Color.parseColor("#F4F6F8"));
        root.addView(web, new FrameLayout.LayoutParams(-1, -1));
        setContentView(root);
        setupInsets(root, dark);

        if ((getApplicationInfo().flags & ApplicationInfo.FLAG_DEBUGGABLE) != 0) WebView.setWebContentsDebuggingEnabled(true);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(false);
        s.setSupportZoom(false);
        s.setTextZoom(100);
        s.setMediaPlaybackRequiresUserGesture(true);

        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest req) {
                return serve(req.getUrl());
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                return !HOST.equals(req.getUrl().getHost()); // never navigate anywhere else
            }
        });
        web.addJavascriptInterface(new Bridge(), "Native");

        if (Build.VERSION.SDK_INT >= 33) {
            getOnBackInvokedDispatcher().registerOnBackInvokedCallback(OnBackInvokedDispatcher.PRIORITY_DEFAULT, this::handleBack);
        }

        pendingIntent = getIntent();
        web.loadUrl(BASE + "index.html");
    }

    /** Edge-to-edge (Android 15+): keep content clear of the status bar, navigation bar and keyboard. */
    private void setupInsets(View root, boolean dark) {
        if (Build.VERSION.SDK_INT >= 30) {
            getWindow().setDecorFitsSystemWindows(false);
            WindowInsetsController c = getWindow().getInsetsController();
            if (c != null) {
                int light = WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS | WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS;
                c.setSystemBarsAppearance(dark ? 0 : light, light);
            }
            root.setOnApplyWindowInsetsListener((v, insets) -> {
                android.graphics.Insets b = insets.getInsets(WindowInsets.Type.systemBars() | WindowInsets.Type.ime() | WindowInsets.Type.displayCutout());
                v.setPadding(b.left, b.top, b.right, b.bottom);
                return WindowInsets.CONSUMED;
            });
        } else {
            getWindow().setStatusBarColor(dark ? Color.parseColor("#1B2026") : Color.WHITE);
            getWindow().setNavigationBarColor(dark ? Color.parseColor("#111418") : Color.parseColor("#F4F6F8"));
            if (!dark) root.setSystemUiVisibility(View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR);
        }
    }

    // ---------------- serving the app + opened files ----------------
    private WebResourceResponse serve(Uri url) {
        if (!HOST.equals(url.getHost())) return status(403, "Blocked: DocPocket works offline");
        String path = url.getPath();
        if (path == null || path.equals("/")) path = "/index.html";
        Map<String, String> headers = new HashMap<>();
        headers.put("Cache-Control", "no-store");
        try {
            if (path.startsWith("/__file/")) {
                Uri f = fileTokens.get(path.substring(8));
                if (f == null) return status(404, "Gone");
                InputStream in = getContentResolver().openInputStream(f);
                return new WebResourceResponse("application/octet-stream", null, 200, "OK", headers, in);
            }
            String asset = path.substring(1);
            if (asset.contains("..")) return status(403, "No");
            InputStream in = getAssets().open(asset);
            String mime = mimeOf(asset);
            return new WebResourceResponse(mime, mime.startsWith("text/") ? "utf-8" : null, 200, "OK", headers, in);
        } catch (Exception e) {
            return status(404, "Not found");
        }
    }

    private static WebResourceResponse status(int code, String msg) {
        return new WebResourceResponse("text/plain", "utf-8", code, msg, new HashMap<>(), new ByteArrayInputStream(new byte[0]));
    }

    private static String mimeOf(String name) {
        String n = name.toLowerCase();
        if (n.endsWith(".html")) return "text/html";
        if (n.endsWith(".js") || n.endsWith(".mjs")) return "text/javascript";
        if (n.endsWith(".css")) return "text/css";
        if (n.endsWith(".json")) return "application/json";
        if (n.endsWith(".svg")) return "image/svg+xml";
        if (n.endsWith(".png")) return "image/png";
        if (n.endsWith(".wasm")) return "application/wasm";
        return "application/octet-stream";
    }

    // ---------------- intents ----------------
    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        if (pageReady) handleIntent(intent); else pendingIntent = intent;
    }

    private void handleIntent(Intent it) {
        if (it == null) return;
        Uri uri = null;
        String action = it.getAction();
        if (Intent.ACTION_VIEW.equals(action) || Intent.ACTION_EDIT.equals(action)) uri = it.getData();
        else if (Intent.ACTION_SEND.equals(action)) {
            uri = Build.VERSION.SDK_INT >= 33 ? it.getParcelableExtra(Intent.EXTRA_STREAM, Uri.class) : it.getParcelableExtra(Intent.EXTRA_STREAM);
        }
        if (uri != null) {
            boolean writable = (it.getFlags() & Intent.FLAG_GRANT_WRITE_URI_PERMISSION) != 0;
            openUri(uri, writable);
        }
    }

    private void openUri(Uri uri, boolean writable) {
        String token = UUID.randomUUID().toString();
        fileTokens.put(token, uri);
        JSONObject o = new JSONObject();
        try {
            o.put("token", token);
            o.put("name", displayName(uri));
            o.put("uri", uri.toString());
            o.put("writable", writable);
        } catch (JSONException ignored) { }
        js("App.openNative(" + JSONObject.quote(o.toString()) + ")");
    }

    private String displayName(Uri uri) {
        try (Cursor c = getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst() && !c.isNull(0)) return c.getString(0);
        } catch (Exception ignored) { }
        String seg = uri.getLastPathSegment();
        return seg != null ? seg.substring(seg.lastIndexOf('/') + 1) : "document";
    }

    private void js(String code) {
        runOnUiThread(() -> web.evaluateJavascript(code, null));
    }

    private void callback(String cbId, boolean ok, String message, String uri) {
        JSONObject o = new JSONObject();
        try {
            o.put("ok", ok);
            if (message != null) o.put("message", message);
            if (uri != null) o.put("uri", uri);
        } catch (JSONException ignored) { }
        js("App.cb(" + JSONObject.quote(cbId) + "," + JSONObject.quote(o.toString()) + ")");
    }

    // ---------------- back button ----------------
    private void handleBack() {
        web.evaluateJavascript("window.App ? App.onBack() : 'false'", v -> {
            if (!"\"true\"".equals(v)) finish();
        });
    }

    @SuppressWarnings("deprecation")
    @Override
    public void onBackPressed() {
        handleBack(); // Android 12 and older
    }

    // ---------------- results from the system file pickers ----------------
    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req == REQ_OPEN) {
            if (res == RESULT_OK && data != null && data.getData() != null) {
                Uri uri = data.getData();
                boolean writable = true;
                try {
                    getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION);
                } catch (Exception e) {
                    writable = false;
                    try { getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION); } catch (Exception ignored) { }
                }
                openUri(uri, writable);
            } else js("App.pickCancelled()");
        } else if (req == REQ_CREATE) {
            String cb = pendingSaveCb;
            byte[] bytes = pendingSaveBytes;
            pendingSaveBytes = null;
            pendingSaveCb = null;
            if (cb == null) return;
            if (res == RESULT_OK && data != null && data.getData() != null && bytes != null) {
                Uri uri = data.getData();
                try (OutputStream os = getContentResolver().openOutputStream(uri, "wt")) {
                    if (os == null) throw new IOException("Cannot write");
                    os.write(bytes);
                    try { getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION); } catch (Exception ignored) { }
                    callback(cb, true, pendingSaveNote, uri.toString());
                } catch (Exception e) {
                    callback(cb, false, "Could not save: " + e.getMessage(), null);
                }
            } else callback(cb, false, "Not saved", null);
        }
    }

    private boolean writeTo(Uri uri, byte[] bytes) {
        for (String mode : new String[]{"wt", "rwt"}) {
            try (OutputStream os = getContentResolver().openOutputStream(uri, mode)) {
                if (os == null) continue;
                os.write(bytes);
                return true;
            } catch (Exception ignored) { }
        }
        return false;
    }

    /** Methods JavaScript can call as window.Native.* (they run on a background thread). */
    class Bridge {
        @JavascriptInterface
        public void ready() {
            runOnUiThread(() -> {
                pageReady = true;
                Intent it = pendingIntent;
                pendingIntent = null;
                handleIntent(it);
            });
        }

        @JavascriptInterface
        public void pickFile() {
            runOnUiThread(() -> {
                Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                i.setType("*/*");
                i.putExtra(Intent.EXTRA_MIME_TYPES, MIMES);
                i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
                startActivityForResult(i, REQ_OPEN);
            });
        }

        @JavascriptInterface
        public void openUri(String uriStr) {
            Uri uri = Uri.parse(uriStr);
            try (InputStream in = getContentResolver().openInputStream(uri)) {
                if (in == null) throw new IOException();
            } catch (Exception e) {
                JSONObject o = new JSONObject();
                try { o.put("error", "This file was moved or deleted, or permission expired. Please open it again."); o.put("uri", uriStr); } catch (JSONException ignored) { }
                js("App.openNative(" + JSONObject.quote(o.toString()) + ")");
                return;
            }
            boolean writable = checkCallingOrSelfUriPermission(uri, Intent.FLAG_GRANT_WRITE_URI_PERMISSION) == PackageManager.PERMISSION_GRANTED;
            MainActivity.this.openUri(uri, writable);
        }

        @JavascriptInterface
        public String saveBegin() {
            String t = UUID.randomUUID().toString();
            saveBufs.put(t, new ByteArrayOutputStream());
            return t;
        }

        @JavascriptInterface
        public void saveChunk(String token, String b64) {
            ByteArrayOutputStream b = saveBufs.get(token);
            if (b == null) return;
            byte[] d = Base64.decode(b64, Base64.NO_WRAP);
            b.write(d, 0, d.length);
        }

        /** target = uri to overwrite ('' = always ask where to save). */
        @JavascriptInterface
        public void saveEnd(String token, String name, String mime, String target, String cbId) {
            ByteArrayOutputStream b = saveBufs.remove(token);
            if (b == null) { callback(cbId, false, "Nothing to save", null); return; }
            byte[] bytes = b.toByteArray();
            if (target != null && !target.isEmpty()) {
                Uri uri = Uri.parse(target);
                if (writeTo(uri, bytes)) { callback(cbId, true, "Saved", target); return; }
            }
            final boolean wasReadOnly = target != null && !target.isEmpty();
            runOnUiThread(() -> {
                pendingSaveBytes = bytes;
                pendingSaveCb = cbId;
                pendingSaveNote = wasReadOnly ? "Original was read-only, so a copy was saved" : "Saved";
                Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                i.setType(mime == null || mime.isEmpty() ? "application/octet-stream" : mime);
                i.putExtra(Intent.EXTRA_TITLE, name);
                startActivityForResult(i, REQ_CREATE);
            });
        }

        @JavascriptInterface
        public void share(String token, String name, String mime) {
            ByteArrayOutputStream b = saveBufs.remove(token);
            if (b == null) return;
            try {
                File dir = new File(getCacheDir(), "share");
                if (!dir.exists() && !dir.mkdirs()) throw new IOException("cache");
                File[] old = dir.listFiles();
                if (old != null) for (File f : old) //noinspection ResultOfMethodCallIgnored
                    f.delete();
                String safe = new File(name).getName();
                if (safe.isEmpty()) safe = "document";
                try (FileOutputStream fo = new FileOutputStream(new File(dir, safe))) { b.writeTo(fo); }
                Uri u = new Uri.Builder().scheme("content").authority(ShareProvider.AUTHORITY).appendPath(safe).build();
                String type = mime;
                if (type == null || type.isEmpty() || type.equals("application/octet-stream")) {
                    String ext = MimeTypeMap.getFileExtensionFromUrl(safe);
                    String guess = ext == null ? null : MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext.toLowerCase());
                    type = guess != null ? guess : "application/octet-stream";
                }
                Intent send = new Intent(Intent.ACTION_SEND);
                send.setType(type);
                send.putExtra(Intent.EXTRA_STREAM, u);
                send.setClipData(ClipData.newRawUri(safe, u));
                send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                runOnUiThread(() -> startActivity(Intent.createChooser(send, "Share " + new File(name).getName())));
            } catch (Exception e) {
                js("App.toast && 0");
            }
        }
    }
}
