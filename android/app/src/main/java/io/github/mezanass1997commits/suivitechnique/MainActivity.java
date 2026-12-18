package io.github.mezanass1997commits.suivitechnique;

import android.Manifest;
import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.view.View;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.Toast;

import androidx.core.content.FileProvider;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;

/**
 * Suivi technique IMACAB for Android: opens the web application hosted on GitHub Pages.
 * The application itself is the web page, so every update of the site reaches the phone
 * without installing a new APK. This shell only adds what a WebView lacks: camera and
 * gallery for the photo of the bon, saving reports in Téléchargements, the back button.
 */
public class MainActivity extends Activity {
    private static final String HOME = BuildConfig.HOME_URL;
    private static final int REQ_FILE = 1, REQ_STORAGE = 2;

    private WebView web;
    private ValueCallback<Uri[]> fileCb;
    private Uri camUri;
    private File camFile;
    private volatile String pageUrl = "";
    private String[] pendingSave;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        FrameLayout root = new FrameLayout(this);
        root.setFitsSystemWindows(true);
        web = new WebView(this);
        root.addView(web, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        setContentView(root);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(false);
        s.setCacheMode(WebSettings.LOAD_DEFAULT);
        s.setUserAgentString(s.getUserAgentString() + " SuiviIMACAB-Android/" + BuildConfig.VERSION_CODE);

        web.addJavascriptInterface(new Bridge(), "SuiviAndroid");
        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                if (isApp(u.toString()) && !u.getPath().endsWith(".apk")) return false;
                openOutside(u);
                return true;
            }

            @Override
            public void onPageStarted(WebView view, String url, android.graphics.Bitmap icon) {
                pageUrl = url == null ? "" : url;
            }

            @Override
            public void onReceivedError(WebView view, WebResourceRequest req, WebResourceError err) {
                if (req.isForMainFrame()) showOffline();
            }
        });
        web.setDownloadListener((url, ua, cd, mime, len) -> openOutside(Uri.parse(url)));
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> cb, FileChooserParams params) {
                return chooseFile(cb, params);
            }
        });

        if (state != null) web.restoreState(state);
        else web.loadUrl(HOME);
    }

    private static boolean isApp(String url) {
        return url != null && url.startsWith(HOME);
    }

    private void openOutside(Uri u) {
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, u));
        } catch (ActivityNotFoundException e) {
            toast("Aucune application pour ouvrir ce lien.");
        }
    }

    private void showOffline() {
        String html = "<!DOCTYPE html><html><head><meta name='viewport' content='width=device-width,initial-scale=1'></head>"
            + "<body style=\"font-family:sans-serif;text-align:center;padding:48px 24px;color:#0f172a\">"
            + "<h2>Pas de connexion</h2><p>La première ouverture de l'application a besoin d'internet. "
            + "Ensuite elle s'ouvre aussi sans réseau.</p>"
            + "<button style=\"font-size:18px;padding:12px 24px;border-radius:8px;border:0;background:#1d64c9;color:#fff\" "
            + "onclick=\"SuiviAndroid.retry()\">Réessayer</button></body></html>";
        web.loadDataWithBaseURL(null, html, "text/html", "utf-8", null);
    }

    /* photo of the bon: camera or gallery; backup import: any file */
    private boolean chooseFile(ValueCallback<Uri[]> cb, WebChromeClient.FileChooserParams params) {
        if (fileCb != null) fileCb.onReceiveValue(null);
        fileCb = cb;
        camUri = null;
        camFile = null;
        boolean image = false;
        for (String t : params.getAcceptTypes()) if (t != null && t.startsWith("image")) image = true;
        Intent pick = new Intent(Intent.ACTION_GET_CONTENT);
        pick.addCategory(Intent.CATEGORY_OPENABLE);
        pick.setType(image ? "image/*" : "*/*");
        Intent chooser = Intent.createChooser(pick, image ? "Photo du bon" : "Choisir un fichier");
        if (image) {
            try {
                File dir = new File(getCacheDir(), "photos");
                dir.mkdirs();
                camFile = new File(dir, "photo_" + System.currentTimeMillis() + ".jpg");
                camUri = FileProvider.getUriForFile(this, getPackageName() + ".files", camFile);
                Intent cam = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
                cam.putExtra(MediaStore.EXTRA_OUTPUT, camUri);
                cam.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
                chooser.putExtra(Intent.EXTRA_INITIAL_INTENTS, new Intent[]{cam});
            } catch (Exception e) {
                camUri = null;
            }
        }
        try {
            startActivityForResult(chooser, REQ_FILE);
        } catch (ActivityNotFoundException e) {
            fileCb.onReceiveValue(null);
            fileCb = null;
            toast("Aucune application pour choisir un fichier.");
        }
        return true;
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req != REQ_FILE || fileCb == null) return;
        Uri[] out = null;
        if (res == RESULT_OK) {
            if (data != null && data.getData() != null) out = new Uri[]{data.getData()};
            else if (data != null && data.getClipData() != null && data.getClipData().getItemCount() > 0) out = new Uri[]{data.getClipData().getItemAt(0).getUri()};
            else if (camUri != null && camFile != null && camFile.length() > 0) out = new Uri[]{camUri};
        }
        fileCb.onReceiveValue(out);
        fileCb = null;
    }

    /* reports (PowerPoint, Excel) and backups: saved in Téléchargements/Suivi technique, then opened */
    private void save(String name, String mime, String b64) {
        String file = name.replaceAll("[\\\\/:*?\"<>|]+", "_");
        if (file.isEmpty()) file = "fichier";
        if (mime == null || mime.isEmpty()) mime = mimeOf(file);
        try {
            byte[] bytes = Base64.decode(b64, Base64.DEFAULT);
            Uri uri;
            if (Build.VERSION.SDK_INT >= 29) {
                ContentResolver cr = getContentResolver();
                ContentValues cv = new ContentValues();
                cv.put(MediaStore.MediaColumns.DISPLAY_NAME, file);
                cv.put(MediaStore.MediaColumns.MIME_TYPE, mime);
                cv.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Suivi technique");
                uri = cr.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, cv);
                if (uri == null) throw new Exception("stockage indisponible");
                try (OutputStream os = cr.openOutputStream(uri)) { os.write(bytes); }
            } else {
                if (checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) != PackageManager.PERMISSION_GRANTED) {
                    pendingSave = new String[]{name, mime, b64};
                    requestPermissions(new String[]{Manifest.permission.WRITE_EXTERNAL_STORAGE}, REQ_STORAGE);
                    return;
                }
                File dir = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), "Suivi technique");
                dir.mkdirs();
                File f = new File(dir, file);
                try (FileOutputStream os = new FileOutputStream(f)) { os.write(bytes); }
                File copy = new File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), file);
                try (FileOutputStream os = new FileOutputStream(copy)) { os.write(bytes); }
                uri = FileProvider.getUriForFile(this, getPackageName() + ".files", copy);
            }
            toast("Enregistré dans Téléchargements/Suivi technique : " + file);
            Intent view = new Intent(Intent.ACTION_VIEW);
            view.setDataAndType(uri, mime);
            view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            try {
                startActivity(Intent.createChooser(view, "Ouvrir " + file));
            } catch (ActivityNotFoundException e) { /* saved, nothing to open it with */ }
        } catch (Exception e) {
            toast("Fichier non enregistré : " + e.getMessage());
        }
    }

    @Override
    public void onRequestPermissionsResult(int req, String[] perms, int[] res) {
        super.onRequestPermissionsResult(req, perms, res);
        if (req != REQ_STORAGE || pendingSave == null) return;
        String[] p = pendingSave;
        pendingSave = null;
        if (res.length > 0 && res[0] == PackageManager.PERMISSION_GRANTED) save(p[0], p[1], p[2]);
        else toast("Fichier non enregistré : autorisation refusée.");
    }

    private static String mimeOf(String f) {
        String n = f.toLowerCase();
        if (n.endsWith(".pptx")) return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
        if (n.endsWith(".xlsx")) return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        if (n.endsWith(".json")) return "application/json";
        return "application/octet-stream";
    }

    private void toast(String t) {
        runOnUiThread(() -> Toast.makeText(this, t, Toast.LENGTH_LONG).show());
    }

    /* window.SuiviAndroid in the page; only answers the application's own pages */
    private class Bridge {
        @JavascriptInterface
        public int version() { return BuildConfig.VERSION_CODE; }

        @JavascriptInterface
        public String versionName() { return BuildConfig.VERSION_NAME; }

        @JavascriptInterface
        public void saveFile(String name, String mime, String b64) {
            if (!isApp(pageUrl)) return;
            runOnUiThread(() -> save(name == null ? "" : name, mime, b64 == null ? "" : b64));
        }

        @JavascriptInterface
        public void retry() {
            runOnUiThread(() -> web.loadUrl(HOME));
        }
    }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack();
        else super.onBackPressed();
    }

    @Override
    protected void onSaveInstanceState(Bundle out) {
        super.onSaveInstanceState(out);
        web.saveState(out);
    }

    @Override
    protected void onResume() {
        super.onResume();
        web.onResume();
    }

    @Override
    protected void onPause() {
        web.onPause();
        super.onPause();
    }
}
