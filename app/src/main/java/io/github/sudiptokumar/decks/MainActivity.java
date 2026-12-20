package io.github.sudiptokumar.decks;

import android.content.ComponentName;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.content.ContentValues;
import android.content.pm.ActivityInfo;
import android.graphics.Color;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.graphics.Rect;
import android.graphics.RectF;
import android.graphics.pdf.PdfDocument;
import android.net.Uri;
import android.os.Bundle;
import android.os.Build;
import android.os.Environment;
import android.provider.MediaStore;
import android.database.Cursor;
import org.json.JSONArray;
import org.json.JSONObject;
import android.util.Base64;
import android.view.View;
import android.view.WindowManager;
import android.webkit.JavascriptInterface;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.appcompat.app.AppCompatActivity;

import java.io.ByteArrayInputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.RandomAccessFile;
import java.io.OutputStream;
import java.net.URLDecoder;
import java.nio.charset.StandardCharsets;
import java.util.Locale;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * Hosts the offline presentation viewer and mediates access to Android document storage.
 *
 * <p>The WebView runs only bundled assets. {@link NativeBridge} exposes narrowly scoped
 * operations for reading the selected PPTX, persisting recent-file references, and saving
 * rendered slide images.</p>
 */
public class MainActivity extends AppCompatActivity {
    private static final String ASSET_HOST = "appassets.androidplatform.net";
    private static final int CHUNK_SIZE = 48 * 1024;

    private WebView webView;
    private File activeDocument;
    private String activeDocumentName = "";
    private Uri activeDocumentUri;
    private boolean pageReady = false;
    private boolean presenting = false;
    private final ExecutorService ioExecutor = Executors.newSingleThreadExecutor();
    private ActivityResultLauncher<String[]> documentPicker;

    /** Initializes the local WebView viewer and registers the system document picker. */
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().setStatusBarColor(Color.rgb(23, 25, 22));
        getWindow().setNavigationBarColor(Color.rgb(23, 25, 22));
        getWindow().getDecorView().setSystemUiVisibility(0);

        documentPicker = registerForActivityResult(
                new ActivityResultContracts.OpenDocument(), this::onDocumentSelected);

        webView = new WebView(this);
        webView.setBackgroundColor(Color.rgb(23, 25, 22));
        webView.setLayerType(View.LAYER_TYPE_HARDWARE, null);
        WebSettings settings = webView.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(false);
        settings.setAllowFileAccess(false);
        settings.setAllowContentAccess(false);
        settings.setSupportZoom(false);
        settings.setBuiltInZoomControls(false);
        settings.setDisplayZoomControls(false);
        settings.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        settings.setJavaScriptCanOpenWindowsAutomatically(false);
        settings.setMediaPlaybackRequiresUserGesture(true);
        webView.addJavascriptInterface(new NativeBridge(), "DecksNative");
        webView.setWebViewClient(new LocalAssetClient());
        setContentView(webView);
        webView.loadUrl("https://" + ASSET_HOST + "/assets/viewer/index.html");

        if (getIntent() != null && Intent.ACTION_VIEW.equals(getIntent().getAction())) {
            Uri uri = getIntent().getData();
            if (uri != null) onDocumentSelected(uri);
        }
    }

    /** Handles a PPTX file tap while Decks is already running. */
    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        if (intent != null && Intent.ACTION_VIEW.equals(intent.getAction()) && intent.getData() != null) {
            onDocumentSelected(intent.getData());
        }
    }

    /** Copies a selected document into the app cache so the renderer can read it in chunks. */
    private void onDocumentSelected(Uri uri) {
        if (uri == null) return;
        try { getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION); }
        catch (Exception ignored) { /* Some document providers do not offer persistable grants. */ }
        ioExecutor.execute(() -> {
            File target = new File(getCacheDir(), "current-presentation.pptx");
            try (InputStream input = getContentResolver().openInputStream(uri);
                 FileOutputStream output = new FileOutputStream(target)) {
                if (input == null) throw new IllegalStateException("Unable to open this document.");
                byte[] buffer = new byte[32 * 1024];
                int read;
                while ((read = input.read(buffer)) != -1) output.write(buffer, 0, read);
                if (target.length() < 4) throw new IllegalArgumentException("The selected file is empty or invalid.");
                activeDocument = target;
                activeDocumentName = queryDisplayName(uri);
                activeDocumentUri = uri;
                runOnUiThread(this::notifyDocumentReady);
            } catch (Exception exception) {
                runOnUiThread(() -> Toast.makeText(this,
                        "Couldn't open presentation: " + safeMessage(exception), Toast.LENGTH_LONG).show());
            }
        });
    }

    /** Notifies the page once both the document copy and the viewer page are ready. */
    private void notifyDocumentReady() {
        if (!pageReady || webView == null || activeDocument == null || !activeDocument.exists()) return;
        String name = org.json.JSONObject.quote(activeDocumentName);
        webView.evaluateJavascript("window.Decks && window.Decks.openNativeDocument(" + name + "," + activeDocument.length() + ")", null);
    }

    /** Returns the provider-supplied display name, with a URI-derived fallback. */
    private String queryDisplayName(Uri uri) {
        try (Cursor cursor = getContentResolver().query(uri, new String[]{android.provider.OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (cursor != null && cursor.moveToFirst()) {
                int column = cursor.getColumnIndex(android.provider.OpenableColumns.DISPLAY_NAME);
                if (column >= 0) { String value = cursor.getString(column); if (value != null && !value.trim().isEmpty()) return value; }
            }
        } catch (Exception ignored) { }
        String name = uri.getLastPathSegment();
        if (name == null || name.trim().isEmpty()) name = "Presentation.pptx";
        int slash = name.lastIndexOf('/');
        return slash >= 0 ? name.substring(slash + 1) : name;
    }

    /** Loads the small, device-local list of recently opened document references. */
    private JSONArray getRecentDocuments() {
        try { return new JSONArray(getPreferences(MODE_PRIVATE).getString("recent_documents", "[]")); }
        catch (Exception ignored) { return new JSONArray(); }
    }

    /** Moves the active document to the front of history and retains at most five entries. */
    private void recordRecentDocument() {
        if (activeDocumentUri == null || activeDocumentName == null || activeDocumentName.isEmpty()) return;
        JSONArray previous = getRecentDocuments();
        JSONArray next = new JSONArray();
        JSONObject current = new JSONObject();
        try {
            current.put("uri", activeDocumentUri.toString());
            current.put("name", activeDocumentName);
            current.put("openedAt", System.currentTimeMillis());
            next.put(current);
            for (int i = 0; i < previous.length() && next.length() < 5; i++) {
                JSONObject entry = previous.optJSONObject(i);
                if (entry == null || activeDocumentUri.toString().equals(entry.optString("uri"))) continue;
                next.put(entry);
            }
            getPreferences(MODE_PRIVATE).edit().putString("recent_documents", next.toString()).apply();
        } catch (Exception ignored) { }
    }

    /** Reopens a persisted URI or asks the user to locate the document if access was lost. */
    private void reopenRecentDocument(String value) {
        Uri uri;
        try { uri = Uri.parse(value); }
        catch (Exception exception) { uri = null; }
        if (uri == null) { documentPicker.launch(new String[]{"application/vnd.openxmlformats-officedocument.presentationml.presentation", "application/octet-stream", "*/*"}); return; }
        try (InputStream input = getContentResolver().openInputStream(uri)) {
            if (input == null) throw new IllegalStateException("File is no longer available");
            onDocumentSelected(uri);
        } catch (Exception exception) {
            Toast.makeText(this, "That file is no longer accessible. Please select it again.", Toast.LENGTH_LONG).show();
            documentPicker.launch(new String[]{"application/vnd.openxmlformats-officedocument.presentationml.presentation", "application/octet-stream", "*/*"});
        }
    }

    /** Supplies a readable fallback when an exception has no message. */
    private String safeMessage(Exception exception) {
        String message = exception.getMessage();
        return message == null ? "Unknown error" : message;
    }

    /** JavaScript bridge for the viewer's document, theme, navigation, and export operations. */
    private final class NativeBridge {
        private PdfDocument pdfDocument;
        private int pdfPageCount;
        private String pdfName = "Presentation";

        /** Opens an allowlisted developer link (GitHub or portfolio) in the browser. */
        @JavascriptInterface
        public void openUrl(String key) {
            String url;
            if ("github".equals(key)) url = "https://github.com/SudiptoKumar/Decks";
            else if ("profile".equals(key)) url = "https://github.com/SudiptoKumar";
            else if ("portfolio".equals(key)) url = "https://sudiptokumar.vercel.app";
            else return;
            runOnUiThread(() -> {
                try {
                    startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url)));
                } catch (Exception exception) {
                    Toast.makeText(MainActivity.this, "No browser is available to open this link.", Toast.LENGTH_SHORT).show();
                }
            });
        }

        /** Returns whether the launcher alias (home-screen icon) is enabled. */
        @JavascriptInterface
        public boolean getLauncherVisible() {
            ComponentName alias = new ComponentName(MainActivity.this,
                    "io.github.sudiptokumar.decks.LauncherAlias");
            int state = getPackageManager().getComponentEnabledSetting(alias);
            return state != PackageManager.COMPONENT_ENABLED_STATE_DISABLED;
        }

        /** Shows or hides the home-screen icon without killing the running app. */
        @JavascriptInterface
        public void setLauncherVisible(boolean visible) {
            ComponentName alias = new ComponentName(MainActivity.this,
                    "io.github.sudiptokumar.decks.LauncherAlias");
            getPackageManager().setComponentEnabledSetting(alias,
                    visible ? PackageManager.COMPONENT_ENABLED_STATE_ENABLED
                            : PackageManager.COMPONENT_ENABLED_STATE_DISABLED,
                    PackageManager.DONT_KILL_APP);
            getPreferences(MODE_PRIVATE).edit().putBoolean("launcher_visible", visible).apply();
        }

        /** Enters or leaves immersive presentation mode (bars hidden, screen kept on). */
        @JavascriptInterface
        public void setPresentationMode(boolean active) {
            runOnUiThread(() -> {
                presenting = active;
                setRequestedOrientation(active
                        ? ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE
                        : ActivityInfo.SCREEN_ORIENTATION_UNSPECIFIED);
                applySystemBars();
            });
        }

        /** Launches Android's document picker for PowerPoint files. */
        @JavascriptInterface
        public void openDocument() {
            runOnUiThread(() -> documentPicker.launch(new String[]{
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    "application/octet-stream",
                    "*/*"
            }));
        }

        /** Returns recent-file metadata as JSON; document contents are never stored here. */
        @JavascriptInterface
        public String getRecentDocuments() { return MainActivity.this.getRecentDocuments().toString(); }

        /** Records the active document after the viewer has opened it successfully. */
        @JavascriptInterface
        public void markDocumentOpened() { recordRecentDocument(); }

        /** Reopens a recent document URI on the Android UI thread. */
        @JavascriptInterface
        public void reopenRecent(String uri) {
            runOnUiThread(() -> reopenRecentDocument(uri));
        }

        /** Returns the byte length of the cached presentation, or zero when unavailable. */
        @JavascriptInterface
        public long getDocumentSize() {
            File file = activeDocument;
            return file != null && file.exists() ? file.length() : 0L;
        }

        /** Returns the display name of the active presentation. */
        @JavascriptInterface
        public String getDocumentName() {
            return activeDocumentName;
        }

        /**
         * Reads a bounded byte range from the cached PPTX and returns it as Base64.
         *
         * @param offset zero-based byte offset in the document
         * @param requestedLength requested byte count, capped at {@value #CHUNK_SIZE}
         * @return Base64 data, or an empty string when the range cannot be read
         */
        @JavascriptInterface
        public String readDocumentChunk(long offset, int requestedLength) {
            File file = activeDocument;
            if (file == null || !file.exists() || offset < 0 || requestedLength < 1 || requestedLength > CHUNK_SIZE) return "";
            try (RandomAccessFile input = new RandomAccessFile(file, "r")) {
                if (offset >= input.length()) return "";
                int length = (int) Math.min(Math.min((long) requestedLength, CHUNK_SIZE), input.length() - offset);
                byte[] bytes = new byte[length];
                input.seek(offset);
                input.readFully(bytes);
                return Base64.encodeToString(bytes, Base64.NO_WRAP);
            } catch (Exception exception) {
                return "";
            }
        }

        /** Returns the saved interface theme. */
        @JavascriptInterface
        public String getTheme() {
            return getPreferences(MODE_PRIVATE).getString("theme", "dark");
        }

        /** Persists a supported theme and updates Android system-bar colors. */
        @JavascriptInterface
        public void setTheme(String theme) {
            if ("light".equals(theme) || "dark".equals(theme)) {
                getPreferences(MODE_PRIVATE).edit().putString("theme", theme).apply();
                runOnUiThread(() -> {
                    boolean light = "light".equals(theme);
                    int background = light ? Color.rgb(243, 240, 231) : Color.rgb(23, 25, 22);
                    if (webView != null) webView.setBackgroundColor(background);
                    applySystemBars();
                });
            }
        }

        /**
         * Captures the requested slide rectangle from the WebView and saves it through MediaStore.
         * Coordinates are supplied in CSS pixels and converted to the WebView's bitmap scale.
         *
         * @param requestId renderer request identifier used to return the result to JavaScript
         * @param folderName sanitized presentation folder name
         * @param fileName sanitized slide image filename
         * @param format requested image format ({@code png} or {@code jpg})
         * @param x slide left coordinate in CSS pixels
         * @param y slide top coordinate in CSS pixels
         * @param width slide width in CSS pixels
         * @param height slide height in CSS pixels
         * @param viewportWidth CSS viewport width used for coordinate conversion
         */
        @JavascriptInterface
        public void captureSlideImage(String requestId, String folderName, String fileName, String format,
                                      double x, double y, double width, double height, double viewportWidth) {
            runOnUiThread(() -> {
                String result = "ERROR:Could not capture this slide.";
                Bitmap cropped = null;
                try {
                    cropped = captureRectBitmap(x, y, width, height, viewportWidth);
                    result = saveBitmap(cropped, folderName, fileName, "jpg".equalsIgnoreCase(format) ? Bitmap.CompressFormat.JPEG : Bitmap.CompressFormat.PNG);
                } catch (Exception exception) {
                    result = "ERROR:" + safeMessage(exception);
                } finally {
                    if (cropped != null && !cropped.isRecycled()) cropped.recycle();
                }
                String safeId = org.json.JSONObject.quote(requestId == null ? "" : requestId);
                String safeResult = org.json.JSONObject.quote(result);
                if (webView != null) webView.evaluateJavascript("window.Decks && window.Decks.onNativeCaptureResult(" + safeId + "," + safeResult + ")", null);
            });
        }


        /** Crops the WebView drawing surface to a CSS-pixel rectangle. */
        private Bitmap captureRectBitmap(double x, double y, double width, double height, double viewportWidth) {
            if (webView == null || width <= 0 || height <= 0 || viewportWidth <= 0) throw new IllegalArgumentException("Slide dimensions are invalid.");
            float scale = webView.getWidth() / (float) viewportWidth;
            Bitmap full = Bitmap.createBitmap(webView.getWidth(), webView.getHeight(), Bitmap.Config.ARGB_8888);
            try {
                webView.draw(new Canvas(full));
                int left = Math.max(0, Math.min(full.getWidth() - 1, (int) Math.floor(x * scale)));
                int top = Math.max(0, Math.min(full.getHeight() - 1, (int) Math.floor(y * scale)));
                int right = Math.max(left + 1, Math.min(full.getWidth(), (int) Math.ceil((x + width) * scale)));
                int bottom = Math.max(top + 1, Math.min(full.getHeight(), (int) Math.ceil((y + height) * scale)));
                return Bitmap.createBitmap(full, left, top, right - left, bottom - top);
            } finally {
                full.recycle();
            }
        }

        /** Starts a full-slide PDF export; pages are added with captureSlideToPdf. */
        @JavascriptInterface
        public String beginPdfExport(String presentationName) {
            try {
                cancelPdfExport();
                pdfDocument = new PdfDocument();
                pdfPageCount = 0;
                pdfName = safePathPart(presentationName, "Presentation");
                return "OK";
            } catch (Exception exception) {
                return "ERROR:" + safeMessage(exception);
            }
        }

        /**
         * Captures one complete slide rectangle and adds it as a full PDF page at
         * the slide's aspect ratio, with no app header, controls, or cropping.
         */
        @JavascriptInterface
        public void captureSlideToPdf(String requestId, double x, double y, double width, double height, double viewportWidth) {
            runOnUiThread(() -> {
                String result = "ERROR:Could not add this slide to the PDF.";
                Bitmap cropped = null;
                try {
                    if (pdfDocument == null) throw new IllegalStateException("PDF export has not started.");
                    cropped = captureRectBitmap(x, y, width, height, viewportWidth);
                    int pageWidth = 960;
                    int pageHeight = Math.max(1, Math.round(pageWidth * (float) cropped.getHeight() / cropped.getWidth()));
                    PdfDocument.Page page = pdfDocument.startPage(
                            new PdfDocument.PageInfo.Builder(pageWidth, pageHeight, ++pdfPageCount).create());
                    Paint paint = new Paint(Paint.FILTER_BITMAP_FLAG);
                    page.getCanvas().drawBitmap(cropped, null, new RectF(0, 0, pageWidth, pageHeight), paint);
                    pdfDocument.finishPage(page);
                    result = "OK";
                } catch (Exception exception) {
                    result = "ERROR:" + safeMessage(exception);
                } finally {
                    if (cropped != null && !cropped.isRecycled()) cropped.recycle();
                }
                String safeId = org.json.JSONObject.quote(requestId == null ? "" : requestId);
                String safeResult = org.json.JSONObject.quote(result);
                if (webView != null) webView.evaluateJavascript("window.Decks && window.Decks.onNativeCaptureResult(" + safeId + "," + safeResult + ")", null);
            });
        }

        /** Writes the finished PDF to Downloads/Decks/<Presentation Name>.pdf. */
        @JavascriptInterface
        public String finishPdfExport() {
            try {
                if (pdfDocument == null || pdfPageCount == 0) throw new IllegalStateException("No slides were added to the PDF.");
                String safeName = pdfName.toLowerCase(Locale.ROOT).endsWith(".pdf") ? pdfName : pdfName + ".pdf";
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues values = new ContentValues();
                    values.put(MediaStore.MediaColumns.DISPLAY_NAME, safeName);
                    values.put(MediaStore.MediaColumns.MIME_TYPE, "application/pdf");
                    values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Decks");
                    values.put(MediaStore.MediaColumns.IS_PENDING, 1);
                    Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                    if (uri == null) throw new IllegalStateException("Android could not create the PDF file.");
                    try (OutputStream output = getContentResolver().openOutputStream(uri)) {
                        if (output == null) throw new IllegalStateException("Could not open the PDF file.");
                        pdfDocument.writeTo(output);
                    } catch (Exception error) {
                        getContentResolver().delete(uri, null, null);
                        throw error;
                    }
                    ContentValues ready = new ContentValues();
                    ready.put(MediaStore.MediaColumns.IS_PENDING, 0);
                    getContentResolver().update(uri, ready, null, null);
                } else {
                    File downloads = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
                    File directory = new File(downloads, "Decks");
                    if (!directory.exists() && !directory.mkdirs()) throw new IllegalStateException("Could not create the Downloads folder.");
                    try (FileOutputStream output = new FileOutputStream(new File(directory, safeName))) {
                        pdfDocument.writeTo(output);
                    }
                }
                return "OK";
            } catch (Exception exception) {
                return "ERROR:" + safeMessage(exception);
            } finally {
                cancelPdfExport();
            }
        }

        /** Discards an unfinished PDF export. */
        @JavascriptInterface
        public void cancelPdfExport() {
            if (pdfDocument != null) {
                try { pdfDocument.close(); } catch (Exception ignored) {}
                pdfDocument = null;
            }
            pdfPageCount = 0;
        }

        /** Writes a bitmap through MediaStore on modern Android, or Downloads on older versions. */
        private String saveBitmap(Bitmap bitmap, String folderName, String fileName, Bitmap.CompressFormat format) throws Exception {
            String safeFolder = safePathPart(folderName, "Presentation");
            String safeName = safePathPart(fileName, format == Bitmap.CompressFormat.JPEG ? "slide.jpg" : "slide.png");
            String mime = format == Bitmap.CompressFormat.JPEG ? "image/jpeg" : "image/png";
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                ContentValues values = new ContentValues();
                values.put(MediaStore.MediaColumns.DISPLAY_NAME, safeName);
                values.put(MediaStore.MediaColumns.MIME_TYPE, mime);
                values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Decks/" + safeFolder);
                values.put(MediaStore.MediaColumns.IS_PENDING, 1);
                Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                if (uri == null) throw new IllegalStateException("Android could not create the output file.");
                try (OutputStream output = getContentResolver().openOutputStream(uri)) {
                    if (output == null || !bitmap.compress(format, 92, output)) throw new IllegalStateException("Image encoding failed.");
                } catch (Exception error) { getContentResolver().delete(uri, null, null); throw error; }
                ContentValues ready = new ContentValues(); ready.put(MediaStore.MediaColumns.IS_PENDING, 0);
                getContentResolver().update(uri, ready, null, null);
                return "OK";
            }
            File downloads = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
            File directory = new File(new File(downloads, "Decks"), safeFolder);
            if (!directory.exists() && !directory.mkdirs()) throw new IllegalStateException("Could not create the Downloads folder.");
            try (FileOutputStream output = new FileOutputStream(new File(directory, safeName))) {
                if (!bitmap.compress(format, 92, output)) throw new IllegalStateException("Image encoding failed.");
            }
            return "OK";
        }

        /** Saves a renderer-produced image data URL to the app's Downloads/Decks folder. */
        @JavascriptInterface
        public String saveExportedImage(String dataUrl, String folderName, String fileName) {
            try {
                if (dataUrl == null || !dataUrl.startsWith("data:image/")) return "ERROR:Invalid image data.";
                int comma = dataUrl.indexOf(',');
                if (comma < 0) return "ERROR:Invalid image data.";
                byte[] bytes = Base64.decode(dataUrl.substring(comma + 1), Base64.DEFAULT);
                if (bytes.length == 0 || bytes.length > 40 * 1024 * 1024) return "ERROR:Image is empty or too large.";
                String safeFolder = safePathPart(folderName, "Presentation");
                String safeName = safePathPart(fileName, "slide.png");
                String mime = safeName.toLowerCase(Locale.ROOT).endsWith(".jpg") ? "image/jpeg" : "image/png";
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues values = new ContentValues();
                    values.put(MediaStore.MediaColumns.DISPLAY_NAME, safeName);
                    values.put(MediaStore.MediaColumns.MIME_TYPE, mime);
                    values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Decks/" + safeFolder);
                    values.put(MediaStore.MediaColumns.IS_PENDING, 1);
                    Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                    if (uri == null) return "ERROR:Android could not create the output file.";
                    try (OutputStream output = getContentResolver().openOutputStream(uri)) {
                        if (output == null) throw new IllegalStateException("Could not open output file.");
                        output.write(bytes);
                    } catch (Exception error) {
                        getContentResolver().delete(uri, null, null);
                        throw error;
                    }
                    ContentValues ready = new ContentValues(); ready.put(MediaStore.MediaColumns.IS_PENDING, 0);
                    getContentResolver().update(uri, ready, null, null);
                    return "OK";
                }
                File downloads = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
                File directory = new File(new File(downloads, "Decks"), safeFolder);
                if (!directory.exists() && !directory.mkdirs()) return "ERROR:Could not create the Downloads folder.";
                try (FileOutputStream output = new FileOutputStream(new File(directory, safeName))) { output.write(bytes); }
                return "OK";
            } catch (Exception exception) {
                return "ERROR:" + safeMessage(exception);
            }
        }

        /** Removes path separators and invalid filename characters from user-controlled names. */
        private String safePathPart(String value, String fallback) {
            String safe = value == null ? "" : value.replaceAll("[\\/:*?\"<>|\\p{Cntrl}]", "_").trim();
            while (safe.startsWith(".")) safe = safe.substring(1);
            if (safe.isEmpty()) safe = fallback;
            return safe.length() > 100 ? safe.substring(0, 100) : safe;
        }

        /** Returns the WebView interface to the dashboard. */
        @JavascriptInterface
        public void closeViewer() {
            runOnUiThread(() -> {
                if (webView != null) webView.evaluateJavascript("window.Decks && window.Decks.returnHome()", null);
            });
        }
    }

    /** Serves bundled viewer assets from a synthetic HTTPS origin and blocks other hosts. */
    private final class LocalAssetClient extends WebViewClient {
        @Override
        public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
            Uri uri = request.getUrl();
            if (!ASSET_HOST.equals(uri.getHost()) || !"https".equals(uri.getScheme())) {
                return blockedResponse();
            }
            String path;
            try {
                path = URLDecoder.decode(uri.getPath(), StandardCharsets.UTF_8.name());
            } catch (Exception exception) {
                return blockedResponse();
            }
            if (path == null || !path.startsWith("/assets/") || path.contains("..") || path.contains("\\")) {
                return blockedResponse();
            }
            String assetPath = path.substring("/assets/".length());
            try {
                InputStream stream = getAssets().open(assetPath);
                return new WebResourceResponse(mimeType(assetPath), "UTF-8", 200, "OK", java.util.Collections.emptyMap(), stream);
            } catch (Exception exception) {
                return new WebResourceResponse("text/plain", "UTF-8", 404, "Not Found", java.util.Collections.emptyMap(),
                        new ByteArrayInputStream(("Missing local asset: " + assetPath).getBytes(StandardCharsets.UTF_8)));
            }
        }

        @Override
        public void onPageFinished(WebView view, String url) {
            super.onPageFinished(view, url);
            pageReady = true;
            notifyDocumentReady();
        }

        @Override
        public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
            return !ASSET_HOST.equals(request.getUrl().getHost());
        }
    }

    /** Returns a local response for requests that are outside the bundled asset origin. */
    private WebResourceResponse blockedResponse() {
        return new WebResourceResponse("text/plain", "UTF-8", 403, "Blocked", java.util.Collections.emptyMap(),
                new ByteArrayInputStream("Network access disabled".getBytes(StandardCharsets.UTF_8)));
    }

    /** Maps supported local asset extensions to the MIME types expected by WebView. */
    private String mimeType(String path) {
        String lower = path.toLowerCase(Locale.ROOT);
        if (lower.endsWith(".html")) return "text/html";
        if (lower.endsWith(".js")) return "application/javascript";
        if (lower.endsWith(".css")) return "text/css";
        if (lower.endsWith(".svg")) return "image/svg+xml";
        if (lower.endsWith(".png")) return "image/png";
        if (lower.endsWith(".woff2")) return "font/woff2";
        return "application/octet-stream";
    }

    /** Applies immersive bars while presenting, otherwise the saved theme's bars. */
    private void applySystemBars() {
        View decor = getWindow().getDecorView();
        if (presenting) {
            getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
            decor.setSystemUiVisibility(View.SYSTEM_UI_FLAG_IMMERSIVE_STICKY
                    | View.SYSTEM_UI_FLAG_FULLSCREEN
                    | View.SYSTEM_UI_FLAG_HIDE_NAVIGATION
                    | View.SYSTEM_UI_FLAG_LAYOUT_FULLSCREEN
                    | View.SYSTEM_UI_FLAG_LAYOUT_HIDE_NAVIGATION
                    | View.SYSTEM_UI_FLAG_LAYOUT_STABLE);
            return;
        }
        getWindow().clearFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
        boolean light = "light".equals(getPreferences(MODE_PRIVATE).getString("theme", "dark"));
        int background = light ? Color.rgb(243, 240, 231) : Color.rgb(23, 25, 22);
        getWindow().setStatusBarColor(background);
        getWindow().setNavigationBarColor(background);
        decor.setSystemUiVisibility(light
                ? View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR : 0);
    }

    @Override
    public void onWindowFocusChanged(boolean hasFocus) {
        super.onWindowFocusChanged(hasFocus);
        if (hasFocus && presenting) applySystemBars();
    }

    /** Gives the viewer's open dialog and presentation screen first chance to handle Back. */
    @Override
    public void onBackPressed() {
        if (webView != null) {
            webView.evaluateJavascript("window.Decks && window.Decks.handleBack()", result -> {
                if ("false".equals(result)) finish();
            });
        } else {
            super.onBackPressed();
        }
    }

    /** Releases the WebView and stops background document I/O when the activity is destroyed. */
    @Override
    protected void onDestroy() {
        if (webView != null) {
            webView.removeJavascriptInterface("DecksNative");
            webView.stopLoading();
            webView.loadUrl("about:blank");
            webView.destroy();
            webView = null;
        }
        ioExecutor.shutdownNow();
        super.onDestroy();
    }
}
