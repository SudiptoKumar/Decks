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
import android.animation.ValueAnimator;
import android.provider.Settings;
import android.view.Gravity;
import android.view.View;
import android.view.animation.DecelerateInterpolator;
import android.widget.Button;
import android.graphics.drawable.GradientDrawable;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.TextView;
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
    private FrameLayout rootLayout;
    private LinearLayout exportOverlay;
    private ExportProgressView exportBar;
    private TextView exportPercent;
    private TextView exportMessage;
    private Button exportActionButton;
    private Boolean exportOverlayLight;
    private TextView[] exportFormatPills;
    private TextView exportSelectionLabel;
    private int exportPercentShown = 0;
    private ValueAnimator exportPercentAnimator;
    private volatile boolean exportCancelled = false;
    private volatile boolean exportOverlayDone = false;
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
        rootLayout = new FrameLayout(this);
        rootLayout.addView(webView, new FrameLayout.LayoutParams(
                FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        setContentView(rootLayout);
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


        /** Shows the native opaque export overlay; returns true when it will cover capture. */
        @JavascriptInterface
        public boolean showExportProgress(String format, int total, int slideTotal) {
            exportCancelled = false;
            exportOverlayDone = false;
            runOnUiThread(() -> {
                ensureExportOverlay();
                if (exportPercentAnimator != null) exportPercentAnimator.cancel();
                exportPercentShown = 0;
                exportPercent.setText("0%");
                exportMessage.setText("Exporting " + format + "\u2026");
                styleExportPills(format);
                if (exportSelectionLabel != null) {
                    exportSelectionLabel.setText(total + " / " + slideTotal + " slides selected");
                }
                exportActionButton.setText("Cancel");
                styleExportButton(false);
                exportBar.setProgress(0f, 0);
                exportOverlay.setVisibility(View.VISIBLE);
                exportOverlay.bringToFront();
            });
            return true;
        }

        /** Updates the native export progress bar for the slide being rendered. */
        @JavascriptInterface
        public void updateExportProgress(int position, int total, String message) {
            runOnUiThread(() -> {
                if (exportOverlay == null) return;
                int percent = total > 0 ? Math.round(position * 100f / total) : 0;
                animateExportPercent(percent);
                exportMessage.setText(message);
                exportBar.setProgress(total > 0 ? position / (float) total : 0f, 0);
            });
        }

        /** Shows the done or error state on the native export overlay. */
        @JavascriptInterface
        public void finishExportProgress(boolean success, String message) {
            exportOverlayDone = true;
            runOnUiThread(() -> {
                if (exportOverlay == null) return;
                if (success) animateExportPercent(100);
                exportMessage.setText(message);
                exportActionButton.setText("Close");
                styleExportButton(true);
                // Done fills to 100%; error keeps the reached fraction, recoloured.
                exportBar.setProgress(success ? 1f : exportBar.displayed, success ? 1 : 2);
            });
        }

        /** Whether the user tapped Cancel on the native export overlay. */
        @JavascriptInterface
        public boolean isExportCancelled() {
            return exportCancelled;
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
            captureSlideToPdf(requestId, x, y, width, height, viewportWidth, null);
        }

        /**
         * As above, plus a selectable-text layer: runs extracted from the slide
         * DOM are drawn as real (near-invisible) PDF text over the page image,
         * so the exported PDF supports select, copy, and search.
         */
        @JavascriptInterface
        public void captureSlideToPdf(String requestId, double x, double y, double width, double height, double viewportWidth, String textRunsJson) {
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
                    drawPdfTextLayer(page.getCanvas(), textRunsJson, pageWidth, width);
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


        /**
         * Draws extracted slide text runs as real PDF text at alpha 1/255:
         * invisible over the slide image (no ghosting), but selectable,
         * copyable, and searchable in PDF readers. Runs are per word with
         * exact visual geometry from the DOM (CSS pixels relative to the
         * captured slide rectangle): x/y/w/h are the word's line box, s is
         * the effective on-screen font size (transforms already accounted
         * for in JS), and b is the baseline offset from the box top. Each
         * word's width is fitted exactly with textScaleX so the selection
         * highlight sits on the visible word, not beside it.
         */
        private void drawPdfTextLayer(Canvas canvas, String textRunsJson, int pageWidth, double captureWidthCss) {
            if (textRunsJson == null || textRunsJson.isEmpty() || captureWidthCss <= 0) return;
            try {
                JSONArray runs = new JSONArray(textRunsJson);
                float scale = pageWidth / (float) captureWidthCss;
                Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);
                paint.setColor(Color.BLACK);
                paint.setAlpha(1);
                int count = Math.min(runs.length(), 1200);
                for (int i = 0; i < count; i++) {
                    JSONObject run = runs.optJSONObject(i);
                    if (run == null) continue;
                    String text = run.optString("t", "").trim();
                    if (text.isEmpty()) continue;
                    float x = (float) run.optDouble("x", 0) * scale;
                    float y = (float) run.optDouble("y", 0) * scale;
                    float w = (float) run.optDouble("w", 0) * scale;
                    float h = (float) run.optDouble("h", 0) * scale;
                    float size = (float) run.optDouble("s", 0) * scale;
                    if (w <= 0 || h <= 0 || size <= 0) continue;
                    paint.setTextSize(Math.max(2f, Math.min(300f, size)));
                    // Fit this word's exact visual width. The trailing space
                    // (word-break flag) is drawn but not measured, so glyph
                    // positions stay exact while copied text keeps spaces.
                    float measured = paint.measureText(text);
                    float scaleX = measured > 0 ? w / measured : 1f;
                    paint.setTextScaleX(Math.max(0.3f, Math.min(3f, scaleX)));
                    float baselineOffset = (float) run.optDouble("b", 0) * scale;
                    float baseline;
                    if (baselineOffset > 0) {
                        baseline = y + baselineOffset;
                    } else {
                        Paint.FontMetrics metrics = paint.getFontMetrics();
                        baseline = y + h / 2f - (metrics.ascent + metrics.descent) / 2f;
                    }
                    String drawn = run.optInt("sp", 0) == 1 ? text + " " : text;
                    canvas.drawText(drawn, x, baseline, paint);
                    paint.setTextScaleX(1f);
                }
            } catch (Exception ignored) {
                // Text layer is an enhancement; the image page already stands.
            }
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


    private int dp(float value) {
        return Math.round(value * getResources().getDisplayMetrics().density);
    }

    private boolean reducedMotion() {
        try {
            return Settings.Global.getFloat(getContentResolver(),
                    Settings.Global.ANIMATOR_DURATION_SCALE, 1f) == 0f;
        } catch (Exception ignored) {
            return false;
        }
    }

    /**
     * Counts the percent up fast to the current target. The target is the
     * slide currently being rendered, so the count never runs ahead of real
     * export progress; it only interpolates between slide steps.
     */
    private void animateExportPercent(int target) {
        if (exportPercent == null) return;
        if (exportPercentAnimator != null) exportPercentAnimator.cancel();
        if (reducedMotion() || target <= exportPercentShown) {
            exportPercentShown = target;
            exportPercent.setText(target + "%");
            return;
        }
        exportPercentAnimator = ValueAnimator.ofInt(exportPercentShown, target);
        exportPercentAnimator.setDuration(320);
        exportPercentAnimator.setInterpolator(new DecelerateInterpolator());
        exportPercentAnimator.addUpdateListener(animation -> {
            exportPercentShown = (Integer) animation.getAnimatedValue();
            if (exportPercent != null) exportPercent.setText(exportPercentShown + "%");
        });
        exportPercentAnimator.start();
    }

    /**
     * Builds the native opaque export cover. It sits above the WebView in the
     * Android view hierarchy, so slide capture underneath it is never visible,
     * while WebView.draw() still renders the slide into the capture bitmap
     * exactly as before. Layout matches the preview Karn was shown: Decks
     * header, EXPORT / Export slides, PNG/JPG/PDF pills, selected count, then
     * one slim fast loading line with the percent after its end
     * ("----------- 99%"), a small caption and a full-width Cancel button.
     */
    private void ensureExportOverlay() {
        boolean light = "light".equals(getPreferences(MODE_PRIVATE).getString("theme", "dark"));
        if (exportOverlay != null && exportOverlayLight != null && exportOverlayLight == light) return;
        if (exportOverlay != null) rootLayout.removeView(exportOverlay);
        exportOverlayLight = light;
        int bg = light ? Color.rgb(242, 239, 229) : Color.rgb(18, 17, 14);
        int text = light ? Color.rgb(39, 41, 32) : Color.rgb(245, 240, 232);
        int muted = light ? Color.rgb(105, 109, 96) : Color.rgb(176, 168, 152);
        int line = light ? Color.rgb(209, 203, 187) : Color.rgb(74, 68, 58);

        exportOverlay = new LinearLayout(this);
        exportOverlay.setOrientation(LinearLayout.VERTICAL);
        exportOverlay.setGravity(Gravity.TOP);
        exportOverlay.setBackgroundColor(bg);
        exportOverlay.setPadding(dp(20), dp(28), dp(20), dp(24));
        exportOverlay.setClickable(true);
        exportOverlay.setFocusable(true);
        exportOverlay.setVisibility(View.GONE);

        // Header: app icon + Decks, divider under it.
        LinearLayout header = new LinearLayout(this);
        header.setOrientation(LinearLayout.HORIZONTAL);
        header.setGravity(Gravity.CENTER_VERTICAL);
        ImageView logo = new ImageView(this);
        logo.setImageResource(R.mipmap.ic_launcher);
        header.addView(logo, new LinearLayout.LayoutParams(dp(40), dp(40)));
        TextView brand = new TextView(this);
        brand.setText("Decks");
        brand.setTextColor(text);
        brand.setTextSize(24);
        brand.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
        LinearLayout.LayoutParams brandParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        brandParams.leftMargin = dp(12);
        header.addView(brand, brandParams);
        exportOverlay.addView(header, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        View divider = new View(this);
        divider.setBackgroundColor(line);
        LinearLayout.LayoutParams dividerParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, Math.max(1, dp(1)));
        dividerParams.topMargin = dp(18);
        exportOverlay.addView(divider, dividerParams);

        TextView eyebrow = new TextView(this);
        eyebrow.setText("EXPORT");
        eyebrow.setTextColor(muted);
        eyebrow.setTextSize(11);
        eyebrow.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
        eyebrow.setLetterSpacing(0.12f);
        LinearLayout.LayoutParams eyebrowParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        eyebrowParams.topMargin = dp(22);
        exportOverlay.addView(eyebrow, eyebrowParams);

        TextView title = new TextView(this);
        title.setText("Export slides");
        title.setTextColor(text);
        title.setTextSize(28);
        title.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
        LinearLayout.LayoutParams titleParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        titleParams.topMargin = dp(6);
        exportOverlay.addView(title, titleParams);

        // Format pills: PNG / JPG / PDF, selected one filled orange.
        LinearLayout pills = new LinearLayout(this);
        pills.setOrientation(LinearLayout.HORIZONTAL);
        String[] formats = {"PNG", "JPG", "PDF"};
        exportFormatPills = new TextView[formats.length];
        for (int i = 0; i < formats.length; i++) {
            TextView pill = new TextView(this);
            pill.setText(formats[i]);
            pill.setTextSize(16);
            pill.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
            pill.setGravity(Gravity.CENTER);
            LinearLayout.LayoutParams pillParams = new LinearLayout.LayoutParams(0, dp(46), 1f);
            if (i > 0) pillParams.leftMargin = dp(10);
            pills.addView(pill, pillParams);
            exportFormatPills[i] = pill;
        }
        LinearLayout.LayoutParams pillsParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        pillsParams.topMargin = dp(20);
        exportOverlay.addView(pills, pillsParams);

        exportSelectionLabel = new TextView(this);
        exportSelectionLabel.setTextColor(muted);
        exportSelectionLabel.setTextSize(14);
        LinearLayout.LayoutParams selectionParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        selectionParams.topMargin = dp(20);
        exportOverlay.addView(exportSelectionLabel, selectionParams);

        // The loading line: slim bar, then percent after its end.
        LinearLayout barRow = new LinearLayout(this);
        barRow.setOrientation(LinearLayout.HORIZONTAL);
        barRow.setGravity(Gravity.CENTER_VERTICAL);
        exportBar = new ExportProgressView(this, light);
        barRow.addView(exportBar, new LinearLayout.LayoutParams(0, dp(8), 1f));
        exportPercent = new TextView(this);
        exportPercent.setText("0%");
        exportPercent.setTextColor(text);
        exportPercent.setTextSize(19);
        exportPercent.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
        exportPercent.setFontFeatureSettings("tnum");
        exportPercent.setGravity(Gravity.END);
        exportPercent.setSingleLine(true);
        exportPercent.setIncludeFontPadding(false);
        LinearLayout.LayoutParams percentParams = new LinearLayout.LayoutParams(
                dp(78), LinearLayout.LayoutParams.WRAP_CONTENT);
        percentParams.leftMargin = dp(10);
        barRow.addView(exportPercent, percentParams);
        LinearLayout.LayoutParams barRowParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        barRowParams.topMargin = dp(34);
        exportOverlay.addView(barRow, barRowParams);

        exportMessage = new TextView(this);
        exportMessage.setTextColor(muted);
        exportMessage.setTextSize(14);
        LinearLayout.LayoutParams messageParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        messageParams.topMargin = dp(12);
        exportOverlay.addView(exportMessage, messageParams);

        exportActionButton = new Button(this);
        exportActionButton.setAllCaps(false);
        exportActionButton.setTextSize(16);
        exportActionButton.setTypeface(android.graphics.Typeface.DEFAULT_BOLD);
        LinearLayout.LayoutParams buttonParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, dp(48));
        buttonParams.topMargin = dp(24);
        exportActionButton.setOnClickListener(view -> {
            if (exportOverlayDone) closeExportOverlay();
            else requestExportCancel();
        });
        exportOverlay.addView(exportActionButton, buttonParams);

        rootLayout.addView(exportOverlay, new FrameLayout.LayoutParams(
                FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
    }

    /** Highlights the active format pill; the others stay outlined. */
    private void styleExportPills(String format) {
        if (exportFormatPills == null) return;
        boolean light = "light".equals(getPreferences(MODE_PRIVATE).getString("theme", "dark"));
        int accent = light ? Color.rgb(185, 82, 48) : Color.rgb(232, 131, 90);
        int text = light ? Color.rgb(39, 41, 32) : Color.rgb(245, 240, 232);
        int line = light ? Color.rgb(209, 203, 187) : Color.rgb(74, 68, 58);
        for (TextView pill : exportFormatPills) {
            boolean selected = pill.getText().toString().equalsIgnoreCase(format);
            GradientDrawable bg = new GradientDrawable();
            bg.setCornerRadius(dp(9));
            if (selected) {
                bg.setColor(accent);
                pill.setTextColor(Color.rgb(24, 18, 12));
            } else {
                bg.setColor(Color.TRANSPARENT);
                bg.setStroke(Math.max(1, dp(1)), line);
                pill.setTextColor(text);
            }
            pill.setBackground(bg);
        }
    }

    private void styleExportButton(boolean primary) {
        boolean light = "light".equals(getPreferences(MODE_PRIVATE).getString("theme", "dark"));
        int accent = light ? Color.rgb(185, 82, 48) : Color.rgb(232, 131, 90);
        int text = light ? Color.rgb(39, 41, 32) : Color.rgb(245, 240, 232);
        int line = light ? Color.rgb(209, 203, 187) : Color.rgb(74, 68, 58);
        GradientDrawable bg = new GradientDrawable();
        bg.setCornerRadius(dp(9));
        if (primary) {
            bg.setColor(accent);
            exportActionButton.setTextColor(Color.rgb(24, 18, 12));
        } else {
            bg.setColor(Color.TRANSPARENT);
            bg.setStroke(Math.max(1, dp(1)), line);
            exportActionButton.setTextColor(text);
        }
        exportActionButton.setBackground(bg);
        exportActionButton.setEnabled(true);
    }

    private void requestExportCancel() {
        if (exportCancelled) return;
        exportCancelled = true;
        if (exportActionButton != null) {
            exportActionButton.setText("Cancelling\u2026");
            exportActionButton.setEnabled(false);
        }
        if (exportMessage != null) exportMessage.setText("Cancelling after this slide\u2026");
    }

    private void closeExportOverlay() {
        if (exportOverlay != null) exportOverlay.setVisibility(View.GONE);
        if (webView != null) {
            webView.evaluateJavascript(
                    "window.Decks && window.Decks.onExportOverlayClosed()", null);
        }
    }

    /** Slim solid brand-orange loading line; fast fill motion, honours reduced motion. */
    private final class ExportProgressView extends View {
        private final boolean light;
        private float displayed = 0f;
        private int state = 0; // 0 working, 1 done, 2 error
        private ValueAnimator animator;

        ExportProgressView(android.content.Context context, boolean light) {
            super(context);
            this.light = light;
        }

        void setProgress(float fraction, int newState) {
            state = newState;
            float target = Math.max(0f, Math.min(1f, fraction));
            if (animator != null) animator.cancel();
            if (reducedMotion()) {
                displayed = target;
                invalidate();
                return;
            }
            animator = ValueAnimator.ofFloat(displayed, target);
            animator.setDuration(180);
            animator.setInterpolator(new DecelerateInterpolator());
            animator.addUpdateListener(animation -> {
                displayed = (Float) animation.getAnimatedValue();
                invalidate();
            });
            animator.addListener(new android.animation.AnimatorListenerAdapter() {
                @Override
                public void onAnimationEnd(android.animation.Animator animation) {
                    // Land exactly on the target (100% = full track, no
                    // grey tip left at the right end).
                    displayed = target;
                    invalidate();
                }
            });
            animator.start();
            postInvalidateOnAnimation();
        }

        @Override
        protected void onDraw(Canvas canvas) {
            super.onDraw(canvas);
            float radius = getHeight() / 2f;
            Paint track = new Paint(Paint.ANTI_ALIAS_FLAG);
            track.setColor(light ? Color.rgb(222, 217, 201) : Color.rgb(52, 56, 47));
            canvas.drawRoundRect(new RectF(0, 0, getWidth(), getHeight()), radius, radius, track);
            float fillWidth = getWidth() * displayed;
            if (fillWidth <= 0) return;
            Paint fill = new Paint(Paint.ANTI_ALIAS_FLAG);
            if (state == 2) {
                fill.setColor(light ? Color.rgb(165, 45, 33) : Color.rgb(243, 161, 140));
            } else {
                fill.setColor(light ? Color.rgb(185, 82, 48) : Color.rgb(232, 131, 90));
            }
            canvas.save();
            canvas.clipRect(0, 0, fillWidth, getHeight());
            canvas.drawRoundRect(new RectF(0, 0, Math.max(fillWidth, getHeight()), getHeight()),
                    radius, radius, fill);
            canvas.restore();
            // No dot on the fill tip: at 100% the line must read as one
            // complete solid brand-orange bar, end to end.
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
        if (exportOverlay != null && exportOverlay.getVisibility() == View.VISIBLE) {
            if (exportOverlayDone) closeExportOverlay();
            else requestExportCancel();
            return;
        }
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
