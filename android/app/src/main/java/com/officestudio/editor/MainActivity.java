package com.officestudio.editor;

import android.content.ContentValues;
import android.content.Intent;
import android.database.Cursor;
import android.media.MediaScannerConnection;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.util.Log;
import android.webkit.JavascriptInterface;
import android.webkit.WebView;
import android.widget.Toast;

import androidx.annotation.Nullable;
import androidx.core.content.FileProvider;

import com.getcapacitor.BridgeActivity;

import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;

public class MainActivity extends BridgeActivity {

    private static final String TAG = "OfficeStudioNative";
    private static final int REQ_CREATE_DOCUMENT = 3001;

    private byte[] pendingSafBytes = null;
    private String pendingSafFilename = null;

    private String pendingIncomingBase64 = null;
    private String pendingIncomingFilename = null;
    private boolean webReady = false;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);

        try {
            WebView webView = this.getBridge().getWebView();
            webView.addJavascriptInterface(new OfficeAndroidBridge(), "AndroidBridge");
            Log.d(TAG, "OfficeStudio AndroidBridge registered.");
        } catch (Exception e) {
            Log.e(TAG, "Failed registering AndroidBridge", e);
        }

        handleIncomingIntent(getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        handleIncomingIntent(intent);
    }

    private void handleIncomingIntent(Intent intent) {
        if (intent == null) return;
        String action = intent.getAction();
        Uri dataUri = intent.getData();
        if (Intent.ACTION_VIEW.equals(action) && dataUri != null) {
            try {
                String filename = resolveDisplayName(dataUri);
                byte[] bytes = readBytesFromUri(dataUri);
                if (bytes != null && bytes.length > 0) {
                    pendingIncomingBase64 = Base64.encodeToString(bytes, Base64.NO_WRAP);
                    pendingIncomingFilename = filename;
                    deliverIncomingFileIfReady();
                }
            } catch (Exception e) {
                Log.e(TAG, "Error reading incoming file URI", e);
                runOnUiThread(() -> Toast.makeText(this, "Could not open file: " + e.getMessage(), Toast.LENGTH_SHORT).show());
            }
        }
    }

    private void deliverIncomingFileIfReady() {
        if (!webReady || pendingIncomingBase64 == null) return;
        final String b64 = pendingIncomingBase64;
        final String fname = pendingIncomingFilename != null ? pendingIncomingFilename : "Document.docx";
        pendingIncomingBase64 = null;
        pendingIncomingFilename = null;

        runOnUiThread(() -> {
            try {
                WebView webView = getBridge().getWebView();
                String js = "window.openIncomingOfficeFile && window.openIncomingOfficeFile("
                    + JSONObject.quote(b64) + ", " + JSONObject.quote(fname) + ");";
                webView.evaluateJavascript(js, null);
            } catch (Exception e) {
                Log.e(TAG, "Failed delivering incoming file to WebView", e);
            }
        });
    }

    private String resolveDisplayName(Uri uri) {
        String result = null;
        if ("content".equals(uri.getScheme())) {
            try (Cursor cursor = getContentResolver().query(uri, null, null, null, null)) {
                if (cursor != null && cursor.moveToFirst()) {
                    int idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    if (idx >= 0) result = cursor.getString(idx);
                }
            } catch (Exception ignored) {}
        }
        if (result == null) {
            String path = uri.getPath();
            if (path != null) {
                int cut = path.lastIndexOf('/');
                result = cut >= 0 ? path.substring(cut + 1) : path;
            }
        }
        return result != null ? result : "Document.docx";
    }

    private byte[] readBytesFromUri(Uri uri) throws Exception {
        try (InputStream is = getContentResolver().openInputStream(uri)) {
            if (is == null) return null;
            ByteArrayOutputStream buffer = new ByteArrayOutputStream();
            byte[] chunk = new byte[8192];
            int n;
            while ((n = is.read(chunk)) != -1) {
                buffer.write(chunk, 0, n);
            }
            return buffer.toByteArray();
        }
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, @Nullable Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode == REQ_CREATE_DOCUMENT) {
            if (resultCode == RESULT_OK && data != null && data.getData() != null && pendingSafBytes != null) {
                Uri destUri = data.getData();
                try (OutputStream os = getContentResolver().openOutputStream(destUri)) {
                    if (os != null) {
                        os.write(pendingSafBytes);
                        os.flush();
                    }
                    String savedName = resolveDisplayName(destUri);
                    runOnUiThread(() -> Toast.makeText(this, "Saved: " + savedName, Toast.LENGTH_LONG).show());
                } catch (Exception e) {
                    Log.e(TAG, "SAF write failed", e);
                    runOnUiThread(() -> Toast.makeText(this, "Save failed: " + e.getMessage(), Toast.LENGTH_SHORT).show());
                }
            }
            pendingSafBytes = null;
            pendingSafFilename = null;
        }
    }

    public class OfficeAndroidBridge {

        @JavascriptInterface
        public void notifyWebReady() {
            webReady = true;
            deliverIncomingFileIfReady();
        }

        /**
         * Saves file directly into Download/<subFolder>/<customFilename>
         * using MediaStore.Downloads (Android 10+) with zero runtime storage permissions.
         */
        @JavascriptInterface
        public String saveFile(String base64Data, String filename, String mimeType, String subFolder) {
            JSONObject result = new JSONObject();
            try {
                if (base64Data == null || base64Data.isEmpty()) {
                    result.put("success", false);
                    result.put("error", "Empty file payload");
                    return result.toString();
                }

                if (base64Data.contains(",")) {
                    base64Data = base64Data.substring(base64Data.indexOf(",") + 1);
                }
                byte[] fileBytes = Base64.decode(base64Data.trim(), Base64.DEFAULT);

                String cleanFolder = (subFolder == null || subFolder.trim().isEmpty())
                    ? "Office-Studio"
                    : subFolder.replaceAll("[^a-zA-Z0-9_\\-\\s]", "").trim();
                if (cleanFolder.isEmpty()) cleanFolder = "Office-Studio";

                String savedPath;
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues values = new ContentValues();
                    values.put(MediaStore.MediaColumns.DISPLAY_NAME, filename);
                    values.put(MediaStore.MediaColumns.MIME_TYPE, mimeType);
                    values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/" + cleanFolder);

                    Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                    if (uri == null) {
                        throw new Exception("Could not allocate MediaStore Downloads URI");
                    }
                    try (OutputStream os = getContentResolver().openOutputStream(uri)) {
                        if (os != null) {
                            os.write(fileBytes);
                            os.flush();
                        }
                    }
                    savedPath = "/storage/emulated/0/Download/" + cleanFolder + "/" + filename;
                } else {
                    File downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
                    File targetDir = new File(downloadsDir, cleanFolder);
                    if (!targetDir.exists()) targetDir.mkdirs();
                    File dest = new File(targetDir, filename);
                    try (FileOutputStream fos = new FileOutputStream(dest)) {
                        fos.write(fileBytes);
                        fos.flush();
                    }
                    savedPath = dest.getAbsolutePath();
                    MediaScannerConnection.scanFile(MainActivity.this, new String[]{savedPath}, new String[]{mimeType}, null);
                }

                final String finalFolder = "Downloads/" + cleanFolder;
                runOnUiThread(() -> Toast.makeText(MainActivity.this, "Saved to " + finalFolder + ": " + filename, Toast.LENGTH_LONG).show());

                result.put("success", true);
                result.put("path", savedPath);
                result.put("folder", finalFolder);
                result.put("fileName", filename);
                return result.toString();
            } catch (Exception e) {
                Log.e(TAG, "Error saving file", e);
                try {
                    result.put("success", false);
                    result.put("error", e.getMessage());
                } catch (Exception ignored) {}
                return result.toString();
            }
        }

        /**
         * Launches Android's native Storage Access Framework "Save As" picker
         * with the custom filename pre-filled so the user can choose any folder or cloud provider.
         */
        @JavascriptInterface
        public String saveFileAs(String base64Data, String filename, String mimeType) {
            JSONObject result = new JSONObject();
            try {
                if (base64Data.contains(",")) {
                    base64Data = base64Data.substring(base64Data.indexOf(",") + 1);
                }
                pendingSafBytes = Base64.decode(base64Data.trim(), Base64.DEFAULT);
                pendingSafFilename = filename;

                Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType(mimeType != null ? mimeType : "*/*");
                intent.putExtra(Intent.EXTRA_TITLE, filename);
                startActivityForResult(intent, REQ_CREATE_DOCUMENT);

                result.put("started", true);
                return result.toString();
            } catch (Exception e) {
                Log.e(TAG, "Error starting SAF Save As", e);
                try {
                    result.put("started", false);
                    result.put("error", e.getMessage());
                } catch (Exception ignored) {}
                return result.toString();
            }
        }

        @JavascriptInterface
        public void shareFile(String base64Data, String filename, String mimeType) {
            try {
                if (base64Data == null || base64Data.isEmpty()) return;
                if (base64Data.contains(",")) {
                    base64Data = base64Data.substring(base64Data.indexOf(",") + 1);
                }
                byte[] fileBytes = Base64.decode(base64Data.trim(), Base64.DEFAULT);

                File cacheDir = new File(getCacheDir(), "shared");
                if (!cacheDir.exists()) cacheDir.mkdirs();
                File dest = new File(cacheDir, filename);
                try (FileOutputStream fos = new FileOutputStream(dest)) {
                    fos.write(fileBytes);
                    fos.flush();
                }

                Uri contentUri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", dest);
                Intent shareIntent = new Intent(Intent.ACTION_SEND);
                shareIntent.setType(mimeType);
                shareIntent.putExtra(Intent.EXTRA_STREAM, contentUri);
                shareIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);

                Intent chooser = Intent.createChooser(shareIntent, "Share Office document");
                chooser.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
                startActivity(chooser);
            } catch (Exception e) {
                Log.e(TAG, "Error sharing file", e);
                runOnUiThread(() -> Toast.makeText(MainActivity.this, "Share error: " + e.getMessage(), Toast.LENGTH_SHORT).show());
            }
        }

        @JavascriptInterface
        public boolean isNative() {
            return true;
        }
    }
}
