package com.ontap.tracnghiem;

import android.annotation.SuppressLint;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import androidx.activity.OnBackPressedCallback;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.appcompat.app.AppCompatActivity;

import org.json.JSONArray;
import org.json.JSONObject;
import org.xmlpull.v1.XmlPullParser;
import org.xmlpull.v1.XmlPullParserFactory;

import java.io.ByteArrayInputStream;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

public class MainActivity extends AppCompatActivity {

    private WebView webView;
    private ValueCallback<Uri[]> filePathCallback;

    private final ActivityResultLauncher<Intent> fileChooserLauncher =
            registerForActivityResult(new ActivityResultContracts.StartActivityForResult(), result -> {
                if (filePathCallback == null) return;
                Uri[] results = null;
                if (result.getResultCode() == RESULT_OK && result.getData() != null) {
                    Uri dataUri = result.getData().getData();
                    if (dataUri != null) {
                        results = new Uri[]{dataUri};
                    }
                }
                filePathCallback.onReceiveValue(results);
                filePathCallback = null;
            });

    @SuppressLint("SetJavaScriptEnabled")
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        webView = new WebView(this);
        setContentView(webView);

        WebSettings settings = webView.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true);
        settings.setAllowFileAccess(true);

        webView.addJavascriptInterface(new AndroidBridge(), "AndroidBridge");
        webView.setWebViewClient(new WebViewClient());
        webView.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (filePathCallback != null) {
                    filePathCallback.onReceiveValue(null);
                }
                filePathCallback = callback;
                Intent intent = params.createIntent();
                try {
                    fileChooserLauncher.launch(intent);
                } catch (Exception e) {
                    filePathCallback = null;
                    return false;
                }
                return true;
            }
        });

        getOnBackPressedDispatcher().addCallback(this, new OnBackPressedCallback(true) {
            @Override
            public void handleOnBackPressed() {
                if (webView.canGoBack()) {
                    webView.goBack();
                } else {
                    finish();
                }
            }
        });

        webView.loadUrl("file:///android_asset/index.html");
    }

    public static class AndroidBridge {
        @JavascriptInterface
        public String extractDocxJson(String base64) {
            try {
                byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
                JSONArray paragraphs = new JSONArray();

                try (ZipInputStream zis = new ZipInputStream(new ByteArrayInputStream(bytes))) {
                    ZipEntry entry;
                    while ((entry = zis.getNextEntry()) != null) {
                        if ("word/document.xml".equals(entry.getName())) {
                            XmlPullParserFactory factory = XmlPullParserFactory.newInstance();
                            factory.setNamespaceAware(false);
                            XmlPullParser parser = factory.newPullParser();
                            parser.setInput(new InputStreamReader(zis, StandardCharsets.UTF_8));

                            StringBuilder pText = null;
                            boolean inRun = false;
                            boolean runBold = false;
                            boolean runUl = false;
                            boolean runHl = false;
                            boolean runColor = false;
                            int boldChars = 0;
                            int totalChars = 0;
                            boolean pHl = false;
                            boolean pColor = false;
                            boolean pUlAll = true;
                            boolean hasNonEmptyRun = false;

                            int eventType = parser.getEventType();
                            while (eventType != XmlPullParser.END_DOCUMENT) {
                                String tag = parser.getName();
                                if (eventType == XmlPullParser.START_TAG) {
                                    if ("w:p".equals(tag)) {
                                        pText = new StringBuilder();
                                        boldChars = 0;
                                        totalChars = 0;
                                        pHl = false;
                                        pColor = false;
                                        pUlAll = true;
                                        hasNonEmptyRun = false;
                                    } else if ("w:r".equals(tag)) {
                                        inRun = true;
                                        runBold = false;
                                        runUl = false;
                                        runHl = false;
                                        runColor = false;
                                    } else if (inRun && "w:b".equals(tag)) {
                                        String val = parser.getAttributeValue(null, "w:val");
                                        if (val == null || (!"0".equals(val) && !"false".equalsIgnoreCase(val))) {
                                            runBold = true;
                                        }
                                    } else if (inRun && "w:u".equals(tag)) {
                                        String val = parser.getAttributeValue(null, "w:val");
                                        if (val == null || !"none".equalsIgnoreCase(val)) {
                                            runUl = true;
                                        }
                                    } else if (inRun && "w:highlight".equals(tag)) {
                                        String val = parser.getAttributeValue(null, "w:val");
                                        if (val != null && !"none".equalsIgnoreCase(val)) {
                                            runHl = true;
                                        }
                                    } else if (inRun && "w:color".equals(tag)) {
                                        String val = parser.getAttributeValue(null, "w:val");
                                        if (val != null) {
                                            String up = val.toUpperCase();
                                            if (!"000000".equals(up) && !"FFFFFF".equals(up) && !"AUTO".equals(up)) {
                                                runColor = true;
                                            }
                                        }
                                    } else if (inRun && "w:t".equals(tag) && pText != null) {
                                        String t = parser.nextText();
                                        pText.append(t);
                                        String trimmed = t.trim();
                                        if (!trimmed.isEmpty()) {
                                            hasNonEmptyRun = true;
                                            totalChars += trimmed.length();
                                            if (runBold) boldChars += trimmed.length();
                                            if (runHl) pHl = true;
                                            if (runColor) pColor = true;
                                            if (!runUl) pUlAll = false;
                                        }
                                    }
                                } else if (eventType == XmlPullParser.END_TAG) {
                                    if ("w:r".equals(tag)) {
                                        inRun = false;
                                    } else if ("w:p".equals(tag) && pText != null) {
                                        String line = pText.toString().trim();
                                        if (!line.isEmpty()) {
                                            JSONObject obj = new JSONObject();
                                            obj.put("text", line);
                                            obj.put("isHighlighted", pHl);
                                            obj.put("isColored", pColor);
                                            obj.put("isUnderlined", hasNonEmptyRun && pUlAll);
                                            obj.put("isBold", totalChars > 0 && ((double) boldChars / totalChars) >= 0.6);
                                            paragraphs.put(obj);
                                        }
                                        pText = null;
                                    }
                                }
                                eventType = parser.next();
                            }
                            break;
                        }
                    }
                }

                JSONObject res = new JSONObject();
                res.put("paragraphs", paragraphs);
                res.put("tableAnswers", new JSONObject());
                return res.toString();
            } catch (Exception e) {
                return "{\"error\":\"Không thể đọc file .docx: " + e.getMessage().replace("\"", "'") + "\"}";
            }
        }

        @JavascriptInterface
        public String extractPptxText(String base64) {
            try {
                byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
                java.util.TreeMap<Integer, String> slidesMap = new java.util.TreeMap<>();

                try (ZipInputStream zis = new ZipInputStream(new ByteArrayInputStream(bytes))) {
                    ZipEntry entry;
                    while ((entry = zis.getNextEntry()) != null) {
                        String name = entry.getName();
                        if (name.startsWith("ppt/slides/slide") && name.endsWith(".xml")) {
                            String numStr = name.replace("ppt/slides/slide", "").replace(".xml", "");
                            int slideNum;
                            try {
                                slideNum = Integer.parseInt(numStr);
                            } catch (NumberFormatException nfe) {
                                continue;
                            }
                            XmlPullParserFactory factory = XmlPullParserFactory.newInstance();
                            factory.setNamespaceAware(false);
                            XmlPullParser parser = factory.newPullParser();
                            parser.setInput(new InputStreamReader(zis, StandardCharsets.UTF_8));

                            StringBuilder sb = new StringBuilder();
                            int ev = parser.getEventType();
                            while (ev != XmlPullParser.END_DOCUMENT) {
                                if (ev == XmlPullParser.START_TAG && "a:t".equals(parser.getName())) {
                                    String t = parser.nextText().trim();
                                    if (!t.isEmpty()) {
                                        if (sb.length() > 0) sb.append("\n");
                                        sb.append(t);
                                    }
                                }
                                ev = parser.next();
                            }
                            if (sb.length() > 0) {
                                slidesMap.put(slideNum, "[Slide " + slideNum + "]\n" + sb);
                            }
                        }
                    }
                }

                StringBuilder result = new StringBuilder();
                for (String val : slidesMap.values()) {
                    if (result.length() > 0) result.append("\n\n");
                    result.append(val);
                }
                JSONObject out = new JSONObject();
                out.put("text", result.toString());
                out.put("sections", slidesMap.size());
                return out.toString();
            } catch (Exception e) {
                return "{\"error\":\"Không thể đọc file .pptx: " + e.getMessage().replace("\"", "'") + "\"}";
            }
        }
    }
}
