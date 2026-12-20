#!/usr/bin/env python3
"""Dopisuje do AndroidManifest.xml filtr „Otwórz za pomocą” dla DOCX/XLSX/PPTX/ODT/ODS/ODP oraz podpis wydaniowy w Gradle."""
import os, re, sys, json
MIMES = [
 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
 'application/vnd.oasis.opendocument.text', 'application/vnd.oasis.opendocument.spreadsheet',
 'application/vnd.oasis.opendocument.presentation', 'application/vnd.ms-word.document.macroEnabled.12', 'application/vnd.ms-excel.sheet.macroEnabled.12',
 'application/vnd.ms-powerpoint.presentation.macroEnabled.12', 'text/csv', 'text/plain',
]
p = 'android/app/src/main/AndroidManifest.xml'
s = open(p, encoding='utf-8').read()
flt = '            <intent-filter>\n                <action android:name="android.intent.action.VIEW" />\n                <category android:name="android.intent.category.DEFAULT" />\n                <category android:name="android.intent.category.BROWSABLE" />\n                <data android:scheme="content" />\n                <data android:scheme="file" />\n' + ''.join(f'                <data android:mimeType="{m}" />\n' for m in MIMES) + '            </intent-filter>\n'
# mikrofon (polecenia głosowe i dyktowanie): bez tych wpisów WebView odmawia nagrywania
for perm in ('RECORD_AUDIO', 'MODIFY_AUDIO_SETTINGS'):
    if f'android.permission.{perm}' not in s:
        s = s.replace('</manifest>', f'    <uses-permission android:name="android.permission.{perm}" />\n</manifest>')
# zapis do folderu Documents na Androidzie 10 i starszych (od 11 zgoda nie jest potrzebna)
for perm in ('READ_EXTERNAL_STORAGE', 'WRITE_EXTERNAL_STORAGE'):
    if f'android.permission.{perm}' not in s:
        s = s.replace('</manifest>', f'    <uses-permission android:name="android.permission.{perm}" android:maxSdkVersion="29" />\n</manifest>')
if 'enableOnBackInvokedCallback' not in s:
    s = s.replace('<application', '<application\n        android:enableOnBackInvokedCallback="true"', 1)
if 'requestLegacyExternalStorage' not in s:
    s = s.replace('<application', '<application\n        android:requestLegacyExternalStorage="true"', 1)
i = s.index('</activity>')
s = s[:i] + flt + '        ' + s[i:]
open(p, 'w', encoding='utf-8').write(s)

# drukowanie: WebView nie obsługuje window.print(), więc oddajemy widok systemowej usłudze drukowania
java = 'android/app/src/main/java/io/github/jkusa87art/office'
os.makedirs(java, exist_ok=True)
open(f'{java}/MainActivity.java', 'w', encoding='utf-8').write('''package io.github.jkusa87art.office;

import android.os.Bundle;
import com.getcapacitor.BridgeActivity;

public class MainActivity extends BridgeActivity {
    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(PakerPrintPlugin.class);
        super.onCreate(savedInstanceState);
    }
}
''')
open(f'{java}/PakerPrintPlugin.java', 'w', encoding='utf-8').write('''package io.github.jkusa87art.office;

import android.content.Context;
import android.print.PrintAttributes;
import android.print.PrintManager;
import android.webkit.WebView;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

@CapacitorPlugin(name = "PakerPrint")
public class PakerPrintPlugin extends Plugin {
    @PluginMethod
    public void print(PluginCall call) {
        String name = call.getString("name", "Dokument");
        boolean landscape = Boolean.TRUE.equals(call.getBoolean("landscape", false));
        getActivity().runOnUiThread(() -> {
            WebView web = getBridge().getWebView();
            PrintManager manager = (PrintManager) getActivity().getSystemService(Context.PRINT_SERVICE);
            PrintAttributes.MediaSize size = landscape ? PrintAttributes.MediaSize.ISO_A4.asLandscape() : PrintAttributes.MediaSize.ISO_A4;
            manager.print(name, web.createPrintDocumentAdapter(name), new PrintAttributes.Builder().setMediaSize(size).build());
            call.resolve();
        });
    }
}
''')

# Wersja aplikacji musi rosnąć również w APK, nie tylko w tagu GitHub.
version = json.load(open('package.json', encoding='utf-8'))['version']
parts = [int(x) for x in version.split('.')]
assert len(parts) == 3 and all(0 <= n < 100 for n in parts[1:])
version_code = parts[0] * 10000 + parts[1] * 100 + parts[2]
g = 'android/app/build.gradle'
t = open(g, encoding='utf-8').read()
t, n = re.subn(r'(?m)^(\s*versionCode\s+)\d+\s*$', rf'\g<1>{version_code}', t, count=1)
assert n == 1, 'Nie znaleziono versionCode'
t, n = re.subn(r'(?m)^(\s*versionName\s+)"[^"]*"', rf'\g<1>"{version}"', t, count=1)
assert n == 1, 'Nie znaleziono versionName'
open(g, 'w', encoding='utf-8').write(t)

# podpis wydaniowy (gdy dostępny keystore z sekretów)
ks = os.environ.get('KEYSTORE_PATH')
if ks:
    g = 'android/app/build.gradle'
    t = open(g, encoding='utf-8').read()
    sign = f'''
    signingConfigs {{
        release {{
            storeFile file("{ks}")
            storePassword System.getenv("KEYSTORE_PASSWORD")
            keyAlias System.getenv("KEY_ALIAS")
            keyPassword System.getenv("KEYSTORE_PASSWORD")
        }}
    }}
'''
    t = t.replace('    buildTypes {', sign + '    buildTypes {', 1)
    t = re.sub(r'(buildTypes\s*\{\s*release\s*\{)', r'\1\n            signingConfig signingConfigs.release', t, count=1)
    open(g, 'w', encoding='utf-8').write(t)
print('Manifest i podpis zaktualizowane')
