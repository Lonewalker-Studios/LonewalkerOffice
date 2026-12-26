import { useCallback, useEffect, useRef, useState } from 'react';
import {
  BackHandler,
  Keyboard,
  Linking,
  Platform,
  StatusBar,
  StyleSheet,
  useColorScheme,
  View,
} from 'react-native';
import {
  errorCodes,
  isErrorWithCode,
  pick,
  saveDocuments,
} from '@react-native-documents/picker';
import {
  CachesDirectoryPath,
  downloadFile,
  readFile,
  unlink,
  writeFile,
} from '@dr.pogodin/react-native-fs';
import { generatePDF } from 'react-native-html-to-pdf';
import {
  SafeAreaProvider,
  useSafeAreaInsets,
} from 'react-native-safe-area-context';
import { WebView, type WebViewMessageEvent } from 'react-native-webview';
import editorHtml from './mobile/editorHtml.generated';

/** Messages from the editor; see editor/src/app/host.ts for the other end. */
type Request = {
  id?: number;
  method: string;
  ref?: string;
  name?: string;
  data?: string;
  url?: string;
  on?: boolean;
  html?: string;
  width?: number;
  height?: number;
  margins?: number[];
};

const ORIGIN = 'https://localhost/';
const SOURCE = { html: editorHtml, baseUrl: ORIGIN };
const OOXML = 'application/vnd.openxmlformats-officedocument.';
const ODF = 'application/vnd.oasis.opendocument.';
const MIME: Record<string, string> = {
  docx: `${OOXML}wordprocessingml.document`,
  xlsx: `${OOXML}spreadsheetml.sheet`,
  pptx: `${OOXML}presentationml.presentation`,
  odt: `${ODF}text`,
  ods: `${ODF}spreadsheet`,
  odp: `${ODF}presentation`,
  rtf: 'application/rtf',
  html: 'text/html',
  md: 'text/markdown',
  txt: 'text/plain',
  csv: 'text/csv',
  pdf: 'application/pdf',
};

const canceled = (e: unknown) =>
  isErrorWithCode(e) && e.code === errorCodes.OPERATION_CANCELED;

async function read(ref: string, name: string) {
  try {
    return { name, ref, data: await readFile(ref, 'base64') };
  } catch {
    throw new Error(
      "The file can't be read. It may have been moved or deleted; use Open file to pick it again.",
    );
  }
}

async function open() {
  try {
    const [f] = await pick({ mode: 'open', requestLongTermAccess: true });
    // iOS gives out a bookmark to reach the file after a restart; Android keeps the same address.
    const ref =
      Platform.OS === 'ios' && f.bookmarkStatus === 'success'
        ? `bookmark://${f.bookmark}`
        : f.uri;
    return await read(ref, f.name ?? 'File');
  } catch (e) {
    if (canceled(e)) {
      return null;
    }
    throw e;
  }
}

async function save(ref: string, data: string) {
  try {
    await writeFile(ref, data, 'base64');
  } catch {
    throw new Error(
      "The file can't be written here. Use Save as in the menu to keep a copy.",
    );
  }
}

async function saveAs(fullName: string, data: string) {
  const name = fullName.replace(/[\\/:*?"<>|]/g, '_');
  const temp = `${CachesDirectoryPath}/${name}`;
  await writeFile(temp, data, 'base64');
  try {
    const [r] = await saveDocuments({
      sourceUris: [`file://${encodeURI(temp).replace(/[#?]/g, encodeURIComponent)}`],
      copy: true,
      fileName: name,
      mimeType:
        MIME[name.split('.').pop()!.toLowerCase()] ?? 'application/octet-stream',
    });
    if (r.error) {
      throw new Error(r.error);
    }
    // Without lasting access (some iOS locations) the next save asks for a place again.
    const reachable = await readFile(r.uri, 'base64').then(
      back => back.length === data.length,
      () => false,
    );
    return { name: r.name ?? name, ref: reachable ? r.uri : undefined };
  } catch (e) {
    if (canceled(e)) {
      return null;
    }
    throw e;
  } finally {
    unlink(temp).catch(() => {});
  }
}

/** Lay the page out on paper, then ask where to keep it. False if the user backs out. */
async function pdf(m: Request) {
  const [paddingTop, paddingRight, paddingBottom, paddingLeft] = m.margins!;
  const { filePath, base64 } = await generatePDF({
    html: m.html!,
    fileName: `page-${Date.now()}`,
    width: Math.round(m.width!),
    height: Math.round(m.height!),
    paddingTop,
    paddingRight,
    paddingBottom,
    paddingLeft,
    bgColor: '#FFFFFF',
    shouldPrintBackgrounds: true,
    base64: true,
  });
  unlink(filePath).catch(() => {});
  return (await saveAs(m.name!, base64!)) !== null;
}

/** Fonts the user asked for. The plain browser name makes Google send whole .ttf files instead of slices. */
let downloads = 0;
async function get(url: string) {
  if (!/^https:\/\//i.test(url)) {
    throw new Error('Only https:// addresses can be used.');
  }
  const temp = `${CachesDirectoryPath}/download-${Date.now()}-${downloads++}`;
  try {
    const { statusCode } = await downloadFile({
      fromUrl: url,
      toFile: temp,
      headers: { 'User-Agent': 'Mozilla/5.0' },
    }).promise.catch(() => {
      throw new Error(
        "The download didn't work. Check your connection and the address.",
      );
    });
    if (statusCode !== 200) {
      throw new Error(`The source answered with an error (${statusCode}).`);
    }
    return await readFile(temp, 'base64');
  } finally {
    unlink(temp).catch(() => {});
  }
}

function handle(m: Request, version?: string): Promise<unknown> {
  switch (m.method) {
    case 'open':
      return open();
    case 'openRef':
      return read(m.ref!, m.name!);
    case 'save':
      return save(m.ref!, m.data!);
    case 'saveAs':
      return saveAs(m.name!, m.data!);
    case 'pdf':
      return pdf(m);
    case 'get':
      return get(m.url!);
    case 'version':
      return Promise.resolve(version);
    default:
      return Promise.reject(new Error(`Unknown request ${m.method}`));
  }
}

/** A file handed over by another app. MainActivity adds its display name after "#name=". */
function incoming(url?: string | null) {
  const scheme = Platform.OS === 'android' ? 'content://' : 'file://';
  if (!url?.startsWith(scheme)) {
    return null;
  }
  const [ref, name] = url.split('#name=');
  return {
    ref,
    name: decodeURIComponent(name ?? ref.slice(ref.lastIndexOf('/') + 1)),
  };
}

function Editor({ version }: { version?: string }) {
  const dark = useColorScheme() === 'dark';
  const insets = useSafeAreaInsets();
  const web = useRef<WebView>(null);
  const inEditor = useRef(false);
  const ready = useRef(false);
  const waiting = useRef<object[]>([]);
  const [keyboard, setKeyboard] = useState(0);
  const [session, setSession] = useState(0);

  const send = useCallback((m: object) => {
    if (!ready.current && !('id' in m)) {
      waiting.current.push(m);
      return;
    }
    web.current?.injectJavaScript(`window.__lonewalker(${JSON.stringify(m)});true;`);
  }, []);

  useEffect(() => {
    const receive = async (url?: string | null) => {
      const f = incoming(url);
      if (!f) {
        return;
      }
      try {
        send({ type: 'file', file: await read(f.ref, f.name) });
      } catch (e) {
        send({ type: 'error', message: (e as Error).message });
      }
    };
    Linking.getInitialURL().then(receive);
    const link = Linking.addEventListener('url', e => receive(e.url));
    const back = BackHandler.addEventListener('hardwareBackPress', () => {
      if (!inEditor.current) {
        return false;
      }
      send({ type: 'back' });
      return true;
    });
    const show = Keyboard.addListener(
      Platform.OS === 'ios' ? 'keyboardWillShow' : 'keyboardDidShow',
      e => setKeyboard(e.endCoordinates.height),
    );
    const hide = Keyboard.addListener(
      Platform.OS === 'ios' ? 'keyboardWillHide' : 'keyboardDidHide',
      () => setKeyboard(0),
    );
    return () => [link, back, show, hide].forEach(s => s.remove());
  }, [send]);

  const onMessage = async (e: WebViewMessageEvent) => {
    const m: Request = JSON.parse(e.nativeEvent.data);
    if (m.method === 'ready') {
      ready.current = true;
      waiting.current.splice(0).forEach(send);
    } else if (m.method === 'inEditor') {
      inEditor.current = !!m.on;
    } else if (m.method === 'openExternal') {
      if (/^(https?|mailto|tel):/i.test(m.url ?? '')) {
        Linking.openURL(m.url!).catch(() => {});
      }
    } else {
      try {
        send({ type: 'reply', id: m.id, value: (await handle(m, version)) ?? null });
      } catch (x) {
        send({ type: 'reply', id: m.id, error: (x as Error).message });
      }
    }
  };

  // The system can kill the page to free memory; start it again and offer the autosaved draft.
  const restart = () => {
    ready.current = false;
    inEditor.current = false;
    setSession(n => n + 1);
  };

  // Android's keyboard height leaves out the navigation bar below it; iOS includes it.
  const bottom = !keyboard
    ? insets.bottom
    : Platform.OS === 'android'
    ? keyboard + insets.bottom
    : keyboard;

  return (
    <View
      style={[
        styles.fill,
        dark ? styles.dark : styles.light,
        {
          paddingTop: insets.top,
          paddingLeft: insets.left,
          paddingRight: insets.right,
          paddingBottom: bottom,
        },
      ]}
    >
      <StatusBar barStyle={dark ? 'light-content' : 'dark-content'} />
      <WebView
        key={session}
        ref={web}
        source={SOURCE}
        style={styles.clear}
        originWhitelist={['*']}
        onShouldStartLoadWithRequest={r =>
          r.url === ORIGIN || r.url === 'about:blank'
        }
        onMessage={onMessage}
        onRenderProcessGone={restart}
        onContentProcessDidTerminate={restart}
        domStorageEnabled
        allowFileAccess={false}
        setSupportMultipleWindows={false}
        keyboardDisplayRequiresUserAction={false}
        hideKeyboardAccessoryView
        contentInsetAdjustmentBehavior="never"
        overScrollMode="never"
        bounces={false}
        textZoom={100}
      />
    </View>
  );
}

/** The version comes from MainActivity.kt on Android and SceneDelegate.swift on iOS. */
export default function App({ version }: { version?: string }) {
  return (
    <SafeAreaProvider>
      <Editor version={version} />
    </SafeAreaProvider>
  );
}

const styles = StyleSheet.create({
  fill: { flex: 1 },
  clear: { backgroundColor: 'transparent' },
  light: { backgroundColor: '#ffffff' },
  dark: { backgroundColor: '#1d232b' },
});
