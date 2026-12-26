/**
 * @format
 */

import React from 'react';
import ReactTestRenderer, { act } from 'react-test-renderer';

const mockInject = jest.fn();
const mockWrite = jest.fn((_ref: string, _data: string, _enc: string) =>
  Promise.resolve(),
);
let mockProps: any;

jest.mock('../mobile/editorHtml.generated', () => ({
  __esModule: true,
  default: '<html></html>',
}));
jest.mock(
  'react-native-safe-area-context',
  () => require('react-native-safe-area-context/jest/mock').default,
);
jest.mock('react-native-webview', () => ({
  WebView: ({ ref, ...props }: any) => {
    mockProps = props;
    require('react').useImperativeHandle(ref, () => ({
      injectJavaScript: mockInject,
    }));
    return null;
  },
}));
jest.mock('@dr.pogodin/react-native-fs', () => ({
  CachesDirectoryPath: '/cache',
  readFile: () => Promise.resolve('QUJD'),
  writeFile: (ref: string, data: string, enc: string) =>
    mockWrite(ref, data, enc),
  unlink: () => Promise.resolve(),
  downloadFile: ({ fromUrl }: any) => ({
    promise: Promise.resolve({ statusCode: /missing/.test(fromUrl) ? 404 : 200 }),
  }),
}));
jest.mock('@react-native-documents/picker', () => ({
  pick: () => Promise.resolve([{ uri: 'file:///a.docx', name: 'a.docx' }]),
  saveDocuments: () =>
    Promise.resolve([{ uri: 'file:///b.lop', name: 'b.lop', error: null }]),
  isErrorWithCode: () => false,
  errorCodes: {},
}));

const mockPdf = jest.fn((_o: any) =>
  Promise.resolve({ filePath: '/x.pdf', base64: 'UERG' }),
);
jest.mock('react-native-html-to-pdf', () => ({
  generatePDF: (o: any) => mockPdf(o),
}));

import App from '../App';

const ask = async (m: object) => {
  mockInject.mockClear();
  await act(async () =>
    mockProps.onMessage({ nativeEvent: { data: JSON.stringify(m) } }),
  );
  const call = mockInject.mock.calls[0]?.[0] as string;
  return call && JSON.parse(call.slice(call.indexOf('(') + 1, call.lastIndexOf(')')));
};

beforeEach(async () => {
  await act(async () => {
    ReactTestRenderer.create(<App version="1.0" />);
  });
});

test('opens, saves and saves as for the editor', async () => {
  expect(await ask({ id: 1, method: 'open' })).toEqual({
    type: 'reply',
    id: 1,
    value: { name: 'a.docx', ref: 'file:///a.docx', data: 'QUJD' },
  });
  await ask({ id: 2, method: 'save', ref: 'file:///a.docx', data: 'REVG' });
  expect(mockWrite).toHaveBeenCalledWith('file:///a.docx', 'REVG', 'base64');
  expect(
    (await ask({ id: 3, method: 'saveAs', name: 'b.lop', data: 'QUJD' })).value,
  ).toEqual({ name: 'b.lop', ref: 'file:///b.lop' });
});

test('makes a PDF at the size the editor asks for and saves it', async () => {
  const m = { method: 'pdf', name: 'a.pdf', html: '<p>', width: 595.3, height: 842 };
  expect((await ask({ id: 5, ...m, margins: [1, 2, 3, 4] })).value).toBe(true);
  expect(mockPdf.mock.calls[0][0]).toMatchObject({
    html: '<p>',
    width: 595,
    height: 842,
    paddingRight: 2,
    paddingLeft: 4,
  });
  expect(mockWrite).toHaveBeenCalledWith('/cache/a.pdf', 'UERG', 'base64');
});

test('downloads fonts for the editor, from safe addresses only', async () => {
  const get = (url: string) => ask({ id: 7, method: 'get', url });
  expect((await get('https://fonts.example/a.ttf')).value).toBe('QUJD');
  expect((await get('https://fonts.example/missing')).error).toMatch(/404/);
  expect((await get('file:///data/secret')).error).toMatch(/https/);
});

test('tells the editor the app version', async () => {
  expect((await ask({ id: 6, method: 'version' })).value).toBe('1.0');
});

test('reports problems and keeps the page on its own address', async () => {
  expect((await ask({ id: 4, method: 'nope' })).error).toMatch(/Unknown/);
  expect(mockProps.onShouldStartLoadWithRequest({ url: 'https://x.y/' })).toBe(
    false,
  );
});
