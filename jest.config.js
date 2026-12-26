module.exports = {
  preset: '@react-native/jest-preset',
  testPathIgnorePatterns: ['/node_modules/', '<rootDir>/editor/', '<rootDir>/desktop/'],
  modulePathIgnorePatterns: ['<rootDir>/editor/', '<rootDir>/desktop/'],
  transformIgnorePatterns: [
    'node_modules/(?!((jest-)?react-native|@react-native(-community|-documents)?|@dr\\.pogodin)/)',
  ],
};
