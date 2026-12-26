const path = require('path');
const { getDefaultConfig, mergeConfig } = require('@react-native/metro-config');

/**
 * Metro configuration
 * https://reactnative.dev/docs/metro
 *
 * @type {import('@react-native/metro-config').MetroConfig}
 */
const config = {
  resolver: {
    // Separate apps with their own node_modules.
    blockList: ['editor', 'desktop'].map(
      d => new RegExp(`^${path.join(__dirname, d, '/').replace(/[\\^$.*+?()[\]{}|]/g, '\\$&')}`),
    ),
  },
};

module.exports = mergeConfig(getDefaultConfig(__dirname), config);
