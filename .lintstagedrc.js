module.exports = {
  '*.{ts,tsx}': (files) => {
    // Filter out files that should be ignored
    const filesToLint = files.filter((file) => {
      const normalizedPath = file.replace(/\\/g, '/');

      // Exclude localization directories
      if (normalizedPath.includes('/loc/')) return false;

      // Exclude config directories
      if (normalizedPath.includes('/config/')) return false;

      // Exclude root-level TypeScript declaration files
      if (normalizedPath.endsWith('.d.ts') && !normalizedPath.includes('/src/')) return false;

      // Include everything else
      return true;
    });

    if (filesToLint.length === 0) return [];

    return [
      `eslint --fix --max-warnings=0 ${filesToLint.join(' ')}`,
      `prettier --write ${filesToLint.join(' ')}`
    ];
  },
  '*.{json,md,yml,yaml}': ['prettier --write']
};
