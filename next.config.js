/** @type {import('next').NextConfig} */
const nextConfig = {
  webpack: (config) => {
    // pdfjs-dist's legacy build references the optional Node canvas package.
    // This app runs PDF.js entirely in the browser, so webpack must not try
    // to bundle the native `canvas` dependency for the Next.js build.
    config.resolve.fallback = {
      ...(config.resolve.fallback || {}),
      canvas: false,
    };
    return config;
  },
};

module.exports = nextConfig;
