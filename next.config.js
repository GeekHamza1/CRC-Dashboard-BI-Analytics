/** @type {import('next').NextConfig} */
const nextConfig = {
  output: 'export',
  distDir: process.env.NODE_ENV === 'development' ? '.next-dev' : '.next',
  trailingSlash: true,
  skipTrailingSlashRedirect: true,
  transpilePackages: ['recharts'],
  images: {
    unoptimized: true,
  },
};

module.exports = nextConfig;
