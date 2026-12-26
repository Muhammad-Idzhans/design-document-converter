import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  output: "standalone",
  // Next.js would save its own copies of the pages in .next/server/route-cache and prefer them to the pages of a newer
  // build. A deployment that leaves that folder in place then keeps showing the old pages, also after a restart.
  experimental: { isrFlushToDisk: false },
};

export default nextConfig;
