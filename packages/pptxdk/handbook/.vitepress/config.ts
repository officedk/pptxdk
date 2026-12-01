import { defineConfig } from "vitepress";

const base = "/pptxdk/";
const version = process.env.PPTXDK_HANDBOOK_VERSION;

export default defineConfig({
  base,
  srcDir: ".build/pages",
  outDir: ".build/dist",
  cacheDir: ".build/cache",
  cleanUrls: true,
  head: [
    ["link", { rel: "icon", type: "image/svg+xml", href: `${base}logo.svg` }],
  ],
  locales: {
    root: {
      label: "English",
      lang: "en-US",
      title: "pptxdk",
      description: "From TypeScript to PowerPoint and back.",
      themeConfig: {
        nav: [
          { text: "Story", link: "/story" },
          { text: "Guide", link: "/guide/first-deck" },
          { text: "Compatibility", link: "/reference/compatibility" },
          ...(version
            ? [
                {
                  text: `v${version}`,
                  link: `https://github.com/officedk/pptxdk/tree/${encodeURIComponent(`@officedk/pptxdk@${version}`)}`,
                },
              ]
            : []),
        ],
        sidebar: [
          {
            text: "Overview",
            items: [{ text: "Why pptxdk Exists", link: "/story" }],
          },
          {
            text: "Guide",
            items: [
              {
                text: "Install and Build Your First Deck",
                link: "/guide/first-deck",
              },
              { text: "Author a Deck", link: "/guide/authoring" },
              { text: "Import, Edit, and Rebuild", link: "/guide/round-trip" },
            ],
          },
          {
            text: "Reference",
            items: [
              {
                text: "Mechanism Compatibility",
                link: "/reference/compatibility",
              },
            ],
          },
        ],
      },
    },
  },
  themeConfig: {
    logo: { src: "/logo.svg", alt: "logo" },
    search: {
      provider: "local",
    },
    socialLinks: [
      { icon: "github", link: "https://github.com/officedk/pptxdk" },
    ],
  },
});
