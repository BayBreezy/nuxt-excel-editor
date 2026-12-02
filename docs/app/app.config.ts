export default defineAppConfig({
  docd: {
    github: {
      repo: 'https://github.com/BayBreezy/nuxt-excel-editor',
      branch: 'main',
      contentDir: 'docs/content',
    },
    ui: {
      header: {
        title: 'Nuxt Excel Editor',
        logo: {
          light: '/logo.svg',
          dark: '/logo.svg',
          alt: 'Nuxt Excel Editor',
          favicon: '/favicon.svg',
        },
      },
      expandNav: true,
      extraLinks: [
        { icon: 'lucide:table-2', label: 'Playground', href: '/demo' },
        {
          icon: 'lucide:book-open',
          label: 'Univer feature catalog',
          href: 'https://docs.univer.ai/overview/features/sheets',
          external: true,
        },
      ],
    },
  },
  seo: {
    titleTemplate: '%s · Nuxt Excel Editor',
    description:
      'A local-first spreadsheet editor for Nuxt: formulas, XLSX and CSV, records mode, and theming that matches your design system.',
  },
})
