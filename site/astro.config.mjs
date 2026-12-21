import { defineConfig } from 'astro/config';
import starlight from '@astrojs/starlight';
import handsonKit from 'handson-kit';

const repoUrl = 'https://github.com/seekseep/excel-and-vba-handson';

export default defineConfig({
  site: 'https://seekseep.github.io',
  base: '/excel-and-vba-handson',
  trailingSlash: 'always',
  integrations: [
    starlight({
      plugins: [
        handsonKit({
          repo: repoUrl,
          // 章ごとに別のブックで始め直す
          previousAcrossChapters: false,
          indexPage: 'sections/INTRODUCTION.md',
          switches: ['platform', 'os'],
          theme: 'light',
          // handsondo.dev にも同じ教材があるので、検索エンジンにはそちらを本物と伝える
          canonicalSite: 'https://handsondo.dev',
        }),
      ],
      title: 'はじめての VBA ハンズオン',
      description: 'Excel 作業を自動化しよう',
      locales: {
        root: { label: '日本語', lang: 'ja' },
      },
      sidebar: [
        { label: 'はじめに', link: '/' },
        {
          label: '準備',
          items: [
            { label: 'Excel と Google スプレッドシート', link: '/getting-started/' },
            // 準備の章（sections/00-setup/）。03-basics（基本的な知識）は付録に置く（横山さん 2026-12-13）。
            { label: 'Excel の準備', link: '/00-setup/01-excel/' },
            { label: 'スプレッドシートの準備', link: '/00-setup/02-sheets/' },
          ],
        },
        // Starlight v0.39+ では autogenerate を items 配列に入れる（label と autogenerate を同階層に書けない）。
        // 章（セクション）を追加したらここに足す。
        { label: '1. その手作業は必要？', items: [{ autogenerate: { directory: '01-why-automate' } }] },
        { label: '2. 初めてのマクロ', items: [{ autogenerate: { directory: '02-first-macro' } }] },
        { label: '3. 関数をマクロで再現', items: [{ autogenerate: { directory: '03-reproduce-functions' } }] },
        { label: '4. マクロにしかできないこと', items: [{ autogenerate: { directory: '04-what-vba-can-do' } }] },
        { label: '5. 請求書を作ろう', items: [{ autogenerate: { directory: '05-invoice-button' } }] },
        { label: '6. 扱いやすい表', items: [{ autogenerate: { directory: '06-table-design' } }] },
        {
          label: '付録',
          items: [
            { label: '基本的な知識', link: '/00-setup/03-basics/' },
            { label: 'この教材の作り方', link: '/how-this-was-made/' },
          ],
        },
        { label: 'ライセンス', link: '/license/' },
      ],
    }),
  ],
});
