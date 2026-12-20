/* MDY Team App settings. None of these are secrets: the app can only read
   or change what the signed-in person is already allowed to on the site. */
window.MDY_CONFIG = {
  clientId: 'd52a2c56-5fe7-45c3-b64b-ca7894636b0a',
  tenantId: 'b1c142e7-4b0a-4f5f-a265-0144f240cfe0',
  siteHost: 'alehzayisgemara.sharepoint.com',
  siteUrl: 'https://alehzayisgemara.sharepoint.com',
  timeZone: 'Asia/Jerusalem',
  lists: {
    tracker: 'a3b84530-0e04-4c0c-9b37-c09e1c148337',
    deadlines: '97d2c140-5a78-45d6-aa0f-12751b213469',
    feedbackTitle: 'Team Feedback'
  },
  masechtos: ['Kerisos', 'Meilah', 'Tamid', 'Middos', 'Kinnim', 'Temurah', 'Berachos', 'Shabbos'],
  prefixes: { Kerisos: 'KER', Meilah: 'MEI', Tamid: 'TAM', Middos: 'MID', Kinnim: 'KIN', Temurah: 'TEM', Berachos: 'BER', Shabbos: 'SHA' },
  /* Aleh Zayis Gemara masechtos (Berachos onward) share the Berachos stages, desks and stage owners, as on the site
     (AZG_MAS in the MDY Lookup bundle; Shabbos set up 10 Dec 2026, dormant: no tracker rows until it goes live) */
  azgMasechtos: ['Berachos', 'Shabbos'],
  resourcesFolder: 'Resources',
  siteAssetsDrive: 'b!-uVDfUf5LEeRULpN1gypU3ud3ezGcDxOi7ykzS1m9EU_rOsoceDARo88MgL_5cmC',
  contactsPage: 'Contacts.aspx',
  /* Volumes in production, shown at the top of the Tracker as on the site's Workflow page.
     A volume shows from its 'from' date (Israel time) until every amud in it is Final. */
  volumes: [
    { name: 'Kerisos', masechtos: ['Kerisos'], from: '' },
    { name: 'Meilah', masechtos: ['Meilah'], from: '2026-10-25' },
    { name: 'Kinnim \u2013 Tamid \u2013 Middos', sub: 'Kinnim \u00b7 Tamid \u00b7 Middos', masechtos: ['Kinnim', 'Tamid', 'Middos'], from: '2026-10-25' },
    { name: 'Berachos', masechtos: ['Berachos'], from: '' },   /* Perek 4 first (go-live, YB) */
    { name: 'Shabbos', sub: 'Volume One \u00b7 Perakim 1\u20138', masechtos: ['Shabbos'], from: '' }   /* 10 Dec 2026, as on the site: no rows until it goes live, so no tile */
  ],
  /* Masechtos that run on their own, shorter list of stages instead of every choice on the tracker's Stage column.
     The Meilah volume has eight (YB, 26 Oct 2026).
     Kerisos (YB, 28 Oct 2026) runs on one list, New and Old rows alike: no Run, no Edited 2 before Kramer, no Post Kramer,
     Mevukar 2, Edited 3 or Review 2; after Kramer it is Edited 2, Proofread, Final, and Closed is now Final.
     An entry may also carry workflow: 'New'/'Old' to apply only to rows whose Workflow column says so (none does today). */
  workflows: [
    { name: 'Meilah volume', masechtos: ['Meilah', 'Kinnim', 'Tamid', 'Middos'],
      stages: ['Open', 'Generated', 'Edited', 'Mevukar', 'Kramer', 'Edited 2', 'Proofread', 'Final'] },
    { name: 'Kerisos', masechtos: ['Kerisos'],
      stages: ['Open', 'Generated', 'Edited', 'Reviewed', 'Mevukar', 'Kramer', 'Edited 2', 'Proofread', 'Final'] },
    /* Berachos (YB, 3 Nov 2026): no Kramer; final editing (R' Waldman, R' Bressler), then the final check (AI Checked)
       and the AI proofread before the proofreader */
    { name: 'Berachos', masechtos: ['Berachos', 'Shabbos'],
      stages: ['Open', 'Generated', 'Edited', 'Mevukar', 'Final Edited', 'Mevaker Review', 'Proofread', 'Final'] } /* Mevaker Review (YB, 15 Nov 2026): after the final editor, a mevaker reviews it in his own Final Editing folder (R' Goodman) */ /* AI Checked and AI Proofread removed (YB, 5 Nov 2026): the AI steps send emails and never move the tracker */
  ],
  /* Who may move an Aleh Zayis Gemara amud forward INTO Proofread or Final (YB, 8 Dec 2026: "i cant have mistakes like this"),
     the same table as the site's WX_STAGE_OWNERS: Proofread is Mrs. Mayer's mark (her hand-in), Final is the final editor's.
     Anyone else's move into them is refused on the Tracker and in Submit, as on My Desk and the Workflow board. A move back is
     never refused. Applies to the azgMasechtos.
     Final Edited too (YB, 19 Dec 2026: "make sure this doesn't occur more"): on 18 Dec R' Ochs's My Desk moved 24a Mevukar ->
     Final Edited, so it sat on R' Goodman's desk for Mevaker Review before anyone final-edited it. A forward move that jumps
     over an owned stage (Mevukar straight to Mevaker Review) needs that stage's owner too. */
  stageOwners: { 'Final Edited': ['bressler', 'waldman'], 'Proofread': ['mayer', 'bressler', 'waldman'], 'Final': ['bressler', 'waldman'] },
  /* A row still on a stage that has been taken off its workflow moves on to this one with Next / Submit (28 Oct 2026). */
  retiredNext: { 'Written': 'Edited', 'Run': 'Edited', 'Post Kramer': 'Edited 2', 'Edited 3': 'Proofread', 'Review 2': 'Proofread', 'Mevukar 2': 'Proofread', 'Check': 'Final', 'Closed': 'Final' },
  /* Ask Claude: the team's relay to the Claude API. It holds the key and checks the person's Aleh Zayis sign-in. */
  askRelay: 'https://mdy-claude.yaakovbressler1.workers.dev/',
  /* Ask Chaim Levy's second set of tools (ask-tools.js: live files, attachments, marked-up Word files, the team chat and
     feedback sheets). The tools only run once the relay offers them; this switch shows the attach button. Turn it on
     together with the relay update. */
  askExtras: true,
  chatUrl: 'https://chat.google.com/room/AAQAnjn0HSU?cls=5',
  /* Everyone on the team by both addresses: some sign in with their Aleh Zayis (tenant) address, some with their
     personal one (YB, 1 Nov 2026). The key is the surname, as the Deadlines list's Who column has it.
     The same table is in the site's MDY Lookup bundle (WX_TEAM); change both together. */
  team: [
    { key: 'bressler', name: 'R\u2019 Yaakov Bressler', mail: ['yaakovbressler@alehzayismdy.onmicrosoft.com', 'y.bressler@alehzayis.com', 'yaakovbressler1@gmail.com'] },
    { key: 'ochs', name: 'R\u2019 Chaim Ochs', mail: ['chaimochs@alehzayismdy.onmicrosoft.com', 'chaimochs@gmail.com'] },
    { key: 'muller', name: 'R\u2019 Shlomo Muller', mail: ['shlomomuller@alehzayismdy.onmicrosoft.com', 'shlomoymuller@gmail.com'] },
    { key: 'goodman', name: 'R\u2019 Shimi Goodman', mail: ['shimigoodman@alehzayismdy.onmicrosoft.com', 'shimigoodman26@gmail.com'] },
    { key: 'waldman', name: 'R\u2019 Shai Waldman', mail: ['shaiwaldman@alehzayismdy.onmicrosoft.com', 'shaiwaldman5@gmail.com'] },
    { key: 'langer', name: 'R\u2019 Alexander Langer', mail: ['alexanderlanger@alehzayismdy.onmicrosoft.com', 'alexander21057@gmail.com'] },
    { key: 'rosenfeld', name: 'R\u2019 Dovid Rosenfeld', mail: ['dovidrosenfeld@alehzayismdy.onmicrosoft.com', 'dcrosenfeld18@gmail.com'] },
    { key: 'spetner', name: 'R\u2019 Kehos Spetner', mail: ['kehosspetner@alehzayismdy.onmicrosoft.com', 'kennethspet2020@gmail.com'] },
    { key: 'shonek', name: 'R\u2019 Nochum Aharon Shonek', mail: ['nashonek@alehzayismdy.onmicrosoft.com', 'nas35one@gmail.com'] },
    { key: 'prager', name: 'R\u2019 Moshe Prager', mail: ['mosheprager@alehzayismdy.onmicrosoft.com', 'm.prager@alehzayis.com', 'mprager@norfolkkollel.com'] },
    { key: 'mayer', name: 'Mrs. Yehudis Mayer', mail: ['yehudismayer@alehzayismdy.onmicrosoft.com', 'mayeryehudis@gmail.com'] },
    { key: 'revah', name: 'R\u2019 Asher Revah', mail: ['asherrevah@alehzayismdy.onmicrosoft.com', 'revahasher@gmail.com'] },
    { key: 'schneider', name: 'R\u2019 Itzy Schneider', mail: ['itzyschneider@alehzayismdy.onmicrosoft.com', 'itzy.schneider@gmail.com'] },
    { key: 'greenes', name: 'R\u2019 Chaim Greenes', mail: ['chaimgreenes@alehzayismdy.onmicrosoft.com', 'cd.greenes@alehzayis.com', 'cgopmi@gmail.com'] },
    { key: 'szimonowitz', name: 'R\u2019 Shimon Szimonowitz', mail: ['s.szimonowitz@alehzayis.com'] }
  ],
  /* Days an amud has sat in one stage before its tag turns amber, then red (as on the site's Workflow cards) */
  stale: { warn: 7, late: 14 },
  /* Graphics review buttons (as on the site's Graphics page): who acts in which folder, and where a picture goes.
     The site owners (gfxAdmins) see the buttons everywhere. */
  gfxReview: {
    'Needs Approval': { who: 'shonek', acts: [{ label: 'Approve', to: 'Ready for Designing', go: true }, { label: 'Reject', to: 'Rejected', why: true }] },
    'Ready for Review': { who: 'muller', acts: [{ label: 'Accept', to: 'Ready to Go', go: true }, { label: 'Send back', to: 'Rejected', why: true }] }
  },
  gfxAdmins: ['bressler', 'revah'],
  /* Claude/Graphics/Guidelines.docx, the file the graphics task follows and the team edits, linked from the Graphics screen as on the
     site's Graphics page (and, through My work, the card on R' Shonek's desk, 17 Dec 2026) */
  /* by its address, not Doc.aspx, so a click opens it in the Word app (17 Dec 2026); ?web=1 is the browser fallback on a phone */
  graphicsGuidelines: '/Shared%20Documents/Claude/Graphics/Guidelines.docx?web=1',
  /* the site's Open Questions page (anyone on the team can vote and, since 17 Dec 2026, ask a new question there) */
  questionsPage: 'SitePages/Open-Questions.aspx',
  /* The site's page modules that the app shows as its own screens (20 Dec 2026, YB: "make all new additions to the site
     available on the app"): site-pages.js loads each live from the site, so they change with the site. sitePage = the
     page on the site, whose links in the app (My work, the modules' own See also lines) stay in the app. Pace's anchor
     is its page's placeholder text part, which the app supplies so the module can mount as it does on the site. */
  siteModules: {
    shtender: { label: 'Shtender', path: '/SiteAssets/MDYLookup/app/mdy-mesivta.js', global: 'MDYMesivta', sitePage: ['Shtender.aspx', 'Mesivta.aspx'] },
    workshop: { label: 'English Workshop', path: '/SiteAssets/MDYLookup/app/mdy-workshop.js', global: 'MDYWorkshop', sitePage: ['English-Workshop.aspx'] },
    pace: { label: 'My Pace', path: '/SiteAssets/MDYLookup/app/mdy-pace.js', global: 'MDYPace', sitePage: ['My-Pace.aspx'], anchor: 'e5a7c0d2-4b19-4f3e-9a61-7ace00000001' }
  },
  /* The Editing Workshop (live on the site 20 Dec 2026) edits a Word file in the page with Word for the web and guards its
     Hebrew. It needs the site itself (Word in a frame, saves with the site's own sign-in), so the app opens it on the site
     in a new tab: ?amud=Berachos%2017a for an amud. */
  editshopPage: 'SitePages/Editing-Workshop.aspx',
  /* The site's Home page: My work's What's new and tips are read from it, as the site's Home shows them */
  homePage: 'Home.aspx',
  /* The site pages that open an amud's latest file and its version history */
  openAmudPage: 'SitePages/Open-Amud.aspx',
  historyPage: 'SitePages/History.aspx',
  graphicsStages: ['Requests', 'Writer Requests', 'Prompts', 'Needs Approval', 'Ready for Review', 'Ready for Designer', 'Ready for Designing', 'Pending Charts', 'Ready to Go', 'Rejected'],
  /* The site's colour key, one colour per stage */
  stageColors: {
    /* toned to match the site's sleeker look (8 Nov 2026); the same hues as before */
    'Open': '#c9483b', 'Generated': '#d9822b', 'Written': '#d9822b', 'Edited': '#8b6348',
    'Reviewed': '#9b4f96', 'Run': '#9b4f96', 'Edited 2': '#2a5db0', 'Mevukar': '#7b3fa8',
    'Kramer': '#5f7c8a', 'Post Kramer': '#2b8fa3', 'Edited 3': '#b8456f', 'Review 2': '#b59a1c',
    'Mevukar 2': '#b59a1c', 'Proofread': '#6f9e2e', 'Check': '#00695c', 'Final': '#1f8a4c', 'Closed': '#1f8a4c',
    /* Berachos stages, the same colours as its tab on the site's Amud Tracker */
    'Final Edited': '#2a5db0', 'Mevaker Review': '#2b8fa3', 'AI Checked': '#2b8fa3', 'AI Proofread': '#5f7c8a'
  }
};
