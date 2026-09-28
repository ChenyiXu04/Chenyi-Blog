#import "../index.typ": template, tufted
// Title, description, and date are required for the RSS feed.
#show: template.with(
  title: "Opening",
  description: "The first post on Chenyi Blog: what this site is, what I work on, and what I plan to write.",
  date: datetime(year: 2026, month: 9, day: 19),
  lang: "en",
)

= Opening

Hello. This is the first post on #link("https://chenyixu04.github.io/Chenyi-Blog/")[Chenyi Blog].

I am *Chenyi Xu*. My research is mainly in *Computer Graphics*#footnote[The study of generating, representing, and interacting with visual content on computers, from geometry and lighting to rendering and animation. A canonical reference is @foley1990computer.] and *Embodied Intelligence*#footnote[The view that intelligence arises through perception--action loops between an agent and its environment, rather than from disembodied symbol manipulation alone. A classic statement is @brooks1991intelligence.]: how to make 3D content easier to create, and how embodied agents can better understand, navigate, and act in the real or augmented world.

== Why this blog

The academic site #link("https://chenyixu04.github.io/")[chenyixu04.github.io] is a better place for a CV, papers, and a static introduction. I want the blog to stay looser: notes from reading papers, pitfalls in experiments, and the occasional thing that has nothing to do with research but is still worth writing down.

The site is built with #link("https://typst.app/")[Typst] and the #link("https://github.com/Yousa-Mirage/Tufted-Blog-Template")[Tufted Blog Template]. Writing in plain text and compiling it into pages suits someone who likes to revise as they go.

== What comes next

I will probably keep writing along these lines:

- Reading notes on 3D and 4D reconstruction and generation
- Experiment logs on embodied intelligence, including vision-language navigation and VLA
- Short notes on tools, workflows, and writing habits

If you work on something close, or you just want to talk about mahjong, hiking, or podcasts, reach me by #link("mailto:chenyixu2004@gmail.com")[email] or on #link("https://github.com/ChenyiXu04")[GitHub].

That is all for now. See you later.

#{
  set text(lang: "en")
  bibliography("refs.bib", title: "References")
}
