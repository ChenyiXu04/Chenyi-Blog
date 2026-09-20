#import "../index.typ": template, tufted
// 如需生成 RSS feed，必须填写 title、description 和 date 元数据
#show: template.with(
  title: "开篇",
  description: "Chenyi Blog 的第一篇文章：关于这个站点、我在做什么，以及接下来会写些什么。",
  date: datetime(year: 2026, month: 9, day: 19),
  lang: "zh",
)

= 开篇

你好。这里是 #link("https://chenyixu04.github.io/Chenyi-Blog/")[Chenyi Blog] 的第一篇。

我是 *Chenyi Xu*，目前在杭州电子科技大学读本科，研究兴趣主要在 *Computer Graphics*#footnote[The study of generating, representing, and interacting with visual content on computers, from geometry and lighting to rendering and animation. A canonical reference is @foley1990computer.] 和 *Embodied Intelligence*#footnote[The view that intelligence arises through perception--action loops between an agent and its environment, rather than from disembodied symbol manipulation alone. A classic statement is @brooks1991intelligence.]：如何让 3D 内容更容易创建，以及具身智能体如何更好地理解、导航并作用于真实（或增强）世界。

== 为什么开这个博客

学术主页 #link("https://chenyixu04.github.io/")[chenyixu04.github.io] 更适合放简历、论文和静态介绍。博客这边我想留一点更松的空间：记录读论文时的想法、实验里踩过的坑，以及偶尔和科研无关、但值得写下来的东西。

这个站点基于 #link("https://typst.app/")[Typst] 与 #link("https://github.com/Yousa-Mirage/Tufted-Blog-Template")[Tufted Blog Template] 搭建。用纯文本写内容、编译成网页，对喜欢边写边改的人很友好。

== 接下来会写什么

大概会围绕这些方向更新：

- 3D / 4D 重建与生成相关的阅读笔记
- Vision-Language Navigation、VLA 等具身智能方向的实验记录
- 一些工具、工作流和写作习惯上的小总结

如果你也在做相近的方向，或者只是路过想聊聊 Mahjong / 徒步 / podcast，欢迎通过 #link("mailto:chenyixu2004@gmail.com")[邮件] 或 #link("https://github.com/ChenyiXu04")[GitHub] 联系我。

先写到这里。之后见。

#{
  set text(lang: "en")
  bibliography("refs.bib", title: "References")
}
