#import "../index.typ": template, tufted
#show: template.with(
  title: "Blog",
  description: "Some blog examples",
)

= Blog

== 2026

#link("/Chenyi-Blog/itinerary/tibet-itinerary.html")[西藏计划]

#tufted.blog-entry(
  date: datetime(year: 2026, month: 09, day: 28),
  path: "2026-09-28-daily-notes/",
  title: "About EIT HAI LAB",
)
#tufted.blog-entry(
  date: datetime(year: 2026, month: 09, day: 20),
  path: "2026-09-20-daily-notes/",
  title: "Daily Notes",
)
#tufted.blog-entry(
  date: datetime(year: 2026, month: 09, day: 19),
  path: "2026-09-19-opening/",
  title: "Opening",
)


