# Social media tracking: Teman Journey Instagram

Trend-level read of @temanjourney_id, July 2025 to 22 Nov 2026 (260 posts). First pass: angles only, not post-by-post.
Internal. Written 25 Nov 2026.

## Files

| Path | What it is |
|---|---|
| `raw/IG_posts_2025-07-01_2025-12-30.csv` | Meta Business Suite post export, 59 posts. |
| `raw/IG_posts_2025-12-31_2026-11-23.csv` | Same export, 201 posts. |
| `raw/IG_insight_overview_2025.webp`, `raw/IG_insight_overview_2026-ytd.webp` | Account overview screenshots (views, reach, organic vs ads). |
| `analysis/load.py` | Loads both exports, renames columns, tags format and a **keyword-based theme** (rough proxy, to be replaced by manual tags). |
| `analysis/trends.py` | Prints the tables below. Run with the `ind5003` Python: `python -I trends.py`. |
| `raw/Meta_ads_invoice_2025-06-21_2026-11-26.csv` | Meta billing export (ad account), 21 Jun 2025 to 26 Nov 2026. |
| `raw/_confidential/` | Counseling admin tracker and session ledger (client names). **Git-ignored; never commit or share.** |
| `analysis/counseling.py` | De-identified read of those two files: source to payment, prices, TJ share, SOP step completion. |
| `analysis/funnel.py` | Joins monthly ad charges with the leads recap (read in place, names dropped) and post follows. |
| **`TJ_Growth_View_2026.xlsx`** | **One view of the strategy: B2B volume, B2C audience (followers), B2C counseling, by month. No client names. Rebuild with `analysis/build_growth_view.py`.** |
| `raw/IG_audience_2026-10-*.csv` | Meta Business Suite Audience exports (UTF-16): daily follows 19 Sep to 15 Oct. Their 'Instagram followers' value (563/567) is **not** the follower count. |
| `raw/IG_followers_by_join_month_2026-11-24.csv`, `raw/IG_account_insights_2026-08-26_2026-11-23.csv` | Counts only, from the Instagram data download: current followers by join month; 90-day follows, unfollows, reach, demographics. |
| `raw/_confidential/IG_data_download_2026-11-24/` | The download itself (follower usernames). Git-ignored. |
| `analysis/organic.py` | Organic vs boosted growth by quarter, and the unfollow estimate. |
| `analysis/content.py` | Cost per follower (organic vs boosted), topic tagging and clustering of captions, which content wins follows vs chats. Sheet `Content`. |
| `analysis/build_deck.py` | Builds `deck/TJ_Strategi_Konten_2027.pptx` (25 slides, Bahasa): yearly recap, semesters, content types with real post examples, keywords for follows vs chats, boost rules, B2B. `keyword_drivers()` in `content.py` gives the keyword numbers. |
| `analysis/deck_charts.py` | Draws the deck charts (matplotlib, Bahasa labels) into `deck/charts/`: monthly trend, semester conversion, post-level format strip, topic bubble, model forest plot, keyword lollipops, follower-vs-chat matrix, boost scatter, quarterly cost, chats by campaign; later c15 to c19 (engagement trend, trifecta heatmap, ML importance, ad-adjusted chat lift, quarterly seasonality of followers, chats and spend). Run it before `build_deck.py`. |
| `analysis/engagement.py` | Likes, saves, shares and comments per 1,000 organic reach by format, topic, caption job and opening; NB GLM per outcome; gradient boosting with repeated CV and permutation importance; trifecta index (share, save, follow, chat). Charts c15 to c17. |
| `analysis/coreitera_orders.py` | Career Compass orders Teman Journey brought to Coreitera (events, TJ organic, ads), read from the confidential income recap with names dropped. Telering, BI and internal test orders excluded. Feeds the order slide in the deck. |
| `analysis/psych_posts.py` | Psychologist posts on the feed split into introductions, promos and events, and posts where a psychologist explains a topic; organic follow rate and ad-adjusted chat per group. |
| `analysis/vision.py` | Offline machine-vision read of reels, single images and stories (OpenCV faces and cuts, Apple Vision OCR, CLIP archetype). Stories: profile visits, replies, leaving, forward taps and staying, controlled for position in the day's sequence. Feed: five pre-registered features vs organic follows and saves, plus a top-10 / bottom-10 teardown. Feature cache in `raw/_confidential/`. |
| `analysis/dm_funnel.py` | Instagram DM funnel 2026 from the private message download (kept outside the repo). Classifies each thread by purpose and product, then tracks reply, price, WhatsApp or booking link, reply after link, and paid orders matched by name in memory. Also covers reply time, top questions, the link-in-first-reply test, and ad cost per chat with DMs added. Writes only de-identified per-thread rows to `raw/_confidential/dm_threads_2026.csv`. |
| `analysis/topic_portfolio.py` | Share of posts vs organic follow and ad-adjusted chat per NMF word cluster, tagger topic, named-feeling captions and childhood-memory captions. Feeds the portfolio slide. |
| `analysis/chat_model.py` | Daily IG chats in 2026 modelled with ad spend (3-day, log), month and weekday held equal (negative binomial, robust errors), so each content group's chat lift is net of ads; Benjamini-Hochberg q-values across all groups. Chart c18. |
| `analysis/ads.py` | Splits the billing rows into top-ups and real ad charges (reconciles to the export totals), then joins monthly spend with post results. |
| `analysis/forecast_2027.py` | 2027 forecast of followers, chats and paid clients under a Rp20M ad budget with a conversion gate at the end of Q1. Negative binomial follow model with a topic random effect (empirical Bayes), source-split funnel with beta priors from Aug-Nov 2026, Monte Carlo P10/P50/P90. Writes `deck/forecast_2027.json`. |
| `analysis/forecast_charts.py`, `analysis/build_forecast_xlsx.py` | Charts c20 to c22 for the forecast slides, and **`deck/TJ_Proyeksi_2027.xlsx`** (Bahasa): editable assumptions, monthly plan, formula forecast, gate sheet with columns for March actuals, format and topic mix, simulation bands. Run `forecast_2027.py` first. |

Post exports are lifetime totals per post. They do **not** split organic and paid per post, and they have no profile visits, link clicks or bookings.

## The answer in one paragraph

Reach grew a lot in 2026, but about half of it was paid, and the posts that win followers are not the ones we post most.
2026 views are 1.19M against 149k in 2025, yet 576k (48%) came from ads. Organic views still grew about 4x (149k to 610k).
The best signal is the **typical post**: median reach per post was flat at about 550-650 until Q2 2026, then doubled
to 1,200-1,500 in Q3-Q4. Followers per 1,000 reached also improved (1.7-2.4 in 2025 to about 4 in H2 2026).
The **hits** are career-transition topics, Reels and educational posts. The **misses** are a feed weighted to
emotional quote posts, boosted posts that bought reach without depth, almost no B2B proof, and no link from Instagram to bookings.

## Trend table (by quarter, from post exports)

| Quarter | Posts | Reels share | Median reach per post | Posts reaching 5k+ (likely boosted) | New follows from posts | Follows per 1k reach | Saves + shares per 1k reach |
|---|---|---|---|---|---|---|---|
| 2025 Q3 | 22 | 30% | 531 | 0 | 26 | 2.4 | 6.7 |
| 2025 Q4 | 37 | 30% | 561 | 0 | 43 | 1.7 | 20.0 |
| 2026 Q1 | 77 | 20% | 531 | 13 | 731 | 3.1 | 6.2 |
| 2026 Q2 | 36 | 10% | 668 | 5 | 133 | 1.7 | 6.3 |
| 2026 Q3 | 51 | 30% | 1,505 | 9 | 706 | 4.5 | 8.7 |
| 2026 Q4 (to 22 Nov) | 37 | 20% | 1,207 | 4 | 313 | 3.9 | 13.6 |

## What is changing

1. **Paid reach is now half the account.** Ads started in 2026 (none in 2025). January's boosts gave the biggest spike
   (one post reached 51k), but saves and shares per reach fell from 20 to about 6. Paid reach is wide but shallow.
2. **The organic baseline stepped up in Q3 2026.** Median reach per post doubled while the number of big boosted posts fell.
   This is the healthiest trend in the data.
3. **Posting is uneven.** 25 posts a month in Jan-Mar, 9-15 in Apr-Jun, about 20 in Sep-Oct. Q2 is the weakest quarter on every measure.
4. **Follower conversion is improving.** Followers per 1,000 reached roughly doubled from 2025 to H2 2026.

## Hit and miss against the strategy

Strategy sources: brand skill (Instagram-first, ages 22-35, pillars Heart / System / Tool), `CompanyWideAnalysis/README.md`
(B2C funnel = followers x booking rate; ads kept only if they earn 1.7x their cost; B2B is 88% of 2027 sales).

| | Finding (2026) | Read |
|---|---|---|
| Hit | **Reels**: median reach 1,815 vs 644 for carousels; 6.8 follows per 1k reach vs 2.5. But only 21% of posts. | Under-used format. |
| Hit | **Education (System)** posts: 4.8 follows and 8.8 saves/shares per 1k reach, the best of the regular themes. | The "wise older sibling with data" voice works. |
| Hit | **Career transition** (career switch, kerja beda jurusan, LPDP, career reading) keeps appearing among top follow-earners. | Confirms the 22-35 career-confusion pain point. This is also the Coreitera Career Compass entry point. |
| Miss | **Emotional quote posts** are 42% of 2026 posts but earn 2.8 follows and 4.7 saves/shares per 1k reach, the weakest. | Too much Heart, not enough System and Tool. |
| Miss | **Boosting** bought 576k views for Rp10.5M. Follows track the content, not the spend (see Paid section). We cannot see bookings. | The 1.7x rule cannot be checked today. |
| Miss | **B2B proof** (BI, Kemendikdasmen, Metro TV): 4 posts in 2026, none in H1. | If Instagram should also support B2B trust, it is absent. Decide whether that job belongs to LinkedIn. |
| Watch | **Hiring and internship posts** are the biggest hits (7 follows and 31 saves/shares per 1k reach). | They pull psychology students and job seekers, not buyers. Follower growth may be partly the wrong audience. |

## Paid: what the ad money bought

Source: Meta billing export. The export lists prepaid **top-ups** and real **ad charges** under the same label.
Top-ups total Rp11.15M ("Total Dana Tambahan"); charges total **Rp10.60M** ("Jumlah Total Tagihan"). The script checks both totals.
The export also shows VAT 12% of Rp1.04M; confirm with finance whether it is on top of the Rp10.60M.

| Month (2026) | Ad spend (Rp k) | Posts | Median reach per post | New follows | Spend per follow (Rp) |
|---|---|---|---|---|---|
| Jan | 1,468 | 25 | 639 | 437 | 3,360 |
| Feb | 2,042 | 25 | 638 | 84 | 24,309 |
| Mar | 1,641 | 27 | 349 | 210 | 7,816 |
| Apr | 827 | 12 | 582 | 50 | 16,531 |
| May | 346 | 15 | 685 | 55 | 6,288 |
| Jun | 415 | 9 | 3,126 | 28 | 14,825 |
| Jul | 542 | 19 | 591 | 238 | 2,276 |
| Aug | 329 | 10 | 2,868 | 320 | 1,027 |
| Sep | 1,376 | 22 | 1,986 | 148 | 9,299 |
| Oct | 944 | 23 | 1,688 | 156 | 6,050 |
| Nov (to 25th) | 524 | 16 | 583 | 157 | 3,335 |
| **2026 total** | **10,453** | 201 | | 1,883 | **5,551** (best case: every follow credited to ads) |

What it says:
1. **Spend is small and steady:** about Rp0.95M a month, close to the "Rp1M today" in the 2027 model.
2. **Paid views are cheap:** about Rp18 per paid view (Rp18k per 1,000), from 576k paid views.
3. **Follows follow the content, not the money.** Spend and follows barely move together (correlation 0.15 across 2026 months).
   The two best follow months (Jul, Aug: 238 and 320) had among the lowest spend (Rp0.3-0.5M); they were driven by a hiring post and a Reel.
   The heaviest spend month (Feb, Rp2.0M) gave 84 follows, about Rp24k each.
4. **For the plan:** the 2027 model adds Rp3.5M a month to ads (Rp4.5M in total). Under the 1.7x rule that needs about Rp7.7M
   a month of revenue traced to Instagram, roughly 8-15 counselling sessions at Rp500k-1M. Today we cannot trace even one,
   so the extra Rp3.5M should wait until bookings are tagged by source.

## Spend to counseling and spend to followers (2026, first cut)

Source: ad charges (above) joined with the leads recap `CoreItera-Strategy/Dokumen Rekapitulasi LEADS Marketing.xlsx`
(read in place by `analysis/funnel.py`, aggregates only, no names). "Lead" = a person who chatted; "form" = filled the
registration form. **A form is not yet a paid session.** Both cost columns charge the *whole* month's spend to one outcome,
so they are upper bounds and cannot be added together.

| 2026 | Ad spend (Rp k) | Instagram leads | Instagram forms | Follows | Spend per IG lead (Rp k) | Spend per IG form (Rp k) | Spend per follow (Rp) |
|---|---|---|---|---|---|---|---|
| Jan-Apr | 5,978 | 23 | 7 | 781 | 260 | 854 | 7,654 |
| May-Jul | 1,303 | 3 | 1 | 321 | 434 | 1,303 | 4,058 |
| Aug-Nov | 3,192 | 85 | 9 | 781 | 38 | 355 | 4,087 |
| **Total** | **10,453** | **111** | **17** | **1,883** | **94** | **615** | **5,551** |

What it says:
1. **Chats got about 7x cheaper from August** (Rp260k to Rp38k per Instagram lead). That is when the leads recap started being filled properly and psychologist-profile content began, so part of the jump is better recording.
2. **Chats from ads rarely become forms.** Tagged ad campaigns (Profile Psikolog, Q&A Psi Vania, Perkenalan Psi Nabila, Tes Penjurusan) gave 53 leads and 3 forms (6%).
   Organic, word of mouth and website/event leads convert at 33-100%. Ads buy cheap chats with low intent.
3. **About 1 in 6 Instagram chats fills the form** (17 of 111). Across all sources it is 1 in 5.
4. **64% of leads have no campaign recorded**, so most chats cannot yet be traced to a post or an ad.

## Counseling outcomes: who actually pays (2026)

Source: admin tracker `Ceklis_SOP_Admin_Konseling_TJ_v2-1` (one row per session since Oct 2026) and the session ledger
`_Data Konseling 2026.xlsx` (all month sheets, Jan-Oct filled). Both hold client names, so they sit in `raw/_confidential/`, which is
**git-ignored**. `analysis/counseling.py` replaces names with numbers before printing anything.

| Where the client heard of TJ | Registrations | Paid | Paid share |
|---|---|---|---|
| Relasi / teman (word of mouth) | 8 | 7 | 88% |
| Website | 4 | 1 | 25% |
| Google / Google Maps | 3 | 1 | 33% |
| Threads | 1 | 1 | 100% |
| **Instagram** | **3** | **0** | **0%** |
| Total | 19 rows (18 clients) | 10 | 53% |

Unit economics from the 10 paid rows:

| Item | Value |
|---|---|
| Price | Rp500k online, Rp580k offline (Konseling Esensial); Rp1.3M profiling test |
| TJ keeps | 40% of the price (Rp200-232k a session) + Rp17k admin fee. One repeat session was split 50/50 |
| Sessions per client | 1.1 (one client of 9 came back), against 1.4 in the 2027 plan |
| TJ income per client | About Rp270k (Rp250k share + Rp17k fee, × 1.1) |
| **Highest cost per paying client that passes the 1.7x rule** | **About Rp160k** on TJ's share (about Rp400k if measured on the full price) |

What it says:
1. **Instagram has not produced a paying counseling client in this window.** Oct-Nov ad spend was Rp1.47M, the leads recap logged 51 Instagram chats,
   3 reached the tracker, 0 paid. Paying clients come from word of mouth (7 of 10), then website, Google Maps and Threads.
2. **The ad maths cannot work at today's conversion.** To pass 1.7x, one paying client may cost about Rp160k of ads. Aug-Nov ads cost about Rp355k per Instagram *form*, before any form turns into a payment.
3. **So Instagram's real job today is audience and trust, not direct counseling sales.** That supports Engine 2 below, and argues for spending counseling money on what converts: referral (the planned Rp100k credit), Google Maps reviews, and the website.
4. **The ledger shows B2B and Coreitera inside counseling:** in January, 3 of 4 sessions were BI Sibolga EAP vouchers (Rp0 to the client) and 1 was a Career Compass bundle (Rp326k).
   Counseling volume is partly EAP delivery, which must be separated from B2C sales.

### Full-year session ledger (Jan-Oct 2026, all sheets of `_Data Konseling 2026.xlsx`)

| Month | Sessions | Paid | Revenue (Rp k, full price) | Notes |
|---|---|---|---|---|
| Jan | 4 | 1 | 326 | 3 BI Sibolga EAP vouchers (free to client), 1 Career Compass bundle |
| Feb | 2 | 2 | 943 | MHCU counseling, Career Compass bundle |
| Mar | 0 | 0 | 0 | |
| Apr | 2 | 0 | 0 | Career Reading, Rp0 |
| May | 1 | 1 | 299 | |
| Jun | 2 | 2 | 598 | |
| Jul | 2 | 2 | 728 | |
| Aug | 2 | 0 | 0 | Career Reading, Rp0 |
| Sep | 2 | 0 | 0 | Rows carry November dates and no amount |
| Oct | 4 | 4 | 2,080 | New prices |
| **Total** | **21** | **12** | **4,974** | 20 clients; 1 came back |

What it adds:
1. **B2C counseling was 1-2 paid sessions a month until September**, then 4 in October (ledger) and 10 paid in Oct-Nov (tracker). Q4 is a real step up.
2. **Price rose about 70% in October:** Rp299k online / Rp399k offline (+Rp15k admin) became Rp500k / Rp580k (+Rp17k). Volume still went up, so the higher price did not kill demand.
3. **Ads cost far more than counseling earned.** 2026 ad spend was Rp10.45M. On the ledger alone (Jan-Oct, Rp4.97M, TJ keeps about Rp2M) ads look 5x larger; on the combined view below it is about 2.9x.
4. **Repeat business is almost zero:** 1 of 20 clients booked a second session. The 2027 plan's 1.4 sessions per client is not yet visible.
5. **Free sessions are a third of the ledger** (8 of 21): EAP vouchers, Career Reading at Rp0, and unpriced rows. They need their own label (EAP / promo / bundle) so B2C sales are not understated or overstated.
6. **The ledger lags the tracker:** November is empty in the ledger, but the tracker shows paid November sessions. The tracker should be the source of truth from October.

### B2C counseling 2026 (ledger + tracker)

This is **our B2C counseling figure**: individuals paying for themselves. Company-paid sessions are in the B2B section below.

`b2c()` in `analysis/counseling.py` joins both files into one session list and removes company-paid rows (the 3 BI Sibolga vouchers in January). The ledger covers Jan-Oct, the tracker Oct onward.
All 4 October ledger rows are also in the tracker (same first name, same session date), so they are counted once, from the tracker.
Revenue is the service price, admin fee excluded. TJ share is the tracker figure; for ledger rows it is estimated at 40%.

| Month | Rows | Paid | Revenue (Rp k) | TJ share (Rp k) |
|---|---|---|---|---|
| Jan | 1 | 1 | 326 | 130 |
| Feb | 2 | 2 | 928 | 371 |
| Mar | 0 | 0 | 0 | 0 |
| Apr | 2 | 0 | 0 | 0 |
| May | 1 | 1 | 299 | 120 |
| Jun | 2 | 2 | 598 | 239 |
| Jul | 2 | 2 | 698 | 279 |
| Aug | 2 | 0 | 0 | 0 |
| Sep | 2 | 0 | 0 | 0 |
| Oct | 14 | 8 | 5,040 | 2,066 |
| Nov (to 25th) | 5 | 2 | 1,080 | 432 |
| **Total** | **33** | **18** | **8,969** | **3,638** |

What the B2C view says:
1. **Oct-Nov alone made 68% of the year's counseling revenue** (Rp6.12M of Rp8.97M; 10 of 18 paid sessions). Jan-Sep was 8 paid sessions in 9 months.
2. **Ads vs TJ's share:** Rp10.45M of ads against about Rp3.64M kept by TJ, so ads cost about 2.9x what counseling earned TJ, even before asking which clients came from ads.
3. **Repeat:** 2 of 16 paying clients booked a second paid session (1.13 sessions per client).
4. **Source is known only for the tracker half:** 7 of 10 paid were word of mouth, 0 from Instagram. The 8 ledger sessions have no source.
5. **Rows that did not pay:** 6 in the ledger (Rp0 Career Reading, unpriced) and 9 in the tracker (registered, never paid). These are different things: the first is free delivery, the second is drop-off.
6. **Client counts use the first name** to link the two files, so two different people with the same first name would be merged. With 31 names this is a small risk.

### B2B counseling 2026 (company pays, employees or members attend)

Three engagements so far. Session counts are from Galih (Nov 2026) and the January ledger. **Revenue was not recorded anywhere in the repo**, so the money column is a range from the price list, not an actual.

| # | Client | When | What | Sessions | Price basis | Revenue (Rp M) | Status |
|---|---|---|---|---|---|---|---|
| 1 | BI KPw Sibolga | Jan 2026 | EAP counseling vouchers, online, Rp0 to the employee | 3 | EAP package (Jeda Rp12M for 15 sessions + webinar); which package was signed is not on file | Missing | Done, one-off |
| 2 | Telering (LPDP mentoring community), batch 1 | Around Jun 2026 (first semester) | MHCU: 5 clinical tests, psychologist review, personal report, online counseling | 20 | Telering special price: Flash Rp242k (30 min) / Deep Rp380k (60 min), full payment up front | 4.8-7.6 (estimate) | Done |
| 3 | Telering, batch 2 | Nov 2026 | Same MHCU package | 21 | Same | 5.1-8.0 (estimate) | Running |
| | **Total** | | | **44** | | **about 9.9-15.6 for Telering; Sibolga missing** | |

What it says:
1. **B2B delivers more counseling than B2C.** 44 company-paid sessions against 18 paid B2C sessions in 2026. Telering alone (41 participants) is more than double the paid B2C volume.
2. **Telering is a repeat client:** batch 2 came about 5 months after batch 1 without new acquisition cost. That is the "ecosystem" effect in practice: the June partnership posts with Telering on Instagram and LinkedIn were part of the same relationship.
3. **The Telering price is below cost** (Master price list, conflict #11): Flash Rp242k and Deep Rp380k, while one hour of a B2B psychologist alone costs Rp350k (plus review and report time). It is kept as a precedent for Telering only; new communities should get MHCU Ringkas 15 min (TJ-ASM-12).
4. **Sibolga used 3 sessions.** If the signed package was Jeda (15 sessions), most of the quota was not used. That is margin for TJ, but a weak renewal story. Usage rate should be reported to the client.
5. **None of this is in the counseling ledger as revenue.** B2B rows either show Rp0 (Sibolga vouchers) or are missing (Telering), so counseling looks smaller than it is.

Data needed to close the B2B picture:
- Invoice or payment for each engagement (Sibolga package and amount; Telering batch 1 and 2: Flash vs Deep split and the total paid).
- Telering head count: the Q4 KPI Partnership sheet says 25, Galih's count is 20 + 21. Confirm.
- Psychologist cost per Telering session, to check whether the below-cost warning is real.
- Add a "B2B / B2C" and "paid by" column to the tracker so company sessions are logged in the same place.

Data quality to fix:
- Some ledger rows sit on the wrong month sheet or carry the wrong date (July rows on the August sheet, November dates on the September sheet). The analysis uses the sheet tab as the month.
- 3 rows marked "Tuntas" show paid Rp150k below the amount due. The Rp150k screening deposit was probably not entered in the DP column.
- On paid rows: Google review asked only 50% of the time, SOAP notes filled 30%, screening invoice 50%.
- "Mendapat informasi TJ dari mana?" should use the same source list as the leads recap, plus the campaign code, so a paid client can be traced back to a post or ad.
- The tracker xlsx (`Ceklis_SOP_Admin_Konseling_TJ_v2-1.xlsx`) is saved only as its CSV export; the workbook itself was not on disk.

## Organic growth and unfollows

Source: `analysis/organic.py`, sheet `Organic_Growth` in `TJ_Growth_View_2026.xlsx`. The post export has no organic/paid split
per post, so a post with reach of 5,000 or more is treated as boosted (31 of 260 posts).

| Quarter | Organic posts | Organic reach per post | Organic follows per 1k reach | Boosted follows per 1k reach | Organic share of follows |
|---|---|---|---|---|---|
| 2025 Q3 | 22 | 498 | 2.4 | - | 100% |
| 2025 Q4 | 37 | 670 | 1.7 | - | 100% |
| 2026 Q1 | 64 | 1,043 | 4.0 | 2.8 | 37% |
| 2026 Q2 | 31 | 974 | 2.3 | 1.3 | 52% |
| 2026 Q3 | 42 | 1,361 | 4.4 | 4.5 | 35% |
| 2026 Q4 (to 22 Nov) | 33 | 1,215 | **6.1** | 1.7 | **79%** |

Account overview: 2026 views were 610k organic and 576k from ads; 2025 was 149k, all organic. Organic views grew about 4x.

What it says:
1. **Organic is growing on its own.** Organic reach per post more than doubled from 2025 (about 500-670) to 2026 (about 1,000-1,360).
2. **Organic posts now convert viewers to followers better than boosted posts.** In Q4 organic posts won 6.1 follows per 1,000 reach against 1.7 for boosted posts, and 79% of all follows. Boosted posts buy reach, but that reach follows less.
3. **Boosted posts won more follows only in Q1 and Q3**, the quarters with the biggest boosts. Hiring posts were 2026's biggest follow source, and those followers are mostly job seekers, not buyers.

**Followers and unfollows (Instagram data download, 24 Nov 2026).**

> **Correction.** An earlier version of this section said we keep only 1 in 3 new followers (67% unfollow). That was wrong.
> The "Instagram followers" value of 563/567 in the Business Suite Audience export is not the follower count. The real count is 3,843.

| 26 Aug - 23 Nov 2026 | Value |
|---|---|
| Followers on 23 Nov | **3,843** (+26.6% in 90 days) |
| Follows / unfollows | 1,040 / 231 |
| Net growth | +809 (about 270 a month) |
| Unfollows per follow | **22%** |
| New followers in the window still following on 24 Nov | 884 of 1,040 (85%) |
| Unfollows per month as % of the base | about 2.2% |
| Accounts reached that were followers | **1.1%** (98.9% non-followers) |
| Accounts that interacted that were followers | 6.7% |
| Profile visits / external link taps | 7,327 (-18.8%) / 498 |
| Followers by age | 18-24: 21%, **25-34: 44%**, 35-44: 22%, 45+: 11% |
| Followers by gender / city | 68% women / Jakarta 16%, Depok 4%, Bandung 4%, Bekasi 4%, Surabaya 3% |

Current followers by the month they followed (survivors only), with ad spend that month:

| Period | Followers kept per month | Ad spend per month | Ad spend per kept follower |
|---|---|---|---|
| Apr-Jun 2025 | 367 | about Rp0 | - |
| Jul-Dec 2025 | 27 | about Rp0 | - |
| Jan-Mar 2026 | 272 | Rp1.72M | Rp6.3k |
| Apr-Jun 2026 | 89 | Rp0.53M | Rp5.9k |
| Jul-Nov 2026 | 287 | Rp0.74M | **Rp2.6k** |

What it says:
1. **Retention is healthy.** About 1 unfollow for every 4-5 follows, and 85% of recent followers stayed. Churn is not the main problem.
2. **The real gap is that followers barely see our content.** Only 1.1% of the accounts we reached were followers, and only 6.7% of the accounts that interacted. Content travels to new people, but the 3,843 people who chose to follow hear little from us. This is the bigger lever for B2B proof and for counseling.
3. **Since July, followers grow faster with less ad money.** About 287 kept followers a month at Rp0.74M of ads, against 272 a month at Rp1.72M in Q1. Most growth now comes from organic content and profile visits, not from boosts.
4. **About a quarter of follows are not credited to a post.** In 2026, 2,517 of today's followers joined, but posts were credited with about 1,880 follows. The rest came via the profile, search, Threads or shares.
5. **The audience fits the target:** 44% are 25-34 and 21% are 18-24, mostly women, centred on Jakarta and its satellite cities.
6. **Apr-Jun 2025 built 29% of today's base** (1,100 followers) with almost no ads. Worth finding out what drove it.

How to keep tracking: download the Instagram data every 90 days (Settings > Your activity > Download your information),
save it in `raw/_confidential/`, and rerun `analysis/organic.py`. Usernames stay in the confidential folder; only counts go to `raw/`.

## Content: cost per follower, and what wins followers vs chats

Source: `analysis/content.py`, sheet `Content` in `TJ_Growth_View_2026.xlsx`. 260 posts, Jul 2025 to Nov 2026; 180 leads in 2026.

### Cost per follower (2026, ad spend Rp10.45M)

| View | Follows | Rp per follow | What it means |
|---|---|---|---|
| Organic posts | 984 | **Rp0 in ads** | 52% of post follows. Content time is the real cost and is not counted. |
| Boosted posts | 899 | **Rp11,627** (ceiling) | All spend charged to boosted posts; boosted posts also get organic reach, so the true paid cost is lower. |
| All post follows | 1,883 | Rp5,551 | Spend over every follow credited to a post. |
| Kept followers (still following 24 Nov) | 2,517 | **Rp4,153** | The best "cost per follower we still have" number. 634 came via profile, search, Threads or shares. |

By quarter, Rp per boosted-post follow: Q1 Rp10.7k, Q2 Rp24.8k, Q3 Rp7.9k, Q4 Rp21.3k. In Q4, 78% of post follows were
organic. Once reach is held equal, **a boosted post wins 0.36x the follows of an organic post** (95% CI 0.20-0.67).
Paid reach goes to people who are less likely to follow.

**Boost flag.** For single images, the data download gives Instagram organic reach per post
(`raw/IG_post_insights_from_download_2026-11-24.csv`). A post counts as boosted if its total reach is at least 2x that,
or it shows promotion metrics. This caught 3 boosted images the reach rule missed. It also showed that the July hiring
post (18k reach, 173 follows) was **organic**, not boosted. Reels and carousels still use the reach >= 5,000 rule:
the reel download counts Instagram reach only, so a gap there can be Facebook cross-post reach rather than ads.

### Topics (simple clustering of the captions)

Method: a TF-IDF + NMF topic model was run on the captions to find the topics. Its groups were noisy, because the
captions mix Indonesian and English and many are short. Its top words were therefore turned into a keyword tagger that
can be checked and reused. 94% of posts get a topic. Rates use organic posts only.

| Topic | Posts | Follows per 1k organic reach | Follow rate vs base, same reach | Saves + shares per 1k | Chat lift |
|---|---|---|---|---|---|
| Hiring & volunteer | 9 | 8.3 (mostly one post) | 1.2x | 29.4 | 1.0x |
| Parenting & child | 9 | **7.9** | **4.2x** (p 0.001) | 10.5 | 1.1x |
| Work stress & burnout | 21 | **7.0** | **2.7x** (p 0.01) | 15.2 | 1.1x |
| Career & study direction | 54 | 5.1 | 1.0x | 11.4 | 0.8x |
| Self-worth & emotions (base) | 93 | 4.3 | 1.0x | 12.2 | 1.3x |
| Psychologist & service intro | 15 | 3.6 | 1.0x | 3.8 | 0.4x |
| Events & media | 18 | 2.7 | **0.30x** (p 0.006) | 5.4 | 1.9x |
| Love & relationships | 18 | 1.9 | 0.7x | 8.4 | 0.6x |
| B2B & institutions | 4 | 0.4 | 0.15x | 4.6 | - |
| Seasonal, other | 19 | 0.3 | - | 13+ | - |

| Format | Follows per 1k organic reach | Follow rate vs carousel, same reach |
|---|---|---|
| Reel | **6.3** | **3.2x** (p < 0.001) |
| Single image | 5.9 (the hiring post; 0.3 without it) | 0.7x (p 0.32) |
| Carousel | 3.2 | 1.0x |

| Post job | Follows per 1k organic reach | Follow rate vs "reflect / feel" |
|---|---|---|
| Educate (tips, signs, research) | **6.2** | 1.6x (p 0.11) |
| Ask / discuss (comment prompts) | 5.4 | 1.5x (p 0.17) |
| Reflect / feel | 3.9 | 1.0x |
| Sell / book (link in bio, price, DM us) | **1.8** | 0.7x (p 0.17) |

### Chats: which content brings them

Leads have no post ID, so this rests on three weaker signals:
1. **Campaign label (65 of 180 leads).** Ads showing a psychologist's face (profile, introduction, Q&A, burnout)
   brought **46 leads**. The career/study test ad brought 8, events 5, and leads labelled organic 4. Forms filled:
   3 of 46 from the psychologist ads, 4 of 4 from organic.
2. **Timing.** IG leads in the 3 days after a post, against the month's normal rate. No topic, format or job is
   clearly above chance (every p >= 0.11). Directionally, events (1.9x) and self-worth posts (1.3x) sit above
   normal, and organic psychologist-intro posts (0.4x) and career posts (0.8x) sit below.
3. **Stories (data download).** 724 stories in 2026 reached a median of 53 accounts each, so they mostly reach a
   small group of followers. They brought 45 replies (DMs), 30 link taps, 393 profile visits and only 8 follows. Days
   with a story had 1.45x the IG leads of days without (p 0.09, adjusted for month): a weak chat signal.

### What this says

1. **Followers and chats come from different content.** Followers come from organic reels that teach or ask about
   burnout, parenting and career. Chats come from paid ads that show a psychologist's face, events, and probably stories (which reach existing followers). This fits the
   plan: grow followers with organic reels, and keep paid chat ads small and measured on bookings.
2. **Boosting is the expensive way to get followers.** About Rp11.6k per follow on boosted posts, against Rp0 organic,
   and boosted reach converts at about a third of the organic rate. If we boost, boost posts already winning organically,
   with a follow objective.
3. **Selling in the caption costs followers.** Sell/book posts convert at 1.8 per 1k against 5-6 for teach and ask
   posts. Keep the offer in the bio, stories and ads, not in feed captions.
4. **Under-used topics:** burnout (21 posts) and parenting (9 posts) earn the most follows per view but make up
   only 12% of posts. Self-worth (93 posts) is the bulk at an average rate.
5. **Events, B2B proof and greetings win almost no followers.** They have other jobs (trust, partners, chats), so
   count them that way and keep them few in the feed.

Limits: the boost flag is exact only for single images; reels and carousels use the reach proxy. Lead timing is noisy. Topics with fewer than 10 posts (parenting, B2B, hiring)
need more posts before we trust them. Rerun `analysis/content.py` after each Instagram export.

## Improved metric framework

The two questions are right (what does spend buy in counseling, and in followers), but four things blur them today:
(a) one budget serves several goals; (b) "chat" mixes counseling, hiring and other questions; (c) a form is not revenue;
(d) a follower count says little to a B2B partner about getting their money back. The fix is to run **three engines with separate books**.

### Engine 1. Counseling (B2C revenue)

Funnel: ad spend (objective = Messages) → counseling chat → form → **first paid session** → repeat sessions → revenue.

| Metric | Definition | Today |
|---|---|---|
| Cost per counseling chat | Spend on Messages ads / counseling chats from those ads | Rp38k (Aug-Nov, upper bound) |
| Chat → form | Forms / chats | 15% (IG) |
| Form → paid | First paid sessions / forms | **Missing: link the Admin tracker** |
| CAC (cost per paying client) | Spend / new paying clients | Missing |
| Revenue per client | Sessions per client (1.4 planned) × price | About Rp0.7-1.4M (plan) |
| **Return on ad spend** | Revenue from ad-sourced clients / spend; keep ads only at **≥1.7x**, target 3x (model rule) | Missing |

### Engine 2. Audience (the asset for B2B and B2C)

Funnel: ad spend (objective = Profile visits / Follows) and organic content → reach → **net** new followers → engaged followers.

| Metric | Definition | Why it beats raw follower count |
|---|---|---|
| Net follower growth | New follows − unfollows, from the account (Audiens tab), not per post | Post follows overcount |
| Cost per net follower | Spend on follower ads / net followers from them | Today's upper bound: Rp5.6k |
| **Target-fit followers** | Share of followers aged 22-35 in our cities, minus hiring-post follows | A partner pays for the right audience, not any audience |
| Reach rate | Median reach per post / followers | Shows the audience is alive, not bought |
| Engagement rate | (Likes + comments + shares + saves) / **reach** | The KPI sheet divides by reach/followers and shows 0.02%; this definition is standard |

### Engine 3. Hiring and community (not marketing spend)

Hiring and internship posts are our biggest follow-earners, but they attract students and job seekers. Count their spend,
applicants and follows **separately**, as an HR cost, so they do not flatter Engines 1 and 2.

### What to show B2B partners (the "will we get our money back through your channel?" question)

Follower count opens the conversation; **proof of conversion** closes it. Build a one-page channel card, updated monthly:

1. Followers and **target-fit share** (Engine 2).
2. Average reach per post and per month, and engagement rate by reach.
3. **Partner campaign results**: reach, chats and sign-ups delivered for each partner (e.g. Halloween Special with Hotel TMG: 3 leads, 0 forms).
   This is the number a private company actually asks for. Today we have one data point; every partner campaign should produce one.
4. Cost per lead we achieve for our own offers, as a benchmark the partner can compare with their own ads.

### Recording rules that make this possible

| Rule | Why |
|---|---|
| Tag every post before posting: intent = Counseling / Audience / Hiring / B2B proof; funnel stage = TOFU / MOFU / BOFU | Lets us compare like with like |
| Boost only with the Ads Manager objective that matches the intent (Messages for counseling, Profile visits for audience) | Meta then reports cost per result per objective |
| Use one WhatsApp link with a prefilled code per campaign (e.g. "Halo TJ [QA-VANIA]") | Admin can fill the Campaign column without asking |
| Campaign column in the leads recap is mandatory (64% blank today) | Without it, spend cannot be traced to chats |
| Admin tracker records first paid session and amount, linked to the lead row | Turns forms into revenue, so the 1.7x rule can be tested |
| Monthly export: Ads Manager by ad (objective, spend, results), Audiens tab, follower count | The only inputs Engines 1 and 2 still lack |

### Fixes to the current Q4 KPI sheet

| KPI | Issue | Suggested change |
|---|---|---|
| Follower growth: 800 a month | Posts bring about 150-320 a month; the target is 3-5x reality, so it is always "Not Achieved" | Track **net** growth; set the target from the last 3 months +25%; report target-fit share next to it |
| Chat target: 20 leads a week | Counts all chats; Oct-Nov ran 8-12 a week | Split counseling vs other; add chat → form and form → paid |
| Engagement rate 3-5% | Formula divides by reach/followers and shows 0.02% | Interactions / reach, per post, then median per month |

## Recommended metric set (one row per month)

| Funnel stage | Metric | Why |
|---|---|---|
| Reach | Median **organic** reach per post | Strips out boosts and outliers; shows whether the content itself is improving. |
| Resonance | Saves + shares per 1k reach | Saves and shares mean "useful" or "worth passing on", which says more than likes. |
| Conversion | Follows per 1k reach; profile visits; link clicks | The step from content to interest. |
| Business | DMs / WA leads and paid bookings that came from Instagram | The only measure that pays for ads. Join with `CoreItera-Strategy/Dokumen Rekapitulasi LEADS Marketing.xlsx`. |
| Efficiency | Ad spend, cost per follow, cost per lead, return vs the 1.7x rule | Decides whether to keep the Rp3.5M a month moved to ads. |
| Audience fit | Age, gender and city split; share of follows from hiring posts | Tells us whether followers match the 22-35 buyer, or are students and job seekers. |
| Discipline | Posts per week; content mix (Heart / System / Tool / Proof) vs target | Explains swings like Q2. |

## Limits of this first pass

- Themes are keyword guesses. Next step: tag each post by hand (pillar, topic, audience, call to action).
- Post exports cannot separate organic from paid per post. "5k+ reach" is used as a proxy for boosted.
- Post data cannot describe **who** the audience is. We need the Audiens tab (age, gender, city) for that.
- The 2025 chart shows zero views before August 2025, so tracking effectively starts there.

## Data still needed

1. Audiens tab screenshots for 2025 and 2026 (age, gender, top cities).
2. ~~Ad spend by month~~ (received 25 Nov 2026). Still needed: the list of boosted posts with spend and result per post (Iklan tab).
3. Profile visits, link clicks and follower count over time (Hasil tab).
4. The leads recap joined to source = Instagram, with paid bookings.
