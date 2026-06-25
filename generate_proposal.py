#!/usr/bin/env python3
"""
Generate the "mother" website-modernization proposal for the OSH / OVCSA
website revamp (WordPress vs. Static Site Generator business case).

SINGLE SOURCE OF TRUTH
----------------------
All prose lives once in `content()` as a list of content blocks. Two renderers
consume it:

  * render_docx() -> editable Microsoft Word (.docx)   [edit this in Word]
  * render_html() -> styled HTML                        [Chrome prints it to PDF]

So you edit the wording in ONE place and both the Word file and the PDF stay
in sync.

OUTPUTS (in proposal/dist/)
  proposal_master.docx / .html   the MOTHER doc, with {{PLACEHOLDERS}} + an
                                 "how to adapt" guide on page 1.
  proposal_OVCSA.docx / .html    pre-filled head-start copy for OVCSA.
  proposal_OSH.docx  / .html     pre-filled head-start copy for OSH.

Run:   .venv/bin/python proposal/generate_proposal.py     (writes .docx + .html)
PDF:   ./proposal/build_pdf.sh                            (adds .pdf via Chrome)

To change an office-specific fact only, edit the PROFILES dict at the bottom.
"""

import html as _html
import os
import re

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------
MAROON = "7A121C"
INK = "222222"
GREEN = "2E7D32"
REDH = "C62828"
PRO_FILL = "E8F1E4"
CON_FILL = "FBE9E7"
ZEBRA_FILL = "F4F4F4"
HDR_FILL = MAROON

ACCENT_NOTE = "FFF4E5"   # amber callout
ACCENT_REC = "EAF2FB"    # blue callout


def fill(text, vars):
    for k, v in vars.items():
        text = text.replace("{{" + k + "}}", v)
    return text


def _slug(text):
    s = re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")
    return s or "section"


# ---------------------------------------------------------------------------
# CONTENT MODEL
# ---------------------------------------------------------------------------
# Each block is a dict with a "t" (type) key. Supported types:
#   cover, pagebreak, h1, h2, p, bullets, proscons, table, callout
# Strings may contain {{PLACEHOLDERS}}; they are filled at render time.

def content(is_template):
    blocks = []
    A = blocks.append

    # ---- Cover -----------------------------------------------------------
    A({"t": "cover"})
    A({"t": "pagebreak"})
    A({"t": "toc"})
    if is_template:
        A({"t": "callout", "accent": ACCENT_NOTE,
           "title": "HOW TO ADAPT THIS DOCUMENT (delete this box before sharing)",
           "body": "This is the MOTHER document. It contains {{PLACEHOLDERS}} that look office-specific. "
                   "To create the OSH or OVCSA version, either (a) re-run generate_proposal.py, which "
                   "produces pre-filled copies automatically, or (b) edit this file in Word and Find & "
                   "Replace each {{TOKEN}}: {{OFFICE_FULL_NAME}}, {{OFFICE_ABBR}}, {{PARENT_ORG}}, "
                   "{{CURRENT_URL}}, {{CONTENT_SUMMARY}}, {{AUTHOR}}, {{DATE}}. Passages marked [TAILOR] hold "
                   "office-specific facts worth reviewing before presenting. Everything else (the "
                   "WordPress-vs-SSG analysis) is shared between both offices and should stay in sync."})
    A({"t": "pagebreak"})

    # ---- 1. Executive Summary -------------------------------------------
    A({"t": "h1", "x": "1. Executive Summary"})
    A({"t": "p", "x": "The {{OFFICE_ABBR}} website ({{CURRENT_URL}}) currently runs on WordPress. "
                      "{{CONTENT_SUMMARY}} Crucially, the genuinely interactive functions students rely on "
                      "- dormitory and scholarship applications, form submissions, and similar transactions "
                      "- already live on separate, external systems. The website itself is, in practice, an "
                      "information and announcements hub."})
    A({"t": "p", "x": "This document presents two paths for the revamp: (A) modernize within the WordPress "
                      "ecosystem, or (B) rebuild the site with a Static Site Generator (SSG). It weighs both "
                      "on cost, security, performance, maintenance, and - most importantly for {{OFFICE_ABBR}} "
                      "- how easily non-technical staff can keep content up to date."})
    A({"t": "p", "x": "Recommendation in brief:", "bold": True})
    A({"t": "bullets", "items": [
        ("Adopt a Static Site Generator (Hugo) paired with a friendly, browser-based editor (a git-based CMS). ",
         "Because the site is overwhelmingly read-only content, an SSG runs on a lighter in-campus footprint "
         "(no database or application runtime), presents a far smaller security surface, and performs "
         "excellently, while the CMS layer preserves the easy point-and-click editing experience staff expect "
         "from WordPress. Hugo is a single self-contained binary, avoiding the Node/npm dependency chain and "
         "its recent supply-chain incidents."),
        ("Treat WordPress as the fallback, not the default. ",
         "It stays a reasonable choice if the site is expected to grow many dynamic, logged-in, or "
         "transactional features in the near term - which is currently not the case."),
    ]})
    A({"t": "p", "x": "A phased migration, editor training, and a parallel-run period are built into the plan "
                      "to keep risk low.", "italic": True})
    A({"t": "callout", "accent": ACCENT_REC,
       "title": "Alignment with the UP Strategic Plan 2023-2029 (Item 10: Digital Transformation)",
       "body": "Item 10 of the UP Strategic Plan 2023-2029 [1] - UP's Digital Transformation Program - calls for a "
               "shift towards a service-oriented, learner-centric institution that integrates modern "
               "technologies across teaching, research, and administrative operations. Modernizing the "
               "{{OFFICE_ABBR}} website so that student information is faster to reach, easier to keep current, "
               "more secure, and cheaper to run is a direct, concrete contribution to that program at the "
               "student-services level. The static-site approach further reflects the plan's emphasis on the "
               "efficient, sustainable use of institutional resources."})

    # ---- 2. Background ---------------------------------------------------
    A({"t": "h1", "x": "2. Background and Current State"})
    A({"t": "p", "x": "{{OFFICE_FULL_NAME}} ({{OFFICE_ABBR}}) maintains {{CURRENT_URL}} to publish "
                      "announcements, guidelines, and resources for students. The sister sites under "
                      "{{PARENT_ORG}} share the same general pattern: WordPress installations, each with its "
                      "own theme, serving primarily static information."})
    A({"t": "p", "x": "[TAILOR] Observed characteristics of the current site:", "bold": True})
    A({"t": "bullets", "items": [
        "Platform: WordPress with a custom theme.",
        "Content: news/announcement posts, image-based navigation tiles, contact information, and "
        "downloadable memos and PDFs.",
        "Interactivity: low. Applications and form-based transactions run on external portals and social "
        "media (Facebook), not on the website itself.",
        "Audience: prospective and current students, parents, and university units - mostly reading, not "
        "transacting, on the site.",
    ]})
    A({"t": "p", "x": "This profile - lots of content, little on-site transaction - is exactly where a static "
                      "approach tends to shine.", "italic": True})

    # ---- 3. Goals --------------------------------------------------------
    A({"t": "h1", "x": "3. Goals and Requirements for the Revamp"})
    A({"t": "table",
       "headers": ["Requirement", "Why it matters"],
       "widths": [2.2, 4.0],
       "rows": [
           ["Easy content editing", "Non-technical staff update announcements and pages frequently, without developer help."],
           ["Low, predictable running cost", "Hosted on campus infrastructure; the lighter the runtime (no database or licensing), the lower the resource and maintenance burden."],
           ["Strong security posture", "Public university sites are frequent attack targets; breaches carry reputational risk."],
           ["Reliability and speed", "Fast, always-up pages during peak periods (application season, enrolment)."],
           ["Low maintenance overhead", "Limited technical staff time available for routine upkeep."],
           ["Consistent, modern design", "A clean, accessible, mobile-friendly look across both office sites."],
           ["Room to grow", "Ability to add interactive features later without a full rebuild."],
       ]})

    # ---- 4. Option A -----------------------------------------------------
    A({"t": "h1", "x": "4. Option A - Modernize Within WordPress"})
    A({"t": "p", "x": "WordPress powers a large share of the web [2] and is a known quantity for the team. "
                      "Modernizing here means a new theme, updated plugins, and tightened hosting - keeping "
                      "the familiar dynamic, database-backed architecture."})
    A({"t": "proscons",
       "pros": [
           "Mature, point-and-click admin that non-technical staff already know.",
           "Vast ecosystem of themes and plugins for almost any feature.",
           "Large local talent pool; easy to hand off or hire for.",
           "Dynamic features (forms, search, membership, comments) work out of the box.",
           "Content changes are live instantly - no build or deploy step.",
       ],
       "cons": [
           "Largest attack surface of any CMS: core, plugins, and themes are constant vulnerability sources. [3]",
           "Ongoing maintenance: frequent core/plugin/theme updates, or risk compromise.",
           "Needs a running PHP + MySQL server, caching, and backups - real recurring hosting cost.",
           "Performance depends on caching and tuning; slow under traffic spikes if neglected.",
           "Plugin sprawl leads to bloat, conflicts, and unpredictable upgrades.",
           "A compromised or unpatched site is a reputational and data-privacy liability.",
       ]})

    # ---- 5. Option B -----------------------------------------------------
    A({"t": "h1", "x": "5. Option B - Rebuild With a Static Site Generator"})
    A({"t": "p", "x": "A Static Site Generator turns content (written in simple text/Markdown files) into "
                      "plain HTML, CSS, and images at build time. The result is a set of static files served "
                      "by an ordinary web server (on campus, in this case) - there is no live database or "
                      "admin application exposed to attackers."})
    A({"t": "proscons",
       "pros": [
           "Minimal attack surface: no public database or server-side admin to exploit.",
           "Runs on a lightweight in-campus static file server - just files behind a web server, with no database or application runtime to provision.",
           "Extremely fast: pre-built pages, resilient to traffic spikes and cheap to serve.",
           "Content is versioned in git - full history, easy rollback, no surprise data loss.",
           "Almost no routine patching; nothing server-side to keep updated.",
           "Reproducible builds and simple, reliable backups (the whole site is in a repository).",
       ],
       "cons": [
           "No built-in dynamic features; forms, search, and comments need add-on services.",
           "A build/deploy step sits between editing and publishing (seconds to a couple of minutes).",
           "Raw editing is Markdown + git - not friendly to non-technical staff on its own.",
           "Heavily personalized or logged-in experiences are a poor fit for a purely static site.",
           "Initial rebuild is a project, not a plugin install - upfront developer effort required.",
       ]})

    # ---- 6. The crux -----------------------------------------------------
    A({"t": "h1", "x": "6. Addressing the Key Concern: Content Editing for Non-Technical Staff"})
    A({"t": "p", "x": "The single biggest reason offices stay on WordPress is its editor: staff can log in "
                      "and change content without touching code. A modern SSG keeps that experience by adding "
                      "a git-based CMS - a browser-based editing dashboard that sits on top of the static site."})
    A({"t": "p", "x": "How it works for an editor:", "bold": True})
    A({"t": "bullets", "items": [
        "Staff open a web address (e.g. /admin) and log in - no software to install.",
        "They edit pages and posts in a familiar rich-text form, upload images, and click Publish.",
        "Behind the scenes the change is saved to the content repository and the site automatically rebuilds "
        "and deploys, usually within a minute or two.",
        "Every edit is recorded with who changed what and when, and any change can be undone.",
    ]})
    A({"t": "callout", "accent": ACCENT_REC,
       "title": "Recommended editing layer: a git-based CMS (e.g. Sveltia CMS / Decap CMS)",
       "body": "These are free, open-source editing dashboards designed for exactly this purpose. They give "
               "staff a WordPress-like experience while keeping all the security and performance benefits of a "
               "static site. The dashboard is a single pre-built static asset, so it can be self-hosted "
               "in-campus or in-office and adds no Node/npm build step to your pipeline; on publish it commits "
               "the change and triggers a build that deploys to the in-campus web server. A hosted alternative "
               "(e.g. TinaCMS, or a headless CMS such as Storyblok) is available if a fully managed editor is "
               "preferred."})

    # ---- 7. Side-by-side -------------------------------------------------
    A({"t": "h1", "x": "7. Side-by-Side Comparison"})
    A({"t": "table",
       "headers": ["Criterion", "WordPress", "Static Site Generator + git CMS"],
       "widths": [1.7, 2.3, 2.4],
       "rows": [
           ["Hosting footprint", "In-campus server running PHP + MySQL, caching, backups", "In-campus static file server only - no DB or runtime"],
           ["Security exposure", "High - core, plugins, themes, DB, login", "Very low - static files, no public DB/admin"],
           ["Performance", "Good with caching/tuning", "Excellent by default (pre-built static files)"],
           ["Maintenance", "Frequent updates and patching", "Minimal; occasional dependency updates"],
           ["Content editing", "Built-in admin (easy)", "Browser CMS dashboard (easy, after setup)"],
           ["Publishing speed", "Instant", "After build/deploy (~seconds to minutes)"],
           ["Dynamic features", "Native via plugins", "Via add-on services (forms, search)"],
           ["Backup / history", "DB backups (manual/plugin)", "Full git history by default"],
           ["Traffic-spike resilience", "Needs scaling/caching", "Excellent (lightweight static files)"],
           ["Upfront effort", "Lower (theme + plugins)", "Higher (initial rebuild)"],
       ]})

    # ---- 8. Recommendation ----------------------------------------------
    A({"t": "h1", "x": "8. Recommendation"})
    A({"t": "p", "x": "For {{OFFICE_ABBR}}, adopt a Static Site Generator with a git-based CMS editing layer.",
       "bold": True})
    A({"t": "p", "x": "The recommended stack, with the reasoning behind each choice:"})
    A({"t": "table",
       "headers": ["Layer", "Recommended choice", "Why"],
       "widths": [1.5, 2.2, 2.7],
       "rows": [
           ["Site generator", "Hugo", "Single self-contained Go binary - no Node/npm dependency tree or its supply-chain exposure; very widely adopted, fast, and mature, with a large theme library."],
           ["Editing (CMS)", "Decap / Sveltia CMS", "Free, browser-based, WordPress-like editing; a pre-built static asset (no npm build step) that can be self-hosted in-campus or in-office; content stays in git."],
           ["Hosting", "In-campus static web server (nginx/Apache)", "Serves pre-built files from existing campus infrastructure; minimal resources, HTTPS via the campus certificate."],
           ["Forms", "In-campus form endpoint (or lightweight service)", "Handles contact/feedback submissions without changing the static front-end."],
           ["Search", "Pagefind", "Fast in-browser static-site search, produced by a standalone binary (not part of an npm build chain)."],
       ]})
    A({"t": "p", "x": "Why this fits: the site is content-heavy but transaction-light, edited often by "
                      "non-technical staff, hosted on campus infrastructure with limited maintenance time, and "
                      "must stay fast and available during peak periods. An SSG + CMS hits every one of those "
                      "points. Hugo specifically reinforces the security goals of this whole proposal: a single "
                      "binary means no sprawling dependency tree to vet or patch, and none of the Node/npm "
                      "supply-chain surface that has seen frequent recent compromises [4]."})
    A({"t": "callout", "accent": ACCENT_REC,
       "title": "Aligning with UP Diliman practice (stakeholder input requested)",
       "body": "This recommendation is made on technical merit - security, performance, and low maintenance. "
               "Before finalizing the stack, we would like to confirm with stakeholders what the UP Diliman "
               "Department of Computer Science currently teaches and uses, and will adjust the recommendation "
               "where a strong alignment benefit exists (e.g. easier long-term maintenance, student or intern "
               "involvement, and handoff). That said, UP Diliman CS students and graduates are well equipped "
               "to adapt to a range of technologies, so the choice of Hugo (or a comparable generator) is not "
               "expected to be a barrier."})
    A({"t": "callout", "accent": ACCENT_NOTE,
       "title": "When WordPress would still be the better call",
       "body": "If, in the near term, the site must host logged-in student dashboards, complex on-site "
               "applications, e-commerce, or frequently changing dynamic data directly (not via external "
               "portals), WordPress's dynamic nature becomes an advantage and this recommendation should be "
               "revisited."})

    # ---- 9. Rich features & scope ---------------------------------------
    A({"t": "h1", "x": "9. Rich and Interactive Features, and Project Scope"})
    A({"t": "p", "x": "A natural question is whether a static site can deliver the visual, interactive "
                      "features stakeholders expect - the kind seen on sister UP student-affairs sites such as "
                      "uplbosa.org. It helps to separate two kinds of feature."})
    A({"t": "table",
       "headers": ["Feature type", "Examples", "On a Hugo static site"],
       "widths": [1.6, 2.4, 2.2],
       "rows": [
           ["Bucket A - presentational (runs in the visitor's browser)",
            "Hero banners and sliders, news carousels, image-navigation tiles, icon grids (e.g. SDG goals), "
            "galleries, embedded video and maps, countdowns, animations, and charts/graphs of fixed or "
            "periodically-updated data.",
            "Fully supported. These are standard HTML/CSS/JavaScript and work as on any site; they can be "
            "packaged as reusable components so staff insert them through the CMS. A single self-hosted "
            "library covers graphs or sliders without reintroducing the Node/npm build chain."],
           ["Bucket B - live, logged-in, server-backed",
            "Account login, role-based student/staff dashboards, registration that writes to a database, and "
            "other per-user dynamic functions (as in the OSAM account system on uplbosa.org).",
            "Not provided by a static site on its own. These remain separate applications or external "
            "services - the same pattern OVCSA and OSH already follow, where dorm and scholarship "
            "applications run on dedicated portals."],
       ]})
    A({"t": "callout", "accent": ACCENT_REC,
       "title": "Scope of this proposal",
       "body": "This proposal covers Bucket A: rebuilding the {{OFFICE_ABBR}} site as a fast, secure, "
               "easily-edited information site with rich presentational features. Bucket B integrations "
               "(accounts, dashboards, in-site transactions) are out of scope for this phase but will be "
               "considered in future phases. The recommended architecture is deliberately chosen so such "
               "integrations can be added later - alongside the static site or via external services - "
               "without a rebuild."})

    # ---- 10. Next steps -------------------------------------------------
    A({"t": "h1", "x": "10. Next Steps"})
    A({"t": "bullets", "items": [
        "Decision: confirm direction (SSG + CMS vs. WordPress) with stakeholders.",
        "Confirm with stakeholders the technologies currently taught and used by the UP Diliman CS "
        "department, and adjust the recommended stack if a strong alignment benefit exists.",
        "Capture any Bucket B (logged-in / dynamic) features stakeholders foresee, to plan future-phase "
        "integrations.",
        "Approve a small Phase 0 content audit and a design mock-up for sign-off.",
        "Stand up a proof-of-concept: one office site on Hugo + Decap/Sveltia CMS served from an in-campus "
        "static server.",
        "Run a short editor trial with real staff before committing to full migration.",
    ]})

    # ---- Appendix A ------------------------------------------------------
    A({"t": "h1", "x": "Appendix A - Static Site Generator Options Compared"})
    A({"t": "table",
       "headers": ["Generator", "Strengths", "Considerations"],
       "widths": [1.7, 2.5, 2.0],
       "rows": [
           ["Hugo (recommended)", "Single self-contained Go binary - no Node/npm supply chain; extremely fast builds; very widely adopted; huge theme library.", "Go templating has a learning curve; rich client-side interactivity needs extra tooling."],
           ["Zola", "Single Rust binary - also no Node/npm; fast; clean built-in features (search, templating).", "Smaller community and theme ecosystem than Hugo."],
           ["Jekyll", "Long-established, large community, GitHub Pages native.", "Ruby/gem toolchain (its own supply-chain surface); slower builds; aging."],
           ["Eleventy (11ty)", "Lightweight, flexible, minimal config.", "Node/npm-based - the ecosystem you asked to avoid."],
           ["Astro", "Modern, component-based; strong for adding interactivity later.", "Node/npm-based - introduces the supply-chain surface to avoid."],
       ]})

    # ---- Appendix B ------------------------------------------------------
    A({"t": "h1", "x": "Appendix B - Phased Migration Plan"})
    A({"t": "table",
       "headers": ["Phase", "Activities", "Outcome"],
       "widths": [1.5, 3.2, 1.7],
       "rows": [
           ["0. Audit", "Inventory existing pages, posts, media, and external links; agree what carries over.", "Clear scope and content list."],
           ["1. Design & setup", "Build the design system and Astro components; choose host and CMS.", "Approved look-and-feel; working skeleton."],
           ["2. Content migration", "Export WordPress content, convert to Markdown, wire up the CMS.", "Content in the new system."],
           ["3. Training & parallel run", "Train staff on the CMS; run new site alongside the old one.", "Confident editors; validated site."],
           ["4. Cutover", "Point the domain to the new site; set up redirects; decommission WordPress.", "Go-live with SEO preserved."],
           ["5. Iterate", "Add search, forms, and any new sections as needed.", "Continuous improvement."],
       ]})

    # ---- Appendix C ------------------------------------------------------
    A({"t": "h1", "x": "Appendix C - Risks and Mitigations"})
    A({"t": "table",
       "headers": ["Risk", "Mitigation"],
       "widths": [2.6, 3.6],
       "rows": [
           ["Editors find the new CMS unfamiliar", "Hands-on training, a short written guide, and a parallel-run period."],
           ["A needed dynamic feature is missing", "Map required features in Phase 0; use proven add-on services or reconsider WordPress for that feature."],
           ["SEO / broken links after cutover", "Preserve URL structure where possible and configure redirects before go-live."],
           ["Reliance on a single host or service", "Content lives in git and is portable; hosts and CMS can be swapped with limited effort."],
           ["Build/deploy seems opaque to staff", "Show the simple Edit -> Publish flow; publishing is automatic and visible in the dashboard."],
       ]})

    # ---- Appendix D ------------------------------------------------------
    A({"t": "h1", "x": "Appendix D - Indicative Cost Comparison"})
    A({"t": "p", "x": "Both sites are hosted on campus infrastructure, so this compares infrastructure "
                      "footprint and effort rather than external hosting fees. Figures exclude one-time build "
                      "effort, which exists for either option. [TAILOR] Replace with actual campus hosting "
                      "arrangements before presenting.", "italic": True})
    A({"t": "table",
       "headers": ["Item", "WordPress", "SSG + git CMS"],
       "widths": [1.9, 2.2, 2.2],
       "rows": [
           ["Hosting infrastructure", "In-campus server with PHP + MySQL, caching, backups", "In-campus static file server only (lighter footprint)"],
           ["CMS / editor licensing", "Free (self-hosted WordPress)", "Free (Decap/Sveltia), self-hosted in-campus or in-office"],
           ["Storage", "Content + media + database", "Content + media + generated files (broadly similar either way)"],
           ["Routine maintenance", "Ongoing staff hours for core/plugin updates", "Minimal; occasional dependency updates"],
           ["Add-on services (forms/search)", "Via plugins", "Lightweight in-campus endpoints or self-hosted tools"],
           ["Initial build", "Theme + plugin configuration", "Custom rebuild (one-time)"],
       ]})

    # ---- Appendix E - Glossary ------------------------------------------
    A({"t": "h1", "x": "Appendix E - Glossary"})
    A({"t": "table",
       "headers": ["Term", "Plain-language meaning"],
       "widths": [2.2, 4.0],
       "rows": [
           ["Static Site Generator (SSG)", "A tool that builds a website into plain files ahead of time, instead of assembling each page on every visit."],
           ["CDN", "A global network of servers that delivers your pages quickly from a location near each visitor."],
           ["git / repository", "A system that stores files and tracks every change, so nothing is lost and edits can be undone."],
           ["Headless / git-based CMS", "A browser editing dashboard that saves content for a static site - the easy editing of WordPress without its server."],
           ["Markdown", "A simple way to write formatted text; editors normally never see it when using the CMS."],
           ["Build / deploy", "The automatic step that turns edited content into the live website."],
       ]})

    # ---- Appendix F - References ----------------------------------------
    A({"t": "h1", "x": "Appendix F - References and Further Reading"})
    A({"t": "p", "x": "Institutional and project sources cited above [1]-[4], followed by the official "
                      "homepages of the tools and sites referenced. Web sources accessed June 2026.",
       "italic": True})
    A({"t": "table",
       "headers": ["#", "Source"],
       "widths": [0.5, 5.9],
       "rows": [
           ["[1]", "University of the Philippines. UP Strategic Plan 2023-2029, Item 10: Digital "
                   "Transformation. https://up.edu.ph/up-strategic-plan-2023-2029/"],
           ["[2]", "W3Techs - World Wide Web Technology Surveys. Usage statistics of content management "
                   "systems (WordPress market share). https://w3techs.com/"],
           ["[3]", "Patchstack. State of WordPress Security (annual report). https://patchstack.com/   |   "
                   "Sucuri. Hacked Website and Website Threat Research reports. https://sucuri.net/"],
           ["[4]", "Sonatype. State of the Software Supply Chain (open-source / npm supply-chain attacks). "
                   "https://www.sonatype.com/   |   Open Source Security Foundation (OpenSSF). https://openssf.org/"],
           ["[5]", "Hugo - static site generator. https://gohugo.io/"],
           ["[6]", "Zola - static site generator. https://www.getzola.org/"],
           ["[7]", "Astro - web framework. https://astro.build/"],
           ["[8]", "Eleventy (11ty) - static site generator. https://www.11ty.dev/"],
           ["[9]", "Jekyll - static site generator. https://jekyllrb.com/"],
           ["[10]", "Decap CMS (formerly Netlify CMS) - git-based CMS. https://decapcms.org/"],
           ["[11]", "Sveltia CMS - git-based CMS. https://github.com/sveltia/sveltia-cms"],
           ["[12]", "TinaCMS - editing layer for static sites. https://tina.io/"],
           ["[13]", "Pagefind - static-site search library. https://pagefind.app/"],
           ["[14]", "Jamstack - architecture overview (static front-ends with decoupled services). "
                    "https://jamstack.org/"],
           ["[15]", "OVCSA, UP Diliman - current site. https://ovcsa.upd.edu.ph/"],
           ["[16]", "Office of Student Housing, UP Diliman - current site. https://studenthousing.upd.edu.ph/"],
           ["[17]", "UPLB Office of Student Affairs (OSAM) - reference site. https://uplbosa.org/"],
       ]})

    return blocks


# ---------------------------------------------------------------------------
# DOCX renderer
# ---------------------------------------------------------------------------
def _hx(h):
    return RGBColor.from_string(h)


def _shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _cell(cell, text, bold=False, color=None, size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = _hx(color)


def _widths(table, widths):
    table.autofit = False
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)


def render_docx(blocks, vars, path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = _hx(INK)

    headings = [fill(b["x"], vars) for b in blocks if b["t"] == "h1"]

    for b in blocks:
        t = b["t"]

        if t == "cover":
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(40)
            k = doc.add_paragraph(); k.alignment = WD_ALIGN_PARAGRAPH.CENTER
            klines = fill("{{KICKER}}", vars).split("\n")
            for i, line in enumerate(klines):
                kr = k.add_run(line)
                kr.bold = True; kr.font.size = Pt(11); kr.font.color.rgb = _hx(MAROON)
                if i < len(klines) - 1:
                    kr.add_break()
            ti = doc.add_paragraph(); ti.alignment = WD_ALIGN_PARAGRAPH.CENTER
            tr = ti.add_run(fill("Website Modernization Proposal\n{{OFFICE_FULL_NAME}} ({{OFFICE_ABBR}})", vars))
            tr.bold = True; tr.font.size = Pt(24); tr.font.color.rgb = _hx(INK)
            su = doc.add_paragraph(); su.alignment = WD_ALIGN_PARAGRAPH.CENTER
            sr = su.add_run("Evaluating Content Management Approaches:\n"
                            "Staying on WordPress vs. Adopting a Static Site Generator")
            sr.italic = True; sr.font.size = Pt(13); sr.font.color.rgb = _hx(MAROON)
            doc.add_paragraph().paragraph_format.space_before = Pt(24)
            mt = doc.add_paragraph(); mt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for label, key in [("Prepared by: ", "AUTHOR"), ("Date: ", "DATE"), ("Current site: ", "CURRENT_URL")]:
                lr = mt.add_run(label); lr.bold = True; lr.font.size = Pt(10.5)
                vr = mt.add_run(fill("{{" + key + "}}", vars) + "      "); vr.font.size = Pt(10.5)

        elif t == "pagebreak":
            doc.add_page_break()

        elif t == "toc":
            tt = doc.add_paragraph()
            tr = tt.add_run("Table of Contents")
            tr.bold = True
            tr.font.size = Pt(16)
            tr.font.color.rgb = _hx(MAROON)
            tt.paragraph_format.space_after = Pt(8)
            for htext in headings:
                pe = doc.add_paragraph()
                pe.paragraph_format.space_after = Pt(2)
                if not htext[:1].isdigit():
                    pe.paragraph_format.left_indent = Inches(0.25)
                re_ = pe.add_run(htext)
                re_.font.size = Pt(10.5)
                re_.font.color.rgb = _hx(INK)
                re_.bold = htext[:1].isdigit()

        elif t == "h1":
            h = doc.add_heading(fill(b["x"], vars), level=1)
            for r in h.runs:
                r.font.color.rgb = _hx(MAROON)

        elif t == "p":
            p = doc.add_paragraph()
            r = p.add_run(fill(b["x"], vars))
            r.bold = b.get("bold", False)
            r.italic = b.get("italic", False)
            r.font.size = Pt(10.5 if b.get("italic") else 11)
            r.font.color.rgb = _hx(INK)
            p.paragraph_format.space_after = Pt(6)

        elif t == "bullets":
            for it in b["items"]:
                p = doc.add_paragraph(style="List Bullet")
                if isinstance(it, tuple):
                    lead, rest = it
                    r = p.add_run(fill(lead, vars)); r.bold = True; r.font.size = Pt(10.5)
                    r2 = p.add_run(fill(rest, vars)); r2.font.size = Pt(10.5)
                else:
                    r = p.add_run(fill(it, vars)); r.font.size = Pt(10.5)

        elif t == "proscons":
            table = doc.add_table(rows=1, cols=2)
            table.style = "Table Grid"; table.alignment = WD_TABLE_ALIGNMENT.CENTER
            hdr = table.rows[0].cells
            _cell(hdr[0], "Advantages", bold=True, color="FFFFFF", size=11)
            _cell(hdr[1], "Trade-offs / Risks", bold=True, color="FFFFFF", size=11)
            _shade(hdr[0], GREEN); _shade(hdr[1], REDH)
            pros, cons = b["pros"], b["cons"]
            for i in range(max(len(pros), len(cons))):
                row = table.add_row().cells
                if i < len(pros):
                    _cell(row[0], "+  " + fill(pros[i], vars), size=10); _shade(row[0], PRO_FILL)
                if i < len(cons):
                    _cell(row[1], "-  " + fill(cons[i], vars), size=10); _shade(row[1], CON_FILL)
            _widths(table, [3.1, 3.1])
            doc.add_paragraph()

        elif t == "table":
            headers, rows = b["headers"], b["rows"]
            table = doc.add_table(rows=1, cols=len(headers))
            table.style = "Table Grid"; table.alignment = WD_TABLE_ALIGNMENT.CENTER
            hc = table.rows[0].cells
            for i, h in enumerate(headers):
                _cell(hc[i], fill(h, vars), bold=True, color="FFFFFF", size=10); _shade(hc[i], HDR_FILL)
            for ri, r in enumerate(rows):
                cells = table.add_row().cells
                for ci, val in enumerate(r):
                    _cell(cells[ci], fill(val, vars), bold=(ci == 0), size=9.5)
                    if ri % 2 == 1:
                        _shade(cells[ci], ZEBRA_FILL)
            if b.get("widths"):
                _widths(table, b["widths"])
            doc.add_paragraph()

        elif t == "callout":
            table = doc.add_table(rows=1, cols=1); table.style = "Table Grid"
            cell = table.rows[0].cells[0]; _shade(cell, b["accent"]); cell.text = ""
            p = cell.paragraphs[0]
            r = p.add_run(fill(b["title"], vars)); r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = _hx(MAROON)
            p2 = cell.add_paragraph()
            r2 = p2.add_run(fill(b["body"], vars)); r2.font.size = Pt(10); r2.font.color.rgb = _hx(INK)
            doc.add_paragraph()

    # footer
    fp = doc.sections[0].footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run(fill("{{OFFICE_ABBR}} Website Modernization Proposal  -  {{DATE}}  -  Confidential draft", vars))
    fr.font.size = Pt(8); fr.font.color.rgb = _hx("888888")

    doc.save(path)


# ---------------------------------------------------------------------------
# HTML renderer (Chrome prints this to PDF)
# ---------------------------------------------------------------------------
def _esc(s):
    return _html.escape(s)


CSS = """
@page { size: A4; margin: 18mm 16mm; }
* { box-sizing: border-box; }
body { font-family: 'Calibri','Segoe UI',Arial,sans-serif; color:#%(INK)s; font-size:11pt; line-height:1.45; margin:0; }
h1 { color:#%(MAROON)s; font-size:16pt; margin:18pt 0 6pt; padding-bottom:3pt; border-bottom:2px solid #%(MAROON)s; }
p { margin:0 0 6pt; }
.bold { font-weight:700; } .italic { font-style:italic; color:#444; font-size:10.5pt; }
ul { margin:2pt 0 8pt 0; padding-left:20pt; }
li { margin:2pt 0; font-size:10.5pt; }
li .lead { font-weight:700; }
table { width:100%%; border-collapse:collapse; margin:4pt 0 12pt; font-size:9.5pt; table-layout:fixed; }
td,th { border:1px solid #c9c9c9; padding:5pt 7pt; vertical-align:top; word-wrap:break-word; }
th { color:#fff; background:#%(MAROON)s; text-align:left; font-size:10pt; }
tr.zebra td { background:#%(ZEBRA)s; }
td.firstcol { font-weight:700; }
table.pc th.pro { background:#%(GREEN)s; } table.pc th.con { background:#%(REDH)s; }
table.pc td.pro { background:#%(PROF)s; } table.pc td.con { background:#%(CONF)s; }
.callout { border:1px solid #d8c9a8; border-radius:5px; padding:9pt 11pt; margin:6pt 0 12pt; page-break-inside:avoid; }
.callout .ctitle { font-weight:700; color:#%(MAROON)s; margin-bottom:3pt; }
.callout .cbody { font-size:10pt; }
h1, table, .callout, li, .proscons { page-break-inside:avoid; }
/* cover */
.cover { height:247mm; display:flex; flex-direction:column; align-items:center; justify-content:center; text-align:center; page-break-after:always; }
.cover .kicker { color:#%(MAROON)s; font-weight:700; letter-spacing:.06em; font-size:11pt; }
.cover .title { font-size:26pt; font-weight:700; margin:14pt 0 6pt; line-height:1.2; }
.cover .subtitle { font-size:13pt; font-style:italic; color:#%(MAROON)s; margin-bottom:26pt; }
.cover .meta { font-size:10.5pt; } .cover .meta b { margin-left:10pt; }
.footer-note { position:fixed; bottom:6mm; left:0; right:0; text-align:center; font-size:8pt; color:#888; }
.toc { page-break-after:always; }
.toc-title { color:#%(MAROON)s; font-size:16pt; font-weight:700; margin:0 0 8pt; }
.toc a { display:block; text-decoration:none; color:#%(INK)s; font-size:10.5pt; padding:3pt 0; border-bottom:1px dotted #ddd; }
.toc a.toc-main { font-weight:700; }
.toc a.toc-app { padding-left:12pt; color:#444; font-weight:400; }
""" % {"INK": INK, "MAROON": MAROON, "ZEBRA": ZEBRA_FILL, "GREEN": GREEN,
       "REDH": REDH, "PROF": PRO_FILL, "CONF": CON_FILL}


def render_html(blocks, vars, path):
    out = ['<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">',
           "<title>", _esc(fill("{{OFFICE_ABBR}} Website Modernization Proposal", vars)), "</title>",
           "<style>", CSS, "</style></head><body>"]

    foot = _esc(fill("{{OFFICE_ABBR}} Website Modernization Proposal — {{DATE}} — Confidential draft", vars))
    out.append('<div class="footer-note">%s</div>' % foot)

    heads = [(fill(b["x"], vars), _slug(fill(b["x"], vars))) for b in blocks if b["t"] == "h1"]

    for b in blocks:
        t = b["t"]
        if t == "cover":
            out.append('<div class="cover">')
            kick = "<br>".join(_esc(l) for l in fill("{{KICKER}}", vars).split("\n"))
            out.append('<div class="kicker">%s</div>' % kick)
            out.append('<div class="title">%s</div>' %
                       _esc(fill("Website Modernization Proposal — {{OFFICE_FULL_NAME}} ({{OFFICE_ABBR}})", vars)))
            out.append('<div class="subtitle">Evaluating Content Management Approaches:<br>'
                       'Staying on WordPress vs. Adopting a Static Site Generator</div>')
            meta = "".join('<b>%s</b> %s' % (_esc(lbl), _esc(fill("{{%s}}" % key, vars)))
                           for lbl, key in [("Prepared by:", "AUTHOR"), ("Date:", "DATE"), ("Current site:", "CURRENT_URL")])
            out.append('<div class="meta">%s</div>' % meta)
            out.append('</div>')

        elif t == "pagebreak":
            pass  # cover already forces a break; section flows naturally

        elif t == "toc":
            out.append('<div class="toc"><div class="toc-title">Table of Contents</div>')
            for ht, sl in heads:
                cls = "toc-main" if ht[:1].isdigit() else "toc-app"
                out.append('<a class="%s" href="#%s">%s</a>' % (cls, sl, _esc(ht)))
            out.append("</div>")

        elif t == "h1":
            ht = fill(b["x"], vars)
            out.append('<h1 id="%s">%s</h1>' % (_slug(ht), _esc(ht)))

        elif t == "p":
            cls = "bold" if b.get("bold") else ("italic" if b.get("italic") else "")
            out.append('<p class="%s">%s</p>' % (cls, _esc(fill(b["x"], vars))))

        elif t == "bullets":
            out.append("<ul>")
            for it in b["items"]:
                if isinstance(it, tuple):
                    out.append('<li><span class="lead">%s</span>%s</li>' %
                               (_esc(fill(it[0], vars)), _esc(fill(it[1], vars))))
                else:
                    out.append("<li>%s</li>" % _esc(fill(it, vars)))
            out.append("</ul>")

        elif t == "proscons":
            out.append('<table class="pc"><tr><th class="pro">Advantages</th>'
                       '<th class="con">Trade-offs / Risks</th></tr>')
            pros, cons = b["pros"], b["cons"]
            for i in range(max(len(pros), len(cons))):
                pcell = '<td class="pro">+ %s</td>' % _esc(fill(pros[i], vars)) if i < len(pros) else "<td></td>"
                ccell = '<td class="con">− %s</td>' % _esc(fill(cons[i], vars)) if i < len(cons) else "<td></td>"
                out.append("<tr>%s%s</tr>" % (pcell, ccell))
            out.append("</table>")

        elif t == "table":
            headers, rows, widths = b["headers"], b["rows"], b.get("widths")
            colgroup = ""
            if widths:
                tot = sum(widths)
                colgroup = "<colgroup>%s</colgroup>" % "".join(
                    '<col style="width:%.1f%%">' % (w / tot * 100) for w in widths)
            out.append("<table>%s<tr>%s</tr>" %
                       (colgroup, "".join("<th>%s</th>" % _esc(fill(h, vars)) for h in headers)))
            for ri, r in enumerate(rows):
                zebra = ' class="zebra"' if ri % 2 == 1 else ""
                tds = "".join('<td class="firstcol">%s</td>' % _esc(fill(v, vars)) if ci == 0
                              else "<td>%s</td>" % _esc(fill(v, vars)) for ci, v in enumerate(r))
                out.append("<tr%s>%s</tr>" % (zebra, tds))
            out.append("</table>")

        elif t == "callout":
            out.append('<div class="callout" style="background:#%s">'
                       '<div class="ctitle">%s</div><div class="cbody">%s</div></div>' %
                       (b["accent"], _esc(fill(b["title"], vars)), _esc(fill(b["body"], vars))))

    out.append("</body></html>")
    with open(path, "w", encoding="utf-8") as f:
        f.write("".join(out))


# ---------------------------------------------------------------------------
# Profiles
# ---------------------------------------------------------------------------
TEMPLATE_VARS = {
    "OFFICE_FULL_NAME": "{{OFFICE_FULL_NAME}}",
    "OFFICE_ABBR": "{{OFFICE_ABBR}}",
    "PARENT_ORG": "{{PARENT_ORG}}",
    "KICKER": "UNIVERSITY OF THE PHILIPPINES DILIMAN\n{{OFFICE_FULL_NAME}}",
    "CURRENT_URL": "{{CURRENT_URL}}",
    "CONTENT_SUMMARY": "{{CONTENT_SUMMARY}}",
    "AUTHOR": "{{AUTHOR}}",
    "DATE": "{{DATE}}",
}

PROFILES = {
    "OVCSA": {
        "OFFICE_FULL_NAME": "Office of the Vice Chancellor for Student Affairs",
        "OFFICE_ABBR": "OVCSA",
        "PARENT_ORG": "University of the Philippines Diliman",
        "KICKER": "UNIVERSITY OF THE PHILIPPINES DILIMAN\nOffice of the Vice Chancellor for Student Affairs",
        "CURRENT_URL": "https://ovcsa.upd.edu.ph/",
        "CONTENT_SUMMARY": "It serves as the central hub for student affairs - publishing news, "
                           "announcements, memos, and links to the various student-service units and their "
                           "application portals.",
        "AUTHOR": "Ramon Iñigo M. ESPINOSA",
        "DATE": "June 2026",
    },
    "OSH": {
        "OFFICE_FULL_NAME": "Office of Student Housing",
        "OFFICE_ABBR": "OSH",
        "PARENT_ORG": "University of the Philippines Diliman - OVCSA",
        "KICKER": "UNIVERSITY OF THE PHILIPPINES DILIMAN\nOFFICE OF STUDENT HOUSING",
        "CURRENT_URL": "https://studenthousing.upd.edu.ph/",
        "CONTENT_SUMMARY": "It publishes dormitory information (freshie and upperclass dorms), online "
                           "application guidelines, announcements, and contact details, while the application "
                           "process itself runs on a separate portal.",
        "AUTHOR": "Ramon Iñigo M. ESPINOSA",
        "DATE": "June 2026",
    },
}


def main():
    out_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dist")
    os.makedirs(out_dir, exist_ok=True)

    jobs = [("master", TEMPLATE_VARS, True)]
    jobs += [(name, vars, False) for name, vars in PROFILES.items()]

    for name, vars, is_template in jobs:
        blocks = content(is_template)
        docx_path = os.path.join(out_dir, f"proposal_{name}.docx")
        html_path = os.path.join(out_dir, f"proposal_{name}.html")
        render_docx(blocks, vars, docx_path)
        render_html(blocks, vars, html_path)
        print(f"wrote proposal_{name}.docx + .html")


if __name__ == "__main__":
    main()
