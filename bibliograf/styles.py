"""Shared presentation source: the design system, the brand marks, the CSS.

One source of colour, typography and branding for BOTH front ends. `server.py`
(the local page) imports MARK/MARK_COLOR/STYLE and inlines STYLE into its
`<style>` block exactly as before — the `test_render_golden` suite freezes that
output byte for byte, so this move changes not a single rendered byte. The www
build (`packaging/build_www.py`) imports the SAME constants: it writes STYLE (plus
the transport-only WEB_STYLE below) to `build/www/css/style.css` and MARK_COLOR
to `build/www/mark.svg`, so the landing links one stylesheet and shows the same
logo. Change a colour here and it lands in the portable page and the browser
build at once — that is the whole point (no second visual version to keep in
sync).

STYLE is the design system and the LOCAL page's components (steps, dialogs, the
notes card). WEB_STYLE holds ONLY the browser transport's own components (the
upload dropzone, the boot loader, the flow tabs, the download row) and defines no
brand colour of its own — it reuses STYLE's :root tokens, so the palette stays
single-source. WEB_STYLE is never inlined by the server; it exists only in the
www stylesheet.

Pure data: string constants, no imports, no logic. Safe to import from a build
script without pulling in the engine.
"""

MARK = """<svg class="logo" viewBox="8.6 4 299.3 272" xmlns="http://www.w3.org/2000/svg" aria-hidden="true"><g transform="scale(0.86,1)"><defs> <clipPath id="right"><rect x="245" y="0" width="200" height="295"/></clipPath> <clipPath id="right-c"><rect x="240" y="0" width="200" height="295"/></clipPath> </defs> <path fill="currentColor" fill-rule="evenodd" clip-path="url(#right)" d="M76.8 10.7 L74.8 11.7 L72.5 14.2 L72.5 38.6 L73.7 41.2 L77.1 43.5 L253.7 43.5 L255.1 44.5 L258.8 44.5 L260.1 45.5 L262.0 45.6 L269.2 49.7 L274.3 54.8 L274.7 56.1 L276.3 57.9 L278.4 62.0 L278.5 64.9 L279.5 66.4 L279.4 68.1 L277.1 71.4 L274.8 72.5 L269.2 72.5 L267.6 73.5 L259.3 73.5 L257.6 72.5 L80.2 72.5 L77.9 73.7 L74.7 76.8 L73.5 79.3 L73.5 93.8 L74.7 96.2 L78.0 99.4 L80.9 99.5 L82.0 100.4 L83.1 99.5 L84.7 99.5 L86.4 100.5 L87.9 100.5 L89.4 99.5 L100.7 99.5 L102.4 100.5 L104.4 99.5 L134.6 99.5 L136.4 100.5 L270.6 100.5 L272.2 99.5 L276.7 99.5 L278.5 101.1 L278.5 106.7 L275.4 114.1 L269.1 120.3 L263.6 123.0 L267.3 124.5 L269.2 123.5 L273.6 123.5 L275.2 124.5 L279.6 124.5 L281.9 122.6 L290.1 118.3 L292.9 115.7 L294.2 115.3 L300.3 109.2 L302.7 104.9 L304.4 103.1 L305.5 100.9 L305.6 99.0 L307.4 96.0 L307.5 94.1 L309.5 89.8 L309.5 85.1 L310.5 83.7 L310.5 73.3 L309.5 71.8 L309.5 66.3 L308.5 64.9 L308.5 62.1 L307.6 61.0 L306.4 56.0 L301.4 45.9 L299.7 44.1 L297.3 39.8 L292.7 35.1 L292.3 33.8 L283.2 25.7 L275.9 21.3 L274.1 19.6 L268.0 16.6 L266.0 16.4 L263.0 14.6 L261.1 14.5 L256.8 12.5 L253.2 12.5 L251.7 11.5 L246.2 11.5 L244.6 10.5 L237.3 10.5 L235.6 11.5 L193.4 11.5 L191.6 10.5 Z M102.8 175.7 L100.9 176.7 L98.7 178.8 L97.5 181.1 L97.5 195.6 L99.8 199.3 L104.3 201.5 L293.6 201.5 L295.0 200.6 L297.2 200.3 L301.3 196.1 L303.5 191.7 L303.5 186.2 L301.3 180.9 L298.1 177.7 L292.7 175.5 Z M103.8 224.7 L101.8 225.7 L97.5 230.4 L97.5 244.9 L98.7 247.1 L100.8 249.3 L103.3 250.5 L250.6 250.5 L255.2 248.3 L259.5 242.7 L259.5 233.3 L258.4 230.9 L254.1 226.7 L248.7 224.5 Z M101.8 124.7 L98.7 127.9 L97.5 130.2 L97.5 143.7 L98.7 146.1 L101.8 149.3 L104.0 149.6 L105.3 150.5 L123.6 150.5 L125.4 149.5 L164.6 149.5 L166.4 150.5 L218.7 150.5 L220.1 149.5 L223.0 149.4 L224.9 147.7 L226.2 147.3 L228.4 145.1 L230.5 139.7 L230.5 134.3 L229.5 132.9 L229.4 130.9 L226.2 126.7 L222.7 124.5 Z"/> <rect x="73" y="11" width="179" height="33" rx="16.5" fill="currentColor"/> <rect x="73" y="73" width="179" height="27" rx="13.5" fill="currentColor"/> <rect x="98" y="125" width="133" height="26" rx="13" fill="currentColor"/> <rect x="98" y="176" width="206" height="26" rx="13" fill="currentColor"/> <rect x="98" y="225" width="162" height="26" rx="13" fill="currentColor"/> <rect x="18" y="12" width="37" height="256" rx="18.5" fill="currentColor"/> <path fill="currentColor" fill-rule="evenodd" clip-path="url(#right-c)" d="M263.8 123.7 L262.7 124.5 L255.3 124.5 L253.8 125.5 L248.2 125.5 L245.7 127.8 L244.5 130.4 L244.5 142.7 L245.4 144.0 L245.7 146.2 L249.3 148.5 L279.8 148.5 L281.2 149.5 L284.7 149.5 L286.1 150.5 L289.0 150.6 L299.1 155.6 L300.9 157.3 L305.2 159.7 L313.3 167.9 L319.4 177.9 L319.6 180.0 L322.5 186.1 L322.5 189.8 L323.5 191.4 L323.5 203.6 L322.5 205.2 L322.5 208.8 L321.6 210.0 L320.4 215.1 L316.4 223.1 L313.7 225.9 L313.3 227.2 L307.2 233.3 L302.9 235.7 L301.1 237.4 L288.9 242.5 L286.1 242.5 L284.7 243.5 L280.2 243.5 L278.7 244.5 L273.0 244.6 L270.7 246.9 L269.5 249.1 L269.5 266.6 L270.0 267.4 L283.7 267.5 L285.2 266.5 L290.8 266.5 L292.1 265.5 L295.8 265.5 L297.1 264.5 L300.0 264.4 L301.1 263.5 L303.9 263.5 L321.1 255.4 L323.9 252.7 L325.2 252.3 L336.3 241.1 L336.7 239.9 L339.3 237.1 L340.6 233.9 L342.3 232.1 L345.4 226.1 L347.6 218.0 L348.5 216.9 L348.5 213.2 L349.5 211.9 L349.5 208.2 L350.5 206.6 L350.5 190.3 L349.5 188.8 L349.5 184.2 L348.5 182.9 L348.4 180.0 L347.5 178.9 L347.5 176.1 L341.4 162.9 L339.7 161.1 L335.3 153.8 L325.2 143.7 L323.9 143.3 L320.2 139.7 L318.9 139.3 L317.1 137.7 L313.9 136.4 L312.1 134.7 L306.0 131.6 L304.0 131.4 L301.0 129.6 L299.1 129.5 L291.9 126.5 L289.1 126.5 L287.7 125.5 L283.2 125.5 L281.7 124.5 L275.2 124.5 L273.7 123.5 L269.2 123.5 L267.6 124.5 L265.8 123.5 Z M27.8 11.7 L22.8 13.7 L19.7 16.9 L17.5 21.4 L17.5 257.7 L18.4 259.0 L18.7 261.2 L22.9 265.3 L27.1 267.5 L52.7 267.5 L54.5 265.6 L54.5 13.3 L52.6 11.5 Z"/></g></svg>"""

MARK_COLOR = """<svg viewBox="8.6 4 299.3 272" xmlns="http://www.w3.org/2000/svg"><g transform="scale(0.86,1)"><defs> <clipPath id="right"><rect x="245" y="0" width="200" height="295"/></clipPath> <clipPath id="right-c"><rect x="240" y="0" width="200" height="295"/></clipPath> </defs> <path fill="#007481" fill-rule="evenodd" clip-path="url(#right)" d="M76.8 10.7 L74.8 11.7 L72.5 14.2 L72.5 38.6 L73.7 41.2 L77.1 43.5 L253.7 43.5 L255.1 44.5 L258.8 44.5 L260.1 45.5 L262.0 45.6 L269.2 49.7 L274.3 54.8 L274.7 56.1 L276.3 57.9 L278.4 62.0 L278.5 64.9 L279.5 66.4 L279.4 68.1 L277.1 71.4 L274.8 72.5 L269.2 72.5 L267.6 73.5 L259.3 73.5 L257.6 72.5 L80.2 72.5 L77.9 73.7 L74.7 76.8 L73.5 79.3 L73.5 93.8 L74.7 96.2 L78.0 99.4 L80.9 99.5 L82.0 100.4 L83.1 99.5 L84.7 99.5 L86.4 100.5 L87.9 100.5 L89.4 99.5 L100.7 99.5 L102.4 100.5 L104.4 99.5 L134.6 99.5 L136.4 100.5 L270.6 100.5 L272.2 99.5 L276.7 99.5 L278.5 101.1 L278.5 106.7 L275.4 114.1 L269.1 120.3 L263.6 123.0 L267.3 124.5 L269.2 123.5 L273.6 123.5 L275.2 124.5 L279.6 124.5 L281.9 122.6 L290.1 118.3 L292.9 115.7 L294.2 115.3 L300.3 109.2 L302.7 104.9 L304.4 103.1 L305.5 100.9 L305.6 99.0 L307.4 96.0 L307.5 94.1 L309.5 89.8 L309.5 85.1 L310.5 83.7 L310.5 73.3 L309.5 71.8 L309.5 66.3 L308.5 64.9 L308.5 62.1 L307.6 61.0 L306.4 56.0 L301.4 45.9 L299.7 44.1 L297.3 39.8 L292.7 35.1 L292.3 33.8 L283.2 25.7 L275.9 21.3 L274.1 19.6 L268.0 16.6 L266.0 16.4 L263.0 14.6 L261.1 14.5 L256.8 12.5 L253.2 12.5 L251.7 11.5 L246.2 11.5 L244.6 10.5 L237.3 10.5 L235.6 11.5 L193.4 11.5 L191.6 10.5 Z M102.8 175.7 L100.9 176.7 L98.7 178.8 L97.5 181.1 L97.5 195.6 L99.8 199.3 L104.3 201.5 L293.6 201.5 L295.0 200.6 L297.2 200.3 L301.3 196.1 L303.5 191.7 L303.5 186.2 L301.3 180.9 L298.1 177.7 L292.7 175.5 Z M103.8 224.7 L101.8 225.7 L97.5 230.4 L97.5 244.9 L98.7 247.1 L100.8 249.3 L103.3 250.5 L250.6 250.5 L255.2 248.3 L259.5 242.7 L259.5 233.3 L258.4 230.9 L254.1 226.7 L248.7 224.5 Z M101.8 124.7 L98.7 127.9 L97.5 130.2 L97.5 143.7 L98.7 146.1 L101.8 149.3 L104.0 149.6 L105.3 150.5 L123.6 150.5 L125.4 149.5 L164.6 149.5 L166.4 150.5 L218.7 150.5 L220.1 149.5 L223.0 149.4 L224.9 147.7 L226.2 147.3 L228.4 145.1 L230.5 139.7 L230.5 134.3 L229.5 132.9 L229.4 130.9 L226.2 126.7 L222.7 124.5 Z"/> <rect x="73" y="11" width="179" height="33" rx="16.5" fill="#007481"/> <rect x="73" y="73" width="179" height="27" rx="13.5" fill="#007481"/> <rect x="98" y="125" width="133" height="26" rx="13" fill="#007481"/> <rect x="98" y="176" width="206" height="26" rx="13" fill="#007481"/> <rect x="98" y="225" width="162" height="26" rx="13" fill="#007481"/> <rect x="18" y="12" width="37" height="256" rx="18.5" fill="#00404A"/> <path fill="#00404A" fill-rule="evenodd" clip-path="url(#right-c)" d="M263.8 123.7 L262.7 124.5 L255.3 124.5 L253.8 125.5 L248.2 125.5 L245.7 127.8 L244.5 130.4 L244.5 142.7 L245.4 144.0 L245.7 146.2 L249.3 148.5 L279.8 148.5 L281.2 149.5 L284.7 149.5 L286.1 150.5 L289.0 150.6 L299.1 155.6 L300.9 157.3 L305.2 159.7 L313.3 167.9 L319.4 177.9 L319.6 180.0 L322.5 186.1 L322.5 189.8 L323.5 191.4 L323.5 203.6 L322.5 205.2 L322.5 208.8 L321.6 210.0 L320.4 215.1 L316.4 223.1 L313.7 225.9 L313.3 227.2 L307.2 233.3 L302.9 235.7 L301.1 237.4 L288.9 242.5 L286.1 242.5 L284.7 243.5 L280.2 243.5 L278.7 244.5 L273.0 244.6 L270.7 246.9 L269.5 249.1 L269.5 266.6 L270.0 267.4 L283.7 267.5 L285.2 266.5 L290.8 266.5 L292.1 265.5 L295.8 265.5 L297.1 264.5 L300.0 264.4 L301.1 263.5 L303.9 263.5 L321.1 255.4 L323.9 252.7 L325.2 252.3 L336.3 241.1 L336.7 239.9 L339.3 237.1 L340.6 233.9 L342.3 232.1 L345.4 226.1 L347.6 218.0 L348.5 216.9 L348.5 213.2 L349.5 211.9 L349.5 208.2 L350.5 206.6 L350.5 190.3 L349.5 188.8 L349.5 184.2 L348.5 182.9 L348.4 180.0 L347.5 178.9 L347.5 176.1 L341.4 162.9 L339.7 161.1 L335.3 153.8 L325.2 143.7 L323.9 143.3 L320.2 139.7 L318.9 139.3 L317.1 137.7 L313.9 136.4 L312.1 134.7 L306.0 131.6 L304.0 131.4 L301.0 129.6 L299.1 129.5 L291.9 126.5 L289.1 126.5 L287.7 125.5 L283.2 125.5 L281.7 124.5 L275.2 124.5 L273.7 123.5 L269.2 123.5 L267.6 124.5 L265.8 123.5 Z M27.8 11.7 L22.8 13.7 L19.7 16.9 L17.5 21.4 L17.5 257.7 L18.4 259.0 L18.7 261.2 L22.9 265.3 L27.1 267.5 L52.7 267.5 L54.5 265.6 L54.5 13.3 L52.6 11.5 Z"/></g></svg>"""


STYLE = """
:root { --sgh:#007481; --sgh-dark:#00404A; --sgh-medium:#00606B;
        --sgh-light:#B8DCE0; --sgh-bg:#F0F7F8;
        --text:#000; --gray600:#666; --gray200:#CCC; --gray100:#E5E5E5;
        --error:#A03A4C; --warning:#C99700;
        /* Shared field width across steps 1-3 and the result card. */
        --field-width:24rem;
        /* Field height, shared with the buttons beside it, so the bar
           and the buttons sit on one line. */
        --field-height:2.15rem; }
* { box-sizing:border-box }
body { margin:0; background:#fff; color:var(--text);
       font:15px/1.5 "Segoe UI",system-ui,sans-serif }
main { max-width:62rem; margin:0 auto; padding:1.5rem 1.5rem 4rem }
h1 { font-size:1.3rem; margin:0; color:var(--sgh-dark);
     display:flex; align-items:center; gap:.55rem }
.logo { height:1.6rem; width:auto; flex:none }
h1 .version { font-size:.7rem; color:var(--gray600); font-weight:400 }
p.subtitle-line { color:var(--gray600); margin:.2rem 0 1.2rem; font-size:.92rem }
.ui-lang { float:right; display:flex; align-items:center; gap:.4rem;
           margin:0 0 .3rem; font-size:.8rem; color:var(--gray600) }
.ui-lang label { display:inline; margin:0; text-transform:none;
                 letter-spacing:0; font-size:.8rem }
.ui-lang select { width:auto; padding:.28rem .45rem }
h2 { font-size:1rem; margin:1.8rem 0 .5rem; padding-bottom:.25rem;
     color:var(--sgh); border-bottom:2px solid var(--sgh) }
h3 { font-size:.85rem; margin:1rem 0 .3rem; color:var(--gray600);
     font-weight:600 }
.bar { background:var(--sgh-bg); border:1px solid var(--sgh-light);
         border-radius:6px; padding:.9rem 1.1rem }
.row { display:flex; flex-wrap:wrap; gap:1rem 1.4rem; align-items:flex-end }
.field { flex:1 1 15rem }
label { display:block; font-size:.78rem; color:var(--gray600);
        margin-bottom:.2rem; text-transform:uppercase; letter-spacing:.04em }
select { font:inherit; padding:.42rem .5rem; border:1px solid var(--gray200);
         border-radius:4px; background:#fff; width:100% }
select:focus, input:focus { outline:2px solid var(--sgh); outline-offset:1px }
input[type=text], input[type=file] { font:inherit; padding:.42rem .5rem;
         border:1px solid var(--gray200); border-radius:4px; width:100% }
.buttons { display:flex; gap:.6rem; margin-top:.9rem; flex-wrap:wrap }
button { font:inherit; padding:.55rem 1.1rem; border:1px solid var(--sgh);
         border-radius:4px; background:var(--sgh); color:#fff; cursor:pointer }
button.secondary { background:#fff; color:var(--sgh) }
button:hover { background:var(--sgh-medium); border-color:var(--sgh-medium);
               color:#fff }
.path { font-size:.9rem }
.path code { background:#fff; border:1px solid var(--gray200);
                padding:.28rem .45rem; border-radius:4px }
a { color:var(--sgh-dark) }
.fineprint { font-size:.82rem; color:var(--gray600) }
.fineprint a { margin-right:.9rem }
.state { margin:.9rem 0 0; font-size:.86rem; color:var(--gray600) }
.state strong { color:var(--text); font-weight:600 }
.state.error { color:var(--error) }
.card { border:1px solid var(--gray200); border-radius:6px;
         padding:.9rem 1.1rem; margin:.8rem 0 }
.message { border-left:4px solid var(--sgh); padding:.55rem .9rem;
             background:var(--sgh-bg); margin:.8rem 0 }
.message.error { border-color:var(--error); background:#fbf3f4 }
.message.warning { border-color:var(--warning); background:#fbf8ec }
.counts { display:flex; flex-wrap:wrap; gap:.5rem 1.6rem; margin:.4rem 0 .2rem;
          padding:0; list-style:none }
.counts li { font-size:.92rem }
.counts b { color:var(--error); font-size:1.05rem }
.counts.minor b { color:var(--warning) }
ol.listing { padding-left:1.9rem; font-family:"Times New Roman",Times,serif;
           font-size:1.02rem; line-height:1.45 }
ol.listing li { margin:.35rem 0 }
.listing-no-numbers { list-style:none; padding-left:0 }
table { border-collapse:collapse; width:100%; font-size:.87rem;
        margin-top:.5rem }
th, td { text-align:left; padding:.38rem .5rem; vertical-align:top;
         border-bottom:1px solid var(--gray200) }
th { color:#fff; background:var(--sgh); font-weight:600 }
tbody tr:nth-child(even) { background:var(--sgh-bg) }
details { margin:.7rem 0 }
details > summary { cursor:pointer; color:var(--sgh-dark); font-size:.9rem;
                    padding:.3rem 0 }
details[open] > summary { font-weight:600 }
.features { margin:.2rem 0 0; padding-left:1.1rem; color:var(--gray600);
         font-size:.9rem }
/* License modal: the GPL body + third-party license texts (scrollable) and the
   CSS-only accordion for per-dependency licences (hidden checkbox toggles the panel,
   the same no-JS idiom as the notes table -- works offline and under the strict CSP). */
.license-body, .tp-panel pre { max-height:16rem; overflow:auto; white-space:pre-wrap;
         font-size:.72rem; line-height:1.4; background:var(--gray100);
         padding:.6rem .7rem; border-radius:4px; margin:.3rem 0 }
table.tp-notices { border-collapse:collapse; width:100%; font-size:.82rem; margin:.4rem 0 }
table.tp-notices th, table.tp-notices td { text-align:left; padding:.2rem .5rem;
         border-bottom:1px solid var(--gray100); vertical-align:top }
table.tp-notices label { color:var(--sgh); text-decoration:underline; cursor:pointer }
.tp-panel { display:none }
.tp-toggle:checked + .tp-panel { display:block }
.tp-panel .tp-head { display:block; font-weight:600; color:var(--sgh); cursor:pointer;
         margin:.5rem 0 .1rem }
/* The license modal is a FIXED size: expanding a section scrolls WITHIN it instead
   of growing the dialog and shifting it on screen. The sticky × (form.close) stays
   put while the body scrolls. */
#mlicense { width:min(680px, 92vw); height:min(82vh, 700px) }
.directories { list-style:none; padding:0; margin:.4rem 0 0; columns:2;
            font-size:.9rem }
.directories li { margin:.15rem 0 }
.empty { color:var(--gray600) }
code { background:var(--gray100); padding:.08rem .3rem; border-radius:3px;
       font-size:.9em }
"""

# Style for the gaps block — added during the layout rebuild.
STYLE += """
p.summary { font-size:1.05rem; margin:.2rem 0 }
/* The state classes are multipurpose: „warning” also carries a smaller font
   size, because it handles the fine-print notes under the buttons too, and
   „error” in one variant adds a flex-basis. In the summary line that gave a
   fragment 18% smaller than its surroundings, which reads like a different
   typeface. Here only their color counts. */
.summary strong { font-size:inherit; font-weight:600; flex:none }
p.summary .error { color:var(--error) }
.group { display:flex; gap:1.2rem; align-items:baseline; padding:.35rem 0;
         border-bottom:1px solid var(--gray100) }
.group .error { color:var(--error); font-weight:600; flex:0 0 13rem }
.group .less { color:var(--warning); font-weight:600; flex:0 0 13rem }
.group .numbers { font-size:.9rem; color:var(--gray600) }
.entry-sample { font-family:"Times New Roman",Times,serif; font-size:1.02rem;
                border-left:3px solid var(--sgh-light); padding:.3rem 0 .3rem .8rem }
p.hint { font-size:.86rem; background:var(--sgh-bg);
              border-left:4px solid var(--sgh); padding:.5rem .8rem; margin:1rem 0 0 }
"""

# Style for the action card — added during the layout rebuild.
STYLE += """
/* Indent equal to the numbered circle plus the gap, so the card sits under the
   step labels, not before them. Width like the bar in step 1. */
/* Indent equal to the numbered circle plus the gap, so the effect sits on one
   line with the step labels, not before them. */
.step-effect { margin-left:calc(1.6rem + .8rem) }
.step-effect:empty { display:none }
.busy { display:flex; gap:1.4rem; align-items:flex-start; flex-wrap:wrap;
         margin-top:.9rem; margin-left:calc(1.6rem + .8rem) }
.card.action { flex:0 1 var(--field-width); margin:0; background:#fff }
.aside { flex:1 1 15rem }
.aside h3 { margin-top:0 }
button.primary { font-size:1.02rem; padding:.65rem 1.4rem }
p.effect { font-size:.86rem; color:var(--gray600); margin:.6rem 0 0 }
.done { display:flex; gap:1rem; align-items:center; flex-wrap:wrap;
          justify-content:space-between;
          border-top:1px solid var(--gray200); margin-top:.9rem; padding-top:.8rem }
a.download { display:inline-flex; align-items:center; flex:none; border:1px solid var(--sgh); border-radius:4px;
            padding:.4rem .9rem; text-decoration:none; color:var(--sgh) }
a.download:hover { background:var(--sgh); color:#fff }
/* „Download” is a link, not a button, so the rule for icons in buttons does not
   cover it -- yet it looks like a button and must carry an icon just the same. */
a.download svg { width:1em; height:1em; vertical-align:-.12em;
                margin-right:.4em; flex:none }
.warning { color:var(--warning); font-size:.86rem }
.ok { color:var(--sgh); font-size:.86rem }
/* Green is not in the SGH palette, so it is muted and dark, not to clash beside
   the teal. Color alone is not enough -- not everyone tells it apart -- which is
   why a checked-off step also gets a mark. */
.good { color:#1E6B3A }
/* Icons in buttons: size from the text, color from the button, lifted slightly
   so they sit on the line of type. Without this rule the browser draws the SVG
   at its default image size and the label drops below the icon -- that is how the
   page looked when the rule mistakenly missed the stylesheet. */
button svg { width:1em; height:1em; vertical-align:-.12em; margin-right:.4em;
             flex:none }
button { display:inline-flex; align-items:center }
/* The step badge has its own rule without the lift -- otherwise the glyph drops
   below the center of the circle. */
span.step.glyph { display:grid; place-items:center }
span.step.glyph svg { width:1.15em; height:1.15em; margin:0; vertical-align:0 }
span.step.pending   { background:#2C6E9B }
span.step.ok    { background:#1E6B3A }
span.step.warning { background:var(--warning) }
span.step.error   { background:var(--error) }
/* „Now do this”. In this role yellow does not clash with warnings, because there
   it sits in the step badge and in the notes text, never in a button's fill. */
button.next { background:var(--warning); border-color:var(--warning); color:#fff }
button.next:hover { background:#B08600; border-color:#B08600 }
.step-result { margin-top:.7rem; border-top:1px solid var(--sgh-light);
               padding-top:.7rem }
.step-result h2 { font-size:1rem; margin:0 0 .4rem }
/* Notes table: scrollable, resizable downward with the browser's drag handle.
   No fixed height, so with two notes no empty rectangle is left. */
/* A column layout not for the direction, but because it drops whitespace-only
   nodes on its own. The newline between <div> and <table> created its own
   text-height row in the block, and a white bar showed above the header. */
.notes-table { display:flex; flex-direction:column;
               border:1px solid var(--gray200); border-radius:4px;
               margin:.6rem 0; background:#fff; overflow:hidden }
/* Expanding without a script. Rows past the first five are hidden until the
   checkbox is checked; the toggle's label changes together with the state. */
/* Killed by a rule, not by the „hidden” attribute alone: as a form element it
   left a bar the height of its own row above the header. */
.notes-table > input { display:none }
#all-notes:not(:checked) ~ table tr.rest { display:none }
#all-notes:checked ~ label .when-collapsed,
#all-notes:not(:checked) ~ label .when-expanded { display:none }
label.more { display:block; padding:.4rem .6rem; font-size:.82rem;
               color:var(--sgh); cursor:pointer; text-align:center;
               border-top:1px solid var(--gray100);
               background:var(--sgh-bg) }
label.more:hover { background:var(--sgh-light) }
.busy-overlay { position:fixed; inset:0; z-index:50;
                 background:rgba(0,64,74,.35); display:grid; place-items:center }
.busy-overlay[hidden] { display:none }
.busy-dialog { background:#fff; border-radius:8px; padding:1.6rem 2rem;
              box-shadow:0 8px 40px rgba(0,64,74,.3); text-align:center;
              min-width:17rem }
.busy-dialog p { margin:.5rem 0 0 }
.circle { width:2.2rem; height:2.2rem; margin:0 auto; border-radius:50%;
         border:3px solid var(--sgh-light); border-top-color:var(--sgh);
         animation:spin .8s linear infinite }
@keyframes spin { to { transform:rotate(360deg) } }
p.footer { font-size:.8rem; color:var(--gray600); margin:.4rem 0 0 }
p.footer a { color:var(--sgh) }
/* No margin: the browser gives the table its own top spacing, through which a
   white bar of the box background showed above the header. */
.notes-table table { border-collapse:collapse; width:100%; font-size:.86rem;
                     margin:0 }
.notes-table th { position:sticky; top:0; background:var(--sgh-bg);
                  text-align:left; font-size:.76rem; letter-spacing:.04em;
                  text-transform:uppercase; color:var(--gray600);
                  padding:.4rem .6rem; border-bottom:1px solid var(--sgh-light) }
.notes-table td { padding:.4rem .6rem; border-bottom:1px solid var(--gray100);
                  vertical-align:top }
.notes-table tr:last-child td { border-bottom:none }
/* The state badge and row number sit centered in the cell on both axes. The
   note text stays at the top edge, because it can span several lines and top
   alignment keeps it on one line with its neighbors' first line. */
.notes-table td:first-child, .notes-table td:nth-child(2) {
    vertical-align:middle; text-align:center }
.notes-table th:nth-child(2) { text-align:center }
.notes-table td:first-child { width:2.2rem }
.notes-table td:nth-child(2) { width:3.4rem; color:var(--gray600);
                               font-variant-numeric:tabular-nums }
span.state { display:grid; place-items:center; width:1.2rem; height:1.2rem;
            border-radius:50%; color:#fff; margin:0 auto }
span.state svg { width:.95em; height:.95em; margin:0; vertical-align:0 }
/* White glyph on the coloured dot. `span.state` already sets color:#fff, but the
   block-level `.state.error { color:var(--error) }` (more specific than span.state)
   was leaking red onto the error dot's icon — red on a red circle, invisible
   (U9). Re-assert white here (specificity beats `.state.error`). */
span.state.error { background:var(--error); color:#fff }
span.state.warning { background:var(--warning); color:#fff }
"""

# Style for the dialogs.
STYLE += """
dialog { border:none; border-radius:8px; padding:1.4rem 1.6rem; max-width:34rem;
         max-height:85vh; overflow-y:auto;
         box-shadow:0 8px 40px rgba(0,64,74,.25) }
dialog::backdrop { background:rgba(0,64,74,.35) }
dialog h3 { margin:1.1rem 0 .3rem; color:var(--sgh-dark); font-size:.95rem }
dialog h3:first-of-type { margin-top:0 }
/* The close × stays reachable on a tall modal (high zoom): the dialog scrolls
   inside itself and the × sticks to its top-right. */
form.close { position:sticky; top:0; z-index:2; float:right;
             margin:-.6rem -.8rem 0 0 }
form.close button { background:#fff; border:none; color:var(--gray600);
                      font-size:1.4rem; line-height:1; padding:.2rem .4rem;
                      border-radius:4px; cursor:pointer }
form.close button:hover { color:var(--error); background:none }
form.slim-row { display:flex; gap:.5rem; align-items:center; margin:.3rem 0 .2rem }
form.slim-row input[type=text] { flex:1 1 auto }
button.edit { font-size:.78rem; padding:.2rem .6rem; margin-left:.5rem;
                background:#fff; color:var(--sgh) }
/* The language modal stacks two labelled selects; the mismatch dialog lays its
   two actions in a row. */
.language-fields { display:grid; grid-template-columns:max-content auto;
                    gap:.5rem .7rem; align-items:center; margin:.5rem 0;
                    text-transform:none; letter-spacing:0; font-weight:400 }
.language-fields select { width:auto }
.language-link { display:block; margin:.7rem 0 0; text-transform:none;
                   letter-spacing:0; font-weight:400; font-size:.9rem }
.language-link input { margin-right:.4rem }
.language-actions { display:flex; gap:.5rem; align-items:center;
                      margin-top:.5rem }
"""

# Style for the wizard — numbered steps, so the order is visible from the layout.
STYLE += """
ol.steps { list-style:none; margin:0; padding:0 }
ol.steps > li { display:flex; gap:.8rem; align-items:flex-start;
                padding:.7rem 0; border-bottom:1px solid var(--sgh-light) }
ol.steps > li:last-child { border-bottom:none; padding-bottom:.2rem }
span.step { flex:none; width:1.6rem; height:1.6rem; border-radius:50%;
            background:var(--sgh); color:#fff; font-size:.85rem;
            display:flex; align-items:center; justify-content:center;
            font-weight:600; margin-top:.15rem }
.step-content { flex:1 1 auto; min-width:0 }
.step-content > label { margin-bottom:.3rem }
/* The first three steps have three different controls -- a path in <code> fit to
   its content and two <select>s with their own widths. One variable and one box
   for all of them, so the bars line up in a column, not in a staircase. */
.step-content .slim-row > code.path-code,
.step-content .slim-row > select { flex:none; box-sizing:border-box;
    width:min(var(--field-width), 100%); height:var(--field-height); font-size:.86rem;
    padding:.3rem .5rem; margin:0 }
code.path-code { display:flex; align-items:center; background:#fff;
                   border:1px solid var(--gray200); border-radius:4px;
                   overflow:hidden; text-overflow:ellipsis; white-space:nowrap }
/* Helper buttons get their spacing from the row gap, not from their own margin
   -- otherwise the first one drifts from the field differently than the rest. */
.step-content .slim-row { display:flex; gap:.4rem; align-items:center;
                       flex-wrap:wrap }
.step-content .slim-row button.edit { margin-left:0;
    height:var(--field-height) }
"""

# Style for the two buttons in the finished-bibliography card.
STYLE += """
/* Buttons on their own line, centered in the card. With „space-between” they
   sat under the file name at the left edge after wrapping. */
.two-buttons { display:flex; gap:.5rem; flex:1 1 100%;
              justify-content:center }
button.download { background:#fff; color:var(--sgh); cursor:pointer }
button.download:hover { background:var(--sgh); color:#fff }
"""


# --- Browser transport components (www only) ---------------------------------
# Styles the pieces that exist ONLY in the browser build — the upload dropzone,
# the Pyodide boot loader, the flow tabs, the download row — using the design
# tokens defined in STYLE's :root above. No brand colour is redefined here, so
# the palette stays single-source; only two surface tints unique to the www
# error/warning panels are added. Never inlined by the server: this rides only in
# build/www/css/style.css (STYLE + WEB_STYLE), which the landing links.
WEB_STYLE = """
:root { --error-bg:#FBF3F4; --warning-bg:#FBF8EC }
/* Progressive disclosure depends on the `hidden` attribute actually hiding: a
   component with an explicit `display` (the flex download row, the inline-block
   download links) would otherwise defeat `hidden` and show every result state at
   once, before a file is even chosen. This makes `hidden` win everywhere. */
[hidden] { display:none !important }
/* Page frame: a narrower column than the local wizard, with its own padding.
   Overrides STYLE's body/main so the two paddings do not stack. */
body { max-width:48rem; margin:0 auto; padding:1.2rem 1rem 3rem }
main { max-width:none; margin:0; padding:0 }
.skip { position:absolute; left:-999px }
.skip:focus { position:static; display:inline-block; margin-bottom:.5rem }
header.site { display:flex; align-items:center; justify-content:space-between;
              gap:1rem; flex-wrap:wrap }
.brand { display:flex; align-items:center; gap:.5rem; color:var(--sgh-dark) }
.brand .logo { height:1.7rem; width:auto; color:var(--sgh) }
.brand b { font-size:1.35rem }
.lang { display:flex; align-items:center; gap:.4rem; margin:0;
        font-size:.8rem; color:var(--gray600); text-transform:none;
        letter-spacing:0 }
.lang span { text-transform:none; letter-spacing:0; font-size:.8rem;
             color:var(--gray600); margin:0 }
.lang select { width:auto }
.tagline { font-size:1.05rem; margin:.8rem 0 .2rem; color:var(--text) }
.privacy { color:var(--gray600); margin:.2rem 0 1.2rem; font-size:.92rem }
/* The small uppercase caption over a select or the upload field. */
.field > span, label.field { display:block; font-size:.76rem;
        text-transform:uppercase; letter-spacing:.04em; color:var(--gray600);
        margin-bottom:.3rem }
/* Boot loader — Pyodide load feedback with a spinner (reuses STYLE's @keyframes
   spin). */
.boot { display:flex; align-items:center; gap:.6rem; background:var(--sgh-bg);
        border-radius:10px; padding:.9rem 1.1rem;
        font-family:ui-monospace,SFMono-Regular,monospace; font-size:13px;
        color:var(--gray600) }
.spinner { width:14px; height:14px; border:2px solid var(--sgh-light);
           border-top-color:var(--sgh); border-radius:50%;
           animation:spin .8s linear infinite; flex:none }
.boot.done .spinner, .boot.failed .spinner { display:none }
.boot.failed { color:var(--error); background:var(--error-bg) }
@media (prefers-reduced-motion:reduce) { .spinner { animation:none } }
.controls { display:flex; align-items:flex-end; justify-content:space-between;
            gap:1rem; flex-wrap:wrap; margin:1rem 0 }
.controls .field { flex:1 1 16rem; margin:0 }
.tabs { display:flex; gap:.4rem }
.tab { border-radius:4px 4px 0 0; background:#fff; color:var(--sgh) }
.tab[aria-selected="true"] { background:var(--sgh); color:#fff }
.flow { margin-top:1rem }
/* Same frame/colour as the finished-file card (`.card`): 1px solid gray, radius 6,
   white — so the upload field reads as part of the same family, not a loud dashed
   box (U10). The accent (teal border) still appears on hover / drag / loaded. */
.dropzone { border:1px solid var(--gray200); border-radius:6px; background:#fff;
            padding:1.6rem 1rem; text-align:center; color:var(--gray600);
            cursor:pointer; transition:border-color .15s, background .15s }
/* Upload row: the drop zone takes the field's place — same width as a dropdown, so
   it lines up with the style step above it — and stands ~3x taller, an easy target;
   the „New” button sits beside it, like the local build's file-step buttons. */
.step-content .slim-row.upload-row { align-items:flex-start }
.step-content .upload-row .dropzone { width:min(var(--field-width), 100%); box-sizing:border-box;
    min-height:calc(3 * var(--field-height)); margin:0; padding:.5rem 1rem;
    display:flex; align-items:center; justify-content:center }
.dropzone:hover, .dropzone:focus { border-color:var(--sgh); outline:none }
.dropzone.dragover { border-color:var(--sgh); background:var(--sgh-bg);
                     color:var(--sgh-dark) }
.dropzone.loaded { border-color:var(--sgh); color:var(--text) }
.dropzone.invalid { border-color:var(--error); color:var(--error);
                    background:var(--error-bg) }
.actions { display:flex; gap:.6rem; flex-wrap:wrap; align-items:center;
           margin:1rem 0 }
.status { font-size:.9rem; color:var(--gray600); min-height:1.2em; margin:.4rem 0 }
.status.error { color:var(--error) }
.downloads { display:flex; gap:.6rem; flex-wrap:wrap; align-items:center;
             margin:1rem 0 }
a.dl { display:inline-block; padding:.55rem 1rem; background:var(--sgh);
       color:#fff; border-radius:4px; text-decoration:none }
a.dl:hover { background:var(--sgh-medium); color:#fff }
a.dl.ghost { background:#fff; color:var(--sgh); border:1px solid var(--sgh) }
.panel { border-left:4px solid var(--sgh); border-radius:4px; padding:.8rem 1rem;
         margin:1rem 0; background:var(--sgh-bg) }
.panel.error { border-color:var(--error); background:var(--error-bg) }
.panel.warning { border-color:var(--warning); background:var(--warning-bg) }
.panel h2 { font-size:1rem; margin:0 0 .4rem; border:none; padding:0 }
.panel.steps ol { margin:.4rem 0 0 1.2rem }
.panel.steps li { margin:.25rem 0 }
/* On-page preview: a bordered card. The listing inside is styled by STYLE's
   shared ol.listing rules, so numbering fidelity matches the local page. */
.preview { background:#fff; border:1px solid var(--gray200); border-radius:8px;
           padding:1rem 1.2rem; overflow-x:hidden }
.preview h3 { color:var(--sgh-dark) }
/* Long unbreakable tokens (a bare URL with no spaces) must fold inside the card
   instead of overflowing it (U15); normal text still wraps at spaces. */
.preview ol.listing li { overflow-wrap:anywhere }
/* Validator notes: the base table look (header, zebra rows) comes from STYLE's
   shared table/th/td; only the per-row error/warning tint is www-specific. */
table.notes tr.error td { background:var(--error-bg) }
table.notes tr.warning td { background:var(--warning-bg) }
table.notes td:first-child { width:4rem; text-align:right; color:var(--gray600) }
.lead { color:var(--gray600) }
/* „How it works” as a numbered flow (www build) — one item per on-page step. */
.hiw-steps { margin:.3rem 0 .7rem 1.3rem; padding:0 }
.hiw-steps li { margin:.35rem 0 }
/* Collapsible preview: the same CSS-only toggle the notes table uses, keyed on
   its own checkbox. The browser build wraps the listing (entries past the cutoff
   carry .rest from preview._listing_html) with #all-entries + a „show the rest”
   label; no script. `label.more` / `.when-collapsed` / `.when-expanded` are the
   shared toggle chrome from STYLE. */
.preview-collapse > input { display:none }
#all-entries:not(:checked) ~ ol.rest { display:none }
#all-entries:checked ~ label .when-collapsed,
#all-entries:not(:checked) ~ label .when-expanded { display:none }
.preview-collapse label.more { margin-top:.6rem }
"""
