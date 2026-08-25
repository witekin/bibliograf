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

MARK = """<svg class="logo" viewBox="0 0 2000 1825" xmlns="http://www.w3.org/2000/svg" aria-hidden="true"><path fill="currentColor" d="M1378.5 53.5C1414.11 59.2422 1428.49 66.366 1467.06 79.7217C1498.28 90.508 1544.16 119.944 1568.62 144.268C1585.61 160.542 1602.44 177.887 1618.07 195.45C1658.41 240.831 1683.59 292.768 1703.68 349.614C1720.6 397.54 1723 436 1725 498.5C1710 596.5 1716.21 577.464 1707.01 617.229C1700.46 645.598 1685.55 675.523 1669.31 699.861C1654.59 724.144 1631.88 748.164 1608.44 764.288C1590.87 777.043 1562.74 788.331 1549.71 805.404C1542.48 805.846 1531.69 805.533 1524.18 805.558L1480.79 805.571C1462 805.404 1459.35 806.721 1457.5 805.571C1473.52 790.833 1490.82 776.57 1504.5 759.579C1510.59 752.11 1516.98 745.923 1522.66 738.076C1528.22 730.361 1534.35 723.117 1538 715C1548.64 691.353 1549.71 679.5 1540.87 656L1535.5 648L1527 644.78H1509H1497.74C1248.28 644.783 1033.65 641.558 731.702 641.527L522.398 641.574C494.867 641.589 449.395 643.945 423.727 639.419C377.435 631.258 352.249 567.422 365.263 525.189C388.488 449.809 441.489 461.05 505.125 461.053L628.585 461.055L1002.77 461.071L1212.86 461.067L1275.65 461.026C1345.64 461.009 1411.45 464.374 1480.15 464.35H1493.5C1513.83 464.629 1518.5 464.35 1534.94 450.301C1542.71 437.824 1548.64 431.644 1548.8 417.061C1548.8 404.5 1546.52 399.276 1540.87 384.573C1530.15 356.692 1509.89 323.51 1486.95 304.092C1474.3 293.377 1459.5 271 1432.6 269.5L1409 267.51H1399.5H1360.5H1287.5C1245 267.51 1287.57 267.541 1245 267.51L1139.14 267.451L801.841 267.458L559.001 267.467L490.258 267.498C475.088 267.494 458.242 268.31 442.987 265.817C407.273 259.981 383.072 233.759 369.812 200.457C345.902 140.406 378.505 54.6079 448.645 47.2165C466.782 45.3053 492.7 46.7444 511.902 46.7424L628.517 46.7488L992.598 46.7924L1209.91 46.7906L1270.87 46.7268C1306.17 46.7891 1343.55 47.8641 1378.5 53.5Z"/><path fill="currentColor" d="M142.3 54.0308C199.121 45.7984 248.054 98.6086 256.105 150.829C259.681 174.016 258.661 197.564 258.663 220.963L258.669 321.428L258.675 697.624L258.656 1337.11L258.666 1540.86C258.695 1576.6 259.275 1613.61 258.182 1649.21C257.487 1671.79 248.269 1699.42 235.161 1717.82C216.953 1743.4 195.705 1757.6 164.956 1763.22C102.749 1770.83 55.1493 1719.42 47.5986 1661.05C44.7578 1639.09 45.9569 1613.67 45.9555 1591.38L45.9501 1472.18L45.947 1056.69L45.9656 455.135L45.9379 266.272C45.9086 237.741 44.4229 192.257 46.55 165.803C48.3413 140.341 57.3538 115.917 72.5311 95.3942C90.3907 71.7014 113.057 58.174 142.3 54.0308Z"/><path fill="currentColor" d="M1549.71 805.404L1553 801.5C1553 801.5 1548.13 807.207 1569.81 811.854C1591.5 816.5 1744.16 851 1812.86 935.427C1847.54 978.041 1882.08 1015.63 1905.7 1066.09C1918.21 1092.79 1929 1123.32 1939.16 1151.08C1963.39 1217.43 1961.11 1296.89 1951.43 1364.27C1945.52 1404.33 1942.55 1446.05 1927.18 1483.92C1911.02 1523.71 1892.08 1560.95 1865.92 1595.17C1849.39 1614.98 1833.14 1634 1816.09 1653.23C1786.85 1686.21 1733.68 1716.7 1691.56 1732.12C1644.38 1748.83 1544.63 1776.99 1494.1 1759.17C1486.99 1744.18 1492.47 1657.52 1492.25 1635.99C1492.19 1629.79 1506.69 1613.18 1511.47 1607.75C1540.7 1606.68 1574.1 1603.77 1601.68 1593.37C1632.87 1581.66 1661.3 1566.14 1687.48 1546.05C1731.63 1512.18 1764.21 1463.5 1783.26 1410.95C1791.62 1387.87 1800 1358.96 1801.1 1334.25C1802.33 1308.11 1801.71 1280.97 1801.53 1254.72C1801.32 1231.17 1786.89 1179.45 1775.96 1158.43C1765.22 1137.73 1753.36 1112.28 1740.72 1093.03C1734.57 1083.64 1721.21 1070.29 1714.04 1060.93C1709.56 1055.09 1699.89 1044.41 1694.7 1039.45C1685.35 1030.51 1669.94 1019.09 1658.85 1012.11C1641.38 1001.13 1623.03 989.67 1604.22 981.155C1587.72 973.688 1568.3 969.819 1550.54 965.679C1550.54 965.679 1381 967 1368.5 965C1356 963 1351.5 955.5 1351.5 955.5C1347.35 945 1347.61 937 1347.61 926.699C1347.75 905.091 1347.36 882.785 1347.35 861.151C1347.34 836.342 1340.13 818.123 1369.06 811.812C1398 805.5 1417 805.5 1417 805.5C1417 805.5 1502.5 805.404 1549.71 805.404Z"/><path fill="currentColor" d="M1589.5 1149.32C1592.57 1149.29 1599.71 1149.42 1606 1149.32C1622.23 1149.06 1644.1 1150.28 1659.76 1165.61C1678.79 1184.09 1689.52 1209.49 1689.51 1236.02C1689.6 1275.35 1665.32 1315.9 1624.28 1322.29C1615.44 1323.67 1602.87 1323.14 1593.74 1323.15L1546.34 1323.16L1386.34 1323.14L845.215 1323.13L661.965 1323.18L608.407 1323.17C596.382 1323.17 583.145 1323.73 571.426 1322.11C524.484 1315.66 499.987 1264.47 506.942 1221.07C512.742 1184.88 538.347 1151.75 576.807 1149.67C595.031 1148.69 613.612 1149.24 631.735 1149.25L735.368 1149.32H1142.33L1277.48 1149.31C1299.79 1149.31 1322.3 1149.41 1344.63 1149.22C1425.69 1148.71 1502.5 1150.09 1589.5 1149.32Z"/><path fill="currentColor" d="M1407.71 1493.79C1430.93 1515.23 1436.11 1532.44 1436.59 1563.66C1436.99 1590.52 1428.38 1610.8 1410.06 1630.46C1402.91 1638.27 1382.77 1649.08 1372.77 1649.66C1347.78 1651.09 1319.43 1650.44 1294.23 1650.42L1134.4 1650.41L592.285 1650.43C563.672 1650.63 544.959 1646.36 525.98 1622.99C510.025 1603.34 503.682 1577.24 506.357 1552.31C510.391 1514.75 537.884 1478.65 577.82 1476.99C596.27 1476.18 614.979 1476.56 633.525 1476.57L737.829 1476.64L1144.92 1476.65L1278.42 1476.64C1300.53 1476.64 1322.9 1476.74 1345.02 1476.54C1368.41 1476.34 1388.54 1476.08 1407.71 1493.79Z"/><path fill="currentColor" d="M575.77 808.859C582.945 808.086 600.177 808.499 607.776 808.513L666.605 808.588L864.074 808.578L1090.63 808.528L1161.35 808.518C1172.2 808.52 1192.7 807.446 1202.72 809.064C1292.35 823.523 1292.86 968.871 1200.42 982.102C1157.57 983.703 1106.32 982.346 1062.89 982.346L797.887 982.375L645.549 982.385C621.846 982.375 595.941 982.854 572.263 981.78C559.787 980.198 547.701 974.462 538.139 966.931C483.064 923.554 500.389 816.947 575.77 808.859Z"/></svg>"""

MARK_COLOR = """<svg viewBox="0 0 2000 1825" xmlns="http://www.w3.org/2000/svg"><path fill="#007481" d="M1378.5 53.5C1414.11 59.2422 1428.49 66.366 1467.06 79.7217C1498.28 90.508 1544.16 119.944 1568.62 144.268C1585.61 160.542 1602.44 177.887 1618.07 195.45C1658.41 240.831 1683.59 292.768 1703.68 349.614C1720.6 397.54 1723 436 1725 498.5C1710 596.5 1716.21 577.464 1707.01 617.229C1700.46 645.598 1685.55 675.523 1669.31 699.861C1654.59 724.144 1631.88 748.164 1608.44 764.288C1590.87 777.043 1562.74 788.331 1549.71 805.404C1542.48 805.846 1531.69 805.533 1524.18 805.558L1480.79 805.571C1462 805.404 1459.35 806.721 1457.5 805.571C1473.52 790.833 1490.82 776.57 1504.5 759.579C1510.59 752.11 1516.98 745.923 1522.66 738.076C1528.22 730.361 1534.35 723.117 1538 715C1548.64 691.353 1549.71 679.5 1540.87 656L1535.5 648L1527 644.78H1509H1497.74C1248.28 644.783 1033.65 641.558 731.702 641.527L522.398 641.574C494.867 641.589 449.395 643.945 423.727 639.419C377.435 631.258 352.249 567.422 365.263 525.189C388.488 449.809 441.489 461.05 505.125 461.053L628.585 461.055L1002.77 461.071L1212.86 461.067L1275.65 461.026C1345.64 461.009 1411.45 464.374 1480.15 464.35H1493.5C1513.83 464.629 1518.5 464.35 1534.94 450.301C1542.71 437.824 1548.64 431.644 1548.8 417.061C1548.8 404.5 1546.52 399.276 1540.87 384.573C1530.15 356.692 1509.89 323.51 1486.95 304.092C1474.3 293.377 1459.5 271 1432.6 269.5L1409 267.51H1399.5H1360.5H1287.5C1245 267.51 1287.57 267.541 1245 267.51L1139.14 267.451L801.841 267.458L559.001 267.467L490.258 267.498C475.088 267.494 458.242 268.31 442.987 265.817C407.273 259.981 383.072 233.759 369.812 200.457C345.902 140.406 378.505 54.6079 448.645 47.2165C466.782 45.3053 492.7 46.7444 511.902 46.7424L628.517 46.7488L992.598 46.7924L1209.91 46.7906L1270.87 46.7268C1306.17 46.7891 1343.55 47.8641 1378.5 53.5Z"/><path fill="#00404A" d="M142.3 54.0308C199.121 45.7984 248.054 98.6086 256.105 150.829C259.681 174.016 258.661 197.564 258.663 220.963L258.669 321.428L258.675 697.624L258.656 1337.11L258.666 1540.86C258.695 1576.6 259.275 1613.61 258.182 1649.21C257.487 1671.79 248.269 1699.42 235.161 1717.82C216.953 1743.4 195.705 1757.6 164.956 1763.22C102.749 1770.83 55.1493 1719.42 47.5986 1661.05C44.7578 1639.09 45.9569 1613.67 45.9555 1591.38L45.9501 1472.18L45.947 1056.69L45.9656 455.135L45.9379 266.272C45.9086 237.741 44.4229 192.257 46.55 165.803C48.3413 140.341 57.3538 115.917 72.5311 95.3942C90.3907 71.7014 113.057 58.174 142.3 54.0308Z"/><path fill="#00404A" d="M1549.71 805.404L1553 801.5C1553 801.5 1548.13 807.207 1569.81 811.854C1591.5 816.5 1744.16 851 1812.86 935.427C1847.54 978.041 1882.08 1015.63 1905.7 1066.09C1918.21 1092.79 1929 1123.32 1939.16 1151.08C1963.39 1217.43 1961.11 1296.89 1951.43 1364.27C1945.52 1404.33 1942.55 1446.05 1927.18 1483.92C1911.02 1523.71 1892.08 1560.95 1865.92 1595.17C1849.39 1614.98 1833.14 1634 1816.09 1653.23C1786.85 1686.21 1733.68 1716.7 1691.56 1732.12C1644.38 1748.83 1544.63 1776.99 1494.1 1759.17C1486.99 1744.18 1492.47 1657.52 1492.25 1635.99C1492.19 1629.79 1506.69 1613.18 1511.47 1607.75C1540.7 1606.68 1574.1 1603.77 1601.68 1593.37C1632.87 1581.66 1661.3 1566.14 1687.48 1546.05C1731.63 1512.18 1764.21 1463.5 1783.26 1410.95C1791.62 1387.87 1800 1358.96 1801.1 1334.25C1802.33 1308.11 1801.71 1280.97 1801.53 1254.72C1801.32 1231.17 1786.89 1179.45 1775.96 1158.43C1765.22 1137.73 1753.36 1112.28 1740.72 1093.03C1734.57 1083.64 1721.21 1070.29 1714.04 1060.93C1709.56 1055.09 1699.89 1044.41 1694.7 1039.45C1685.35 1030.51 1669.94 1019.09 1658.85 1012.11C1641.38 1001.13 1623.03 989.67 1604.22 981.155C1587.72 973.688 1568.3 969.819 1550.54 965.679C1550.54 965.679 1381 967 1368.5 965C1356 963 1351.5 955.5 1351.5 955.5C1347.35 945 1347.61 937 1347.61 926.699C1347.75 905.091 1347.36 882.785 1347.35 861.151C1347.34 836.342 1340.13 818.123 1369.06 811.812C1398 805.5 1417 805.5 1417 805.5C1417 805.5 1502.5 805.404 1549.71 805.404Z"/><path fill="#007481" d="M1589.5 1149.32C1592.57 1149.29 1599.71 1149.42 1606 1149.32C1622.23 1149.06 1644.1 1150.28 1659.76 1165.61C1678.79 1184.09 1689.52 1209.49 1689.51 1236.02C1689.6 1275.35 1665.32 1315.9 1624.28 1322.29C1615.44 1323.67 1602.87 1323.14 1593.74 1323.15L1546.34 1323.16L1386.34 1323.14L845.215 1323.13L661.965 1323.18L608.407 1323.17C596.382 1323.17 583.145 1323.73 571.426 1322.11C524.484 1315.66 499.987 1264.47 506.942 1221.07C512.742 1184.88 538.347 1151.75 576.807 1149.67C595.031 1148.69 613.612 1149.24 631.735 1149.25L735.368 1149.32H1142.33L1277.48 1149.31C1299.79 1149.31 1322.3 1149.41 1344.63 1149.22C1425.69 1148.71 1502.5 1150.09 1589.5 1149.32Z"/><path fill="#007481" d="M1407.71 1493.79C1430.93 1515.23 1436.11 1532.44 1436.59 1563.66C1436.99 1590.52 1428.38 1610.8 1410.06 1630.46C1402.91 1638.27 1382.77 1649.08 1372.77 1649.66C1347.78 1651.09 1319.43 1650.44 1294.23 1650.42L1134.4 1650.41L592.285 1650.43C563.672 1650.63 544.959 1646.36 525.98 1622.99C510.025 1603.34 503.682 1577.24 506.357 1552.31C510.391 1514.75 537.884 1478.65 577.82 1476.99C596.27 1476.18 614.979 1476.56 633.525 1476.57L737.829 1476.64L1144.92 1476.65L1278.42 1476.64C1300.53 1476.64 1322.9 1476.74 1345.02 1476.54C1368.41 1476.34 1388.54 1476.08 1407.71 1493.79Z"/><path fill="#007481" d="M575.77 808.859C582.945 808.086 600.177 808.499 607.776 808.513L666.605 808.588L864.074 808.578L1090.63 808.528L1161.35 808.518C1172.2 808.52 1192.7 807.446 1202.72 809.064C1292.35 823.523 1292.86 968.871 1200.42 982.102C1157.57 983.703 1106.32 982.346 1062.89 982.346L797.887 982.375L645.549 982.385C621.846 982.375 595.941 982.854 572.263 981.78C559.787 980.198 547.701 974.462 538.139 966.931C483.064 923.554 500.389 816.947 575.77 808.859Z"/></svg>"""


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
select:focus, input:focus, button:focus-visible { outline:2px solid var(--sgh); outline-offset:1px }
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
.browser { list-style:none; padding:0; margin:.4rem 0 .2rem; font-size:.9rem;
            max-height:230px; overflow:auto }
.browser li { margin:.1rem 0 }
.browser a { display:inline-flex; align-items:center; gap:.4rem }
.browser svg { width:1em; height:1em; color:var(--gray600); flex:none }
.browser .count { color:var(--gray600); font-size:.82rem; margin-left:.5rem }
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
/* The footer triggers (feedback, license/source): plain buttons that read as
   footer text -- reset the button chrome, underline, inherit colour. */
.footer-link { background:none; border:0; padding:0; font:inherit; color:inherit;
               text-decoration:underline; cursor:pointer }
/* Feedback modal (#mfeedback): each way to reach us is a prominent action link
   with its one-line note underneath. */
.fb-option { margin:1rem 0 0 }
.fb-link { font-weight:600; font-size:1.05rem }
.fb-option .fineprint { margin-top:.15rem }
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
/* Step-1 folder controls: „Browse…" (native dialog) is the primary way to change
   the folder, so it is filled; „Change" (the in-page picker) is the quiet fallback. */
button.edit.accent { background:var(--sgh); color:#fff }
button.edit.accent:hover { background:var(--sgh-medium); border-color:var(--sgh-medium) }
button.edit.quiet { color:var(--gray600); border-color:var(--gray200) }
button.edit.icon svg { margin-right:0 }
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

# „How it works" step strip — SHARED by both builds (desktop inlines STYLE, the
# www stylesheet is STYLE + WEB_STYLE), so the numbered flow reads identically on
# each. A REAL ordered list (a screen reader announces N steps), laid out as a
# two-column grid in DOM order (grid-auto-flow:row, no CSS `order`), collapsing to
# one column on a narrow viewport. The visible number is a teal badge fed by a CSS
# counter on the <ol>, so server.py's _hiw_steps emits byte-identical structure for
# both builds and the ordinal a reader hears is the list's own, not a hand-written
# glyph. Badge colour is the full --sgh on #fff (same pair as span.step, AA-safe),
# never a light teal.
STYLE += """
.hiw-steps { list-style:none; display:grid; grid-template-columns:1fr 1fr;
             grid-template-rows:auto auto; grid-auto-flow:column;
             gap:.9rem 1.4rem; counter-reset:hiw;
             margin:.5rem 0 .3rem; padding:0 }
.hiw-steps li { counter-increment:hiw; display:flex; gap:.6rem;
                align-items:flex-start; margin:0 }
.hiw-num { flex:none; width:1.6rem; height:1.6rem; border-radius:50%;
           background:var(--sgh); color:#fff; font-size:.85rem; font-weight:600;
           display:flex; align-items:center; justify-content:center }
.hiw-num::before { content:counter(hiw) }
.hiw-steps li strong { display:block }
.hiw-b { display:block; color:var(--gray600); font-size:.92rem; margin-top:.15rem }
@media (max-width:640px) { .hiw-steps { grid-template-columns:1fr;
             grid-template-rows:none; grid-auto-flow:row } }
"""

# Style for the two buttons in the finished-bibliography card.
STYLE += """
/* Buttons on their own line, centered in the card. With „space-between” they
   sat under the file name at the left edge after wrapping. `flex-wrap` lets whole
   buttons drop to a second line in a narrow window instead of shrinking below
   their content width and breaking the label mid-word. */
.two-buttons { display:flex; gap:.5rem; flex:1 1 100%;
              justify-content:center; flex-wrap:wrap }
/* `flex:none` mirrors `a.download` (the „Download” link): without it the button
   is a shrinkable flex item and its label wraps when the row runs narrow. */
button.download { background:#fff; color:var(--sgh); cursor:pointer;
                 flex:none; white-space:nowrap }
button.download:hover { background:var(--sgh); color:#fff }
/* Icon-only secondary actions in the result card (download / open-in-Explorer):
   same bordered .download family, but square and label-less -- the phrase lives
   in title + aria-label. Only elements with BOTH classes match, so the www card's
   labelled download links (.download, no .icon) stay exactly as they are. */
.download.icon { padding:.4rem .55rem }
.download.icon svg { margin-right:0 }
/* The file name in the card / notes footnote is clickable on the desktop build
   (0.52 F2): a bare button styled to read exactly like the surrounding <code>, so
   www (plain <code>) and desktop look identical — only desktop opens the file on
   click, hinted by a hover underline and a native title tooltip. */
button.filename-open { font:inherit; font-size:.9em; background:var(--gray100);
    border:0; padding:.08rem .3rem; border-radius:3px; color:inherit;
    cursor:pointer; font-family:ui-monospace,SFMono-Regular,Menlo,monospace }
button.filename-open:hover { text-decoration:underline }
"""

# On-page listing preview — shared by both builds since 0.52 F1. It used to live
# in WEB_STYLE (browser-only), but the desktop result now renders the same preview
# server-side (server.py, from preview._listing_html), so the card look, its indent
# and the collapsible „show the rest” toggle all belong in the shared STYLE. No
# WEB_STYLE-only token is used here (only STYLE's --gray200 / --sgh-dark), so the
# move is self-contained; the toggle reuses the very idiom the notes table uses
# (`#all-notes:not(:checked) ~ table tr.rest`), keyed on its own checkbox.
STYLE += """
/* The preview sits below the finished-file card, indented like it (and like the
   step effects), so the whole result region lines up under the step labels. */
#preview-wrap { margin-left:calc(1.6rem + .8rem) }
.preview { background:#fff; border:1px solid var(--gray200); border-radius:8px;
           padding:1rem 1.2rem; overflow-x:hidden }
.preview h3 { color:var(--sgh-dark) }
/* Long unbreakable tokens (a bare URL with no spaces) must fold inside the card
   instead of overflowing it (U15); normal text still wraps at spaces. */
.preview ol.listing li { overflow-wrap:anywhere }
/* Collapsible preview: the same CSS-only toggle the notes table uses, keyed on
   its own checkbox. The listing (entries past the cutoff carry .rest from
   preview._listing_html) is wrapped with #all-entries + a „show the rest” label;
   no script. `label.more` / `.when-collapsed` / `.when-expanded` are shared chrome. */
.preview-collapse > input { display:none }
#all-entries:not(:checked) ~ ol.rest { display:none }
#all-entries:checked ~ label .when-collapsed,
#all-entries:not(:checked) ~ label .when-expanded { display:none }
.preview-collapse label.more { margin-top:.6rem }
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
/* Result region alignment (www only): the finished-file message and the on-page
   preview sit BELOW the step list, outside `.step-content`, so they miss the
   indent the steps carry. `#result` already inherits it from `.busy`; give the
   message and the preview the same `calc(1.6rem + .8rem)` so the whole result
   region lines up under the step labels, like „Stan danych” does. Desktop needs
   no counterpart: its work block is a single `.busy` (already indented) with no
   `#gen-message`. (`#preview-wrap` carries the same indent, but its rule now
   lives in the shared STYLE: the desktop result serves the preview server-side
   too since 0.52 F1, so the alignment must hold on both builds.) */
#gen-message { margin-left:calc(1.6rem + .8rem) }
/* Validator notes: the base table look (header, zebra rows) comes from STYLE's
   shared table/th/td; only the per-row error/warning tint is www-specific. */
table.notes tr.error td { background:var(--error-bg) }
table.notes tr.warning td { background:var(--warning-bg) }
table.notes td:first-child { width:4rem; text-align:right; color:var(--gray600) }
.lead { color:var(--gray600) }
/* Offline-download CTA (www only): a prominent banner at the top of the page and
   an identical fallback callout inside „how it works". Both carry the SAME copy
   (server._dl_cta_pieces) so they never drift; the callout stays `hidden` until
   the banner is dismissed. The desktop exe IS the offline app, so neither ships
   there. Teal-accent card in the app's own visual language (like `.panel`). */
.dl-banner { display:flex; align-items:center; gap:.6rem 1rem; flex-wrap:wrap;
             border:1px solid var(--sgh-light); border-left:4px solid var(--sgh);
             border-radius:6px; background:var(--sgh-bg);
             padding:.7rem .9rem; margin:1rem 0 }
.dl-banner-text { flex:1 1 16rem; display:flex; flex-direction:column;
                  gap:.15rem; font-size:.9rem }
.dl-banner-text strong { color:var(--sgh-dark) }
.dl-banner-text span { color:var(--gray600) }
a.dl-banner-btn { flex:none; display:inline-block; padding:.45rem 1rem;
                  background:var(--sgh); color:#fff; border-radius:4px;
                  text-decoration:none; white-space:nowrap }
a.dl-banner-btn:hover { background:var(--sgh-medium); color:#fff }
.dl-banner-close { flex:none; background:none; border:0; padding:.1rem .35rem;
                   color:var(--gray600); font-size:1.3rem; line-height:1;
                   cursor:pointer }
.dl-banner-close:hover { color:var(--error); background:none }
/* The fallback callout inside „how it works": same copy, no dismiss control,
   stacked so it sits naturally at the end of the card. */
.dl-callout { display:flex; flex-direction:column; align-items:flex-start;
              gap:.4rem; border-top:1px solid var(--gray200);
              margin:.7rem 0 0; padding:.7rem 0 0; font-size:.9rem }
.dl-callout strong { color:var(--sgh-dark) }
.dl-callout span { color:var(--gray600) }
"""
