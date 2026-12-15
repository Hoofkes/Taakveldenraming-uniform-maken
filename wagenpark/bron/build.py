# Bouwt Wagenpark_beheer.html uit de bronbestanden in deze map.
# Nodig: jspdf 2.5.1 en jspdf-autotable 3.8.2 (npm pack jspdf@2.5.1 jspdf-autotable@3.8.2, uitpakken in ./npm, map per pakket).
# Startgegevens: python3 -I convert.py data.json > startdata.json
# Gebruik: python3 build.py ../Wagenpark_beheer.html
import sys, os
d = os.path.dirname(os.path.abspath(__file__)) + '/'
h = open(d + 'app.html').read()
data = open(d + 'startdata.json').read().replace('</', '<\\/')
jsp = open(d + 'npm/jspdf-2.5.1/package/dist/jspdf.umd.min.js').read()
at = open(d + 'npm/jspdf-autotable-3.8.2/package/dist/jspdf.plugin.autotable.min.js').read()
h = h.replace('/*CSS*/', open(d + 'app.css').read()).replace('/*DATA*/', data).replace('/*JS*/', open(d + 'app.js').read())
h = h.replace('/*JSPDF*/', jsp).replace('/*AUTOTABLE*/', at)
open(sys.argv[1], 'w').write(h)
