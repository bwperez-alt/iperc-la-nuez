# IPERC por sede – Grupo La Nuez

Sitio público (GitHub Pages) con la Matriz IPERC **R-SSOMA-P1-F1** filtrada por sede, para consulta por código QR desde el celular, sin iniciar sesión.

- Índice: https://bwperez-alt.github.io/iperc-la-nuez/
- Sedes: `norte`, `san-pedrito`, `chacarilla`, `benavides`, `caminos`, `sur`, `marsano`, `velasco` → `https://bwperez-alt.github.io/iperc-la-nuez/<sede>/`

| Carpeta | Contenido |
|---|---|
| `data/` | Excel vigente de la matriz (nombre fijo) |
| `config/sedes.json` | Sedes, dirección, razones sociales y trabajadores por sede, áreas que no aplican |
| `scripts/build.py` | Excel → páginas, PDF por sede, reporte de validación |
| `scripts/qr.py` | QR (PNG/SVG, corrección H, logo) y carteles A5; escanea cada QR |
| `templates/` | Plantillas HTML |
| `docs/` | Sitio generado |
| `qr/` | QR y carteles para imprimir |

Actualización: ver [GUIA_ACTUALIZACION.md](GUIA_ACTUALIZACION.md). Cada `push` a `data/`, `config/`, `templates/` o `scripts/` regenera y publica el sitio con GitHub Actions.

Uso local:
```bash
pip install -r requirements.txt && python -m playwright install chromium
python scripts/build.py data/R-SSOMA-P1-F1_Matriz_IPERC_Grupo_La_Nuez.xlsx
python scripts/qr.py --version 02 --fecha 16/12/2026
```

Elaborado por GreenPulse SAC (Mg. Pérez Flores, Brandon W.).
