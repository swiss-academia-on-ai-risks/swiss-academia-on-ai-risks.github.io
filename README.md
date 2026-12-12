# swiss-academia-on-ai-risks.github.io

Served at https://swiss-academia-on-ai-risks.github.io/

- Signing form (Tally): https://tally.so/r/Gez9Wj – opens as a pop-up from the "Sign the letter" button
- `signing/` – Apps Script for the magic-link confirmation email (setup in `signing/README.md`)
- `index.html` – the open letter page (style modelled on ai-security-letter.org)
- `statement.pdf` – downloadable PDF
- `pdf-source.html` – source for the PDF. Regenerate with:

```
google-chrome --headless --no-pdf-header-footer --print-to-pdf=statement.pdf "file://$PWD/pdf-source.html"
```
