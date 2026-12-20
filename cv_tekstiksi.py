#!/usr/bin/env python3
"""Muuntaa CV:n (PDF) tekstiksi, jonka voit liittää GitHubin CV_TEXT-salaisuuteen.

Aja omalla koneellasi:  python cv_tekstiksi.py oma_cv.pdf
Teksti tulostuu ruudulle. Mitään ei tallenneta tiedostoon.
"""
import sys
from pypdf import PdfReader

if len(sys.argv) != 2:
    sys.exit("Käyttö: python cv_tekstiksi.py oma_cv.pdf")
print("\n".join((s.extract_text() or "") for s in PdfReader(sys.argv[1]).pages).strip())
