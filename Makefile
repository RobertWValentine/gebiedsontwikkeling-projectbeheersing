PY ?= python3

.PHONY: sjablonen test

sjablonen:
	cd sjablonen && $(PY) maak_risicodossier.py && $(PY) maak_rapportages.py && $(PY) maak_projectdocumenten.py

test:
	$(PY) -m unittest discover -s tests -v
