.PHONY: install-local test

install-local:
	install -d $(HOME)/.local/bin
	 printf '#!/bin/sh\nexec python3 "$(CURDIR)/docx_meta.py" "$$@"\n' > $(HOME)/.local/bin/docx-meta
	chmod +x $(HOME)/.local/bin/docx-meta

test:
	python3 -B -m unittest -v tests.test_cli
