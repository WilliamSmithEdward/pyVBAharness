# ClamAV engine for the malware scan in .github/workflows/malware-scan.yml,
# pinned by digest; update-images.yml proposes version and digest bumps.
#
# The same image every repository uses. Its bundled signatures are not used:
# the scan mounts its own database directory over /var/lib/clamav, and
# freshclam brings it up to date on every run and checks its signatures. The
# run's report records which database versions were used.
FROM clamav/clamav:1.5.5@sha256:46eb6eaa5c37f92e472b9347090a5bb09f6d2ed57a0fce36af0843ddea98eddd
