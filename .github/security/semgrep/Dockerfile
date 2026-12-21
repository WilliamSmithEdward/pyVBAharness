# Semgrep for .github/workflows/security.yml, pinned by digest;
# update-images.yml proposes version and digest bumps. Run from its image rather than pip,
# because its dependency tree is large enough that a hash-locked install
# would be most of the maintenance.
#
# The rulesets it applies (p/python and the rest) are fetched from the
# Semgrep registry on each run and are not pinned; the report names them.
FROM semgrep/semgrep:1.189.0@sha256:2408c330d17e5454690bb878ecbe48161ca20dca131c763128f0dc4b01e27d40
