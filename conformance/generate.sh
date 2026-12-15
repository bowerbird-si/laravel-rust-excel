#!/usr/bin/env sh
# Regenerates conformance/fixtures from openspout/openspout v5.16.0 and
# rap2hpoutre/fast-excel v5.18.0. Run through `scripts/kit parity regenerate`,
# which uses the PHP image pinned in parity.toml.
set -eu
BASE="$(CDPATH= cd -- "$(dirname "$0")" && pwd)"
cd "$BASE/php-openspout"
composer install --no-interaction --no-progress --quiet
php generate.php
cd "$BASE/php"
composer install --no-interaction --no-progress --quiet
php generate.php
