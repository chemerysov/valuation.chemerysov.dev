#!/usr/bin/env bash
# Ships the current commit to production. One command, no arguments.
#
#   git add . && git commit -m "..." && git push
#   ./deploy.sh
#
# It builds on GitHub rather than here, because this machine is arm64 and the
# server is x86_64, and emulating that locally turns a two minute build into
# half an hour. Everything after the build runs from here, which is why no SSH
# key or environment file has to be stored on GitHub.
#
# Deploying stays a thing you do rather than a thing a push does: nothing in
# this repository is triggered by pushing to main.
#
# This file holds only what is particular to this project. The steps themselves
# are shared with the other sites and live in infrastructure/deploy/deploy-lib.sh.

set -euo pipefail

PROJECT="valuation"
# The box it runs on, as named in ~/.ssh/config.
SERVER="eu1"
# Compose names containers <project>-<service>-N, and the service is not called
# the same thing in every repo.
CONTAINER="$PROJECT-web-1"
# nginx, not a Go server, so 80 rather than 8080.
PORT=80
# The apex goes first: it is also the Host header used to test the container.
DOMAINS="valuation.chemerysov.dev"
# Files the server has no other copy of, sent on every deploy.
SEND="docker-compose.yml"

# Whatever this repo can check cheaply and locally, before a build is worth
# starting. The workflow is the real gate and runs its own checks regardless.
preflight() {
	# Types and templates. The build itself is left to the workflow, which
	# asks the image for every file the pages name.
	pnpm check >/dev/null || { pnpm check; return 1; }
	echo "  the site type-checks"

	# A syntax slip in nginx.conf is worth catching before a build is triggered.
	# docker info rather than the command alone: with the daemon stopped, the
	# grep below matches nothing and the deploy ends without a word.
	if docker info >/dev/null 2>&1; then
		docker run --rm -v "$PWD/nginx.conf:/etc/nginx/conf.d/default.conf:ro" \
			nginx:stable-alpine nginx -t 2>&1 |
				# nginx -t drags the whole entrypoint log with it; only the
				# verdict is worth printing.
				grep -E 'syntax is ok|test is successful|emerg' | sed 's/^/  /'
	else
		echo "  docker is not running here, the workflow will start the image instead"
	fi
}

# The site repos are grouped into subdirectories, so infrastructure is no longer
# a sibling of every one of them and cannot be reached by a fixed number of
# `..`. Walk up from this script instead, taking the first infrastructure found.
# This holds wherever a repo is moved to, as long as infrastructure sits at or
# above the level the grouping starts from.
find_deploy_lib() {
	local dir
	dir="$(cd "$(dirname "$0")" && pwd)"
	while [ "$dir" != "/" ]; do
		if [ -f "$dir/infrastructure/deploy/deploy-lib.sh" ]; then
			printf '%s\n' "$dir/infrastructure/deploy/deploy-lib.sh"
			return 0
		fi
		dir="$(dirname "$dir")"
	done
	return 1
}

LIB="${DEPLOY_LIB:-$(find_deploy_lib || true)}"
[ -n "$LIB" ] && [ -f "$LIB" ] || {
	echo "Cannot find the shared deploy steps." >&2
	echo >&2
	echo "They live in the infrastructure repo, which this expects to find as" >&2
	echo "infrastructure/deploy/deploy-lib.sh in this directory or any above it." >&2
	echo "Clone it there, or point DEPLOY_LIB at deploy-lib.sh." >&2
	exit 1
}
# shellcheck source=/dev/null
. "$LIB"

deploy "$@"
