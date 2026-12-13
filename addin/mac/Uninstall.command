#!/bin/bash
set -eu
exec "$(dirname "$0")/Install.command" --uninstall
