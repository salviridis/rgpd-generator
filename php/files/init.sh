#!/bin/bash

set -e

composer install

if [ "$DB_ENGINE" = "pgsql" ]; then
  until nc -z postgresql 5432; do
      echo "Attente de $DB_ENGINE..."
      sleep 2
  done
fi

exec "$@"