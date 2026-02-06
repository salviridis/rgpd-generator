SHELL := /bin/bash

.PHONY: help launch build down

help: ## Show this help
	@echo "Usage: make <target> [ENV=environment]"
	@echo ""
	@echo "Available targets : "
	@grep -E '^[a-zA-Z_-]+:.*?## .*$$' $(MAKEFILE_LIST) | sort | awk 'BEGIN {FS = ":.*?## "}; {printf "\033[36m%-20s\033[0m %s\n", $$1, $$2}'

launch: ## Launch Docker Compose stack
	@if [ ! -f app/assets/descriptions.json ]; then \
  		cp  app/assets/descriptions.default.json app/assets/descriptions.json; \
	fi
	@$(MAKE) down  --no-print-directory
	@source .env; \
	docker compose up -d php-apache "$${DB_ENGINE}"

build: ## Build Docker Compose stack
	@source .env; \
	docker compose build php-apache "$${DB_ENGINE}" --parallel

down: ## Remove all containers and volumes
	@source .env; \
	docker compose down -v php-apache "$${DB_ENGINE}";
