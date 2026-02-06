ARG PHP_VERSION=8.4-apache-bookworm
FROM php:${PHP_VERSION}

LABEL hub="rgpd-generator"

ARG HOST_UID
ENV HOST_UID=$HOST_UID
ARG HOST_GID

RUN apt-get update && apt-get install -y \
    libpq-dev \
    libzip-dev \
    libpng-dev \
    libjpeg-dev \
    libfreetype6-dev \
    unzip \
    netcat-openbsd \
    && docker-php-ext-configure gd --with-freetype --with-jpeg \
    && docker-php-ext-install pdo pdo_pgsql pgsql pdo_mysql zip gd \
    && apt-get clean && rm -rf /var/lib/apt/lists/*

COPY --from=composer:latest /usr/bin/composer /usr/bin/composer

WORKDIR /var/www/html

RUN composer init --no-interaction --name="rgpd/generator" \
    && composer require phpoffice/phpspreadsheet --no-interaction

RUN echo "memory_limit = 256M" > /usr/local/etc/php/conf.d/memory.ini
RUN chown -R www-data:www-data /var/www/html
RUN groupmod -g ${HOST_GID} www-data && usermod -u ${HOST_UID} -g ${HOST_GID} www-data

COPY ./php/files/init.sh /opt/init.sh
RUN mkdir -p /var/www/html/outputs && \
    chmod +x /opt/init.sh && \
    chown -R www-data:www-data /var/www/html && \
    chown -R www-data:www-data /var/www/html/outputs

USER www-data

ENTRYPOINT ["/opt/init.sh"]
CMD ["apache2-foreground"]
