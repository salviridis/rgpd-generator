# 🛡️ GDPR Registry Generator

Automated tool for generating GDPR-compliant processing activity registry.

This tool analyzes your database structure and automatically generates a formatted Excel file containing:

- Complete inventory of tables and columns
- Data categories (personal, sensitive, technical, etc.)
- Risk assessment system with color coding
- Explanatory legend sheet
- Dropdown lists to facilitate data entry

## 📋 Prerequisites

- **Docker** (version 20.10+)
- **Docker Compose** (version 2.0+)
- **Make**
- Access to your production database (PostgreSQL or MySQL)

## 🚀 Installation

### 1. Generate your database structure dump

**⚠️ Important:** Generate **only the structure** (schema) without data for security and performance reasons.

#### For PostgreSQL:

```bash
# Structure only (recommended)
pg_dump -h  -U  -d  \
  --schema-only \
  --no-owner \
  --no-privileges \
  > resources/my_database.sql

# Concrete example
pg_dump -h localhost -U postgres -d production \
  --schema-only \
  --no-owner \
  --no-privileges \
  > resources/production.sql
```

#### For MySQL:

```bash
# Structure only (recommended)
mysqldump -h  -u  -p  \
  --no-data \
  --skip-add-drop-table \
  > resources/my_database.sql

# Concrete example
mysqldump -h localhost -u root -p production \
  --no-data \
  --skip-add-drop-table \
  > resources/production.sql
```

**💡 Tip:** The SQL file name must match your database name (e.g., `production.sql` for a database named `production`).

### 2. Environment configuration

Copy the example file and fill it in:

```bash
cp .env.example .env
```

Edit the `.env` file according to your needs:

```env
# Docker Compose project name (do not modify)
COMPOSE_PROJECT_NAME=rgpd-generator

# PHP version (do not modify)
PHP_VERSION=8.4-apache-trixie

# HTTP port to access the application
HTTP_HOST_PORT=80

# Database engine ('mysql' or 'pgsql' only)
DB_ENGINE=pgsql

# Database engine version
#   - For MySQL: 8.0.42 tested
#   - For PostgreSQL: 16-trixie tested
DB_VERSION=16-trixie

# Database container hostname
# Use 'postgresql' for pgsql or 'mysql' for MySQL
DB_HOST=postgresql

# Database port
# Use 5432 for PostgreSQL or 3306 for MySQL
DB_HOST_PORT=5432

# Your database name
# MUST match the dump file name (e.g., resources/production.sql → production)
DB_DATABASE=production

# Database schema
# For MySQL: same as DB_DATABASE
# For PostgreSQL: schema name (usually 'public')
DB_SCHEMA=public

# Database username
# Recommended default value (you can change it)
DB_USER=postgres

# Database password
# Recommended default value (you can change it)
DB_PASSWORD=toor

# Database tables list containing sensitive values
DB_TABLES="users,customers,doctors,patients"

# Interface language ('fr' or 'en' only)
LANG=en

# Your system user UID (run 'id -u' to get it)
HOST_UID=1000

# Your system user GID (run 'id -g' to get it)
HOST_GID=1000
```

### 3. Descriptions configuration (Optional)

To customize your column descriptions:

```bash
cp app/assets/descriptions.default.json app/assets/descriptions.json
```

Edit `app/assets/descriptions.json` according to your needs:

**Note:** If you don't create this file, the default file will be automatically copied at startup.

### 4. Launch the application

```bash
make launch
```

**⏱️ Startup time:** Wait about 1 minute for containers to start and the database to initialize.

### 5. Access the application

Open your browser at:

```
http://localhost
```

Or if you modified `HTTP_HOST_PORT`:

```
http://localhost:<HTTP_HOST_PORT>
```

## 📦 Usage

1. **Homepage**: You'll see database connection information
2. **Automatic generation**: The Excel registry is automatically generated when the page loads
3. **Download**: Click the "Download registry" button to get the file
4. **Regeneration**: Click "Regenerate" to update the registry after database changes

## 📂 Generated Excel file structure

The Excel file contains two sheets:

### "Registry" Sheet

- **Key**: Unique column identifier
- **Technical name**: Column name in database
- **Label**: Human-readable column description
- **Legal base**: Legal justification to store the data
- **Category**: Data type (dropdown list)
- **Purpose**: Processing purpose
- **Recipient(s)**: Who accesses the data
- **Retention**: Retention period
- **Security**: Applied security measures
- **Risk**: Risk level (0-5 with color code)
- **Manager comment**: Processing manager notes
- **DPO comment**: Data Protection Officer notes

### "Legend" Sheet

Contains all descriptions needed to understand your registry according to your `app/assets/descriptions.json` file.

## 🔄 Update workflow

When you modify your database schema:

1. Generate a new structure dump
2. Replace the file in `resources/`
3. Restart the application: `make launch`
4. Click "Regenerate" in the interface

**✨ Data preservation**: Existing columns retain their information (category, risk, comments). Only new columns are
added with empty values.

## 🛠️ Available Make commands

```bash
make launch      # Start the application
make stop        # Stop containers
make restart     # Restart containers
make logs        # Display logs
make clean       # Remove containers and volumes
```

## 🐛 Troubleshooting

### Page doesn't load

- Check that Docker is running: `docker ps`
- Wait 1-2 minutes after `make launch`
- Check logs: `make logs`

### Database connection error

- Verify that the SQL file name matches `DB_DATABASE` in `.env`
- Check `DB_ENGINE`, `DB_HOST`, `DB_HOST_PORT` parameters
- Check database container logs

### Excel file is not generated

- Verify that the SQL dump is valid
- Check permissions of `resources/outputs/` folder
- Check PHP logs for errors

### "memory exhausted" error

- Increase PHP memory in `php/Dockerfile`:

```dockerfile
  RUN echo "memory_limit = 512M" > /usr/local/etc/php/conf.d/memory.ini
```

- Rebuild: `make clean && make launch`

## 📝 License

This project is developed by **[Salvidiris](https://github.com/salviridis)**.
