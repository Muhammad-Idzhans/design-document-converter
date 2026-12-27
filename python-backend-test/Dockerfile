# Use a lightweight Python 3.11 Linux image
FROM python:3.11-slim

# Prevent Python from writing pyc files to disc and buffering stdout
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

# Tell Debian not to prompt for user input during installation
ENV DEBIAN_FRONTEND=noninteractive

# CRITICAL for LibreOffice in Docker: Ensure it has a writable home directory
ENV HOME=/tmp

WORKDIR /app

# Install Pandoc, LibreOffice and fonts. This image is public, so it contains only fonts that may be redistributed:
# Liberation has the letter widths of Arial, Times New Roman and Courier New.
RUN apt-get update \
    && apt-get install -y \
        pandoc \
        libreoffice \
        fonts-liberation \
        fontconfig \
    && fc-cache -f -v \
    && rm -rf /var/lib/apt/lists/*

# Stands in for Segoe UI, with the same letter widths and line height (see fonts/LICENSE.txt)
COPY fonts/ /usr/share/fonts/truetype/custom/
COPY fonts/local.conf /etc/fonts/local.conf
RUN fc-cache -f -v


# Copy and install Python dependencies
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

# Copy the rest of your application code (app.py, template, etc.)
COPY . /app

# Shown by /api/health, to check which image is running
ARG APP_VERSION=local
ENV APP_VERSION=$APP_VERSION

# Expose the port FastAPI will run on
EXPOSE 8000

# Start FastAPI using Uvicorn
# IMPORTANT: If your Python file is named main.py instead of app.py, change "app:app" to "main:app"
# Keep idle connections longer than Azure's limit of about 230 seconds, so that Azure's proxy never reuses one that is closing.
# Uvicorn's own limit of 5 seconds equals the interval of the status checks: some of them got error 502.
CMD ["uvicorn", "app_test:app", "--host", "0.0.0.0", "--port", "8000", "--workers", "1", "--timeout-keep-alive", "240"]