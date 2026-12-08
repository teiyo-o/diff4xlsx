FROM python:3.12-slim AS base
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 PIP_NO_CACHE_DIR=1 PIP_ROOT_USER_ACTION=ignore
WORKDIR /app
COPY pyproject.toml README.md ./
COPY src ./src
RUN pip install .

# Only built with: docker build --target test .
FROM base AS test
COPY samples ./samples
COPY tests ./tests
COPY addin ./addin
RUN pip install ".[dev]" && pytest -q -p no:cacheprovider

FROM base
USER 1000:1000
# The folder with the Excel files is mounted here
WORKDIR /files
ENTRYPOINT ["diff4xlsx"]
CMD ["--help"]
