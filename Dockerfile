# Image for the reminders CLI.
# The entrypoint is the installed `reminders` script. Mount a directory that
# contains the config and spreadsheet, then pass the usual arguments:
#   docker run --rm -v "$PWD:/work" reminders send config.ini

FROM python:3.12-slim-bookworm AS build

COPY --from=ghcr.io/astral-sh/uv:0.12.18 /uv /uvx /bin/

ENV UV_COMPILE_BYTECODE=1 \
    UV_LINK_MODE=copy \
    UV_PYTHON_DOWNLOADS=0

WORKDIR /app

# Install third-party dependencies first so source edits reuse this layer.
COPY pyproject.toml uv.lock ./
RUN uv sync --frozen --no-install-project --no-dev

COPY README.md LICENSE ./
COPY reminders ./reminders
RUN uv sync --frozen --no-dev --no-editable

FROM python:3.12-slim-bookworm

COPY --from=build /app/.venv /app/.venv

ENV PATH="/app/.venv/bin:$PATH"

WORKDIR /work

ENTRYPOINT ["reminders"]
