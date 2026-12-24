# The sandbox's computer: Python with data, PDF, finance and Office libraries, baked in at build time.
# There is no package manager at run time and no network apart from the egress proxy's allowlist.
FROM python:3.13-slim
COPY requirements.txt /tmp/requirements.txt
RUN pip install --no-cache-dir --only-binary=:all: -r /tmp/requirements.txt \
 && rm /tmp/requirements.txt \
 && python -m pip uninstall -y pip setuptools wheel || true
RUN useradd --uid 10001 --create-home --shell /bin/sh sandbox \
 && mkdir /work && chown 10001:10001 /work
ENV PYTHONDONTWRITEBYTECODE=1 MPLBACKEND=Agg HOME=/work
USER 10001
WORKDIR /work
CMD ["sleep", "infinity"]
