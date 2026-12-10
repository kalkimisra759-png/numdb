FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY app.py build_db.py ./
COPY templates ./templates
# The searchable database is not stored in git (it is a build artifact):
#   python build_db.py --source data.csv --out numdb.duckdb
# and mount/copy numdb.duckdb next to app.py (or set NUMDB_DB).
ENV NUMDB_DB=/app/numdb.duckdb
EXPOSE 8000
CMD ["python", "app.py"]
