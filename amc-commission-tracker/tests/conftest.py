"""Tests run against a real PostgreSQL (constraints and views are part of what is tested).

    export TEST_DATABASE_URL=postgresql://postgres:postgres@localhost:5432/cms_test
    pytest -q

The test database is dropped and recreated for each run.
"""
import os

import psycopg
import pytest

TEST_URL = os.environ.get("TEST_DATABASE_URL")
if not TEST_URL:
    pytest.skip("TEST_DATABASE_URL not set", allow_module_level=True)
os.environ["DATABASE_URL"] = TEST_URL        # read when commission_app is imported

KEYS = {"admin": "test-admin-key", "editor": "test-editor-key", "viewer": "test-viewer-key"}


def _recreate():
    info = psycopg.conninfo.conninfo_to_dict(TEST_URL)
    name = info.pop("dbname")
    with psycopg.connect(psycopg.conninfo.make_conninfo(**info, dbname="postgres"), autocommit=True) as c:
        c.execute(f'DROP DATABASE IF EXISTS "{name}" WITH (FORCE)')
        c.execute(f'CREATE DATABASE "{name}"')


@pytest.fixture(scope="session")
def cms():
    _recreate()
    import commission_app
    commission_app.init_db(seed=True, admin=None, email=None)
    with commission_app.connect() as c:
        for role, key in KEYS.items():
            c.execute("INSERT INTO app_user (name, role, api_key_hash) VALUES (%s,%s,%s)",
                      (f"Test {role}", role, commission_app.hash_key(key)))
        c.commit()
    return commission_app


@pytest.fixture(scope="session")
def client(cms):
    from fastapi.testclient import TestClient
    with TestClient(cms.app) as c:
        yield c


def h(role="editor"):
    return {"X-API-Key": KEYS[role]}
