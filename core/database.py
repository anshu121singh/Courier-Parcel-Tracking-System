from pathlib import Path
import sqlite3

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
DATABASE_PATH = DATA_DIR / "courierx.db"


def get_connection():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def initialize_database():
    connection = get_connection()
    try:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS branches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                branch_code TEXT NOT NULL UNIQUE,
                branch_name TEXT NOT NULL,
                city TEXT NOT NULL,
                state TEXT NOT NULL,
                address TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS agents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                phone TEXT DEFAULT '',
                branch_id INTEGER,
                status TEXT NOT NULL DEFAULT 'Active',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (branch_id) REFERENCES branches(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                full_name TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'Staff',
                status TEXT NOT NULL DEFAULT 'Active',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                last_login TEXT
            );

            CREATE TABLE IF NOT EXISTS parcels (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tracking_id TEXT NOT NULL UNIQUE,
                sender_name TEXT NOT NULL,
                sender_phone TEXT NOT NULL,
                sender_address TEXT NOT NULL,
                receiver_name TEXT NOT NULL,
                receiver_phone TEXT NOT NULL,
                receiver_address TEXT NOT NULL,
                parcel_type TEXT NOT NULL,
                weight REAL NOT NULL,
                shipping_charge REAL NOT NULL DEFAULT 0,
                booking_branch_id INTEGER,
                destination_branch_id INTEGER,
                current_branch_id INTEGER,
                status TEXT NOT NULL DEFAULT 'Booked',
                expected_delivery_date TEXT,
                notes TEXT DEFAULT '',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                agent_id INTEGER,
                FOREIGN KEY (booking_branch_id) REFERENCES branches(id),
                FOREIGN KEY (destination_branch_id) REFERENCES branches(id),
                FOREIGN KEY (current_branch_id) REFERENCES branches(id),
                FOREIGN KEY (agent_id) REFERENCES agents(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS parcel_tracking (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                parcel_id INTEGER NOT NULL,
                status TEXT NOT NULL,
                location TEXT DEFAULT '',
                description TEXT DEFAULT '',
                updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (parcel_id) REFERENCES parcels(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS audit_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                username TEXT DEFAULT '',
                action TEXT NOT NULL,
                entity_type TEXT DEFAULT '',
                entity_id INTEGER,
                details TEXT DEFAULT '',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE SET NULL
            );

            CREATE INDEX IF NOT EXISTS idx_parcels_tracking_id ON parcels(tracking_id);
            CREATE INDEX IF NOT EXISTS idx_parcels_status ON parcels(status);
            CREATE INDEX IF NOT EXISTS idx_tracking_parcel_id ON parcel_tracking(parcel_id);
            CREATE INDEX IF NOT EXISTS idx_parcels_updated_at ON parcels(updated_at);
            CREATE INDEX IF NOT EXISTS idx_audit_logs_created_at ON audit_logs(created_at);
            CREATE INDEX IF NOT EXISTS idx_audit_logs_user_id ON audit_logs(user_id);
            """
        )
        columns = {row["name"] for row in connection.execute("PRAGMA table_info(parcels)").fetchall()}
        if "agent_id" not in columns:
            connection.execute("ALTER TABLE parcels ADD COLUMN agent_id INTEGER")
        connection.execute("CREATE INDEX IF NOT EXISTS idx_parcels_agent_id ON parcels(agent_id)")
        connection.commit()
    finally:
        connection.close()
