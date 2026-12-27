from datetime import datetime

from core.database import get_connection


VALID_STATUSES = ("Booked", "In Transit", "Delayed", "Delivered")


def generate_tracking_id():
    """
    Generate the next CourierX tracking ID.
    Example: CRX-2026-000001
    """
    current_year = datetime.now().year

    connection = get_connection()
    try:
        result = connection.execute(
            "SELECT COUNT(*) AS count FROM parcels"
        ).fetchone()
        next_number = result["count"] + 1
    finally:
        connection.close()

    return f"CRX-{current_year}-{next_number:06d}"


def calculate_shipping_charge(weight, parcel_type):
    """
    Calculate shipping charge based on parcel weight and type.
    """
    if weight <= 0:
        return 0

    base_charge = 50

    if weight <= 0.5:
        weight_charge = 0
    elif weight <= 1:
        weight_charge = 30
    elif weight <= 2:
        weight_charge = 70
    elif weight <= 5:
        weight_charge = 150
    else:
        extra_weight = weight - 5
        weight_charge = 150 + (extra_weight * 40)

    type_charge = {
        "Document": 20,
        "Small Parcel": 30,
        "Medium Parcel": 50,
        "Large Parcel": 80,
        "Fragile": 120,
    }.get(parcel_type, 0)

    return round(base_charge + weight_charge + type_charge, 2)


def create_parcel(
    sender_name,
    sender_phone,
    sender_address,
    receiver_name,
    receiver_phone,
    receiver_address,
    parcel_type,
    weight,
    booking_branch_id,
    destination_branch_id,
    expected_delivery_date,
    shipping_charge,
    notes="",
):
    """
    Create a new parcel and its initial tracking record.
    """
    connection = get_connection()
    tracking_id = generate_tracking_id()
    cursor = connection.cursor()

    try:
        cursor.execute(
            """
            INSERT INTO parcels (
                tracking_id,
                sender_name,
                sender_phone,
                sender_address,
                receiver_name,
                receiver_phone,
                receiver_address,
                parcel_type,
                weight,
                shipping_charge,
                booking_branch_id,
                destination_branch_id,
                current_branch_id,
                status,
                expected_delivery_date,
                notes
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                tracking_id,
                sender_name,
                sender_phone,
                sender_address,
                receiver_name,
                receiver_phone,
                receiver_address,
                parcel_type,
                weight,
                shipping_charge,
                booking_branch_id,
                destination_branch_id,
                booking_branch_id,
                "Booked",
                expected_delivery_date,
                notes,
            ),
        )

        parcel_id = cursor.lastrowid

        cursor.execute(
            """
            INSERT INTO parcel_tracking (
                parcel_id,
                status,
                location,
                description
            )
            VALUES (?, ?, ?, ?)
            """,
            (
                parcel_id,
                "Booked",
                "Booking Branch",
                "Parcel successfully booked and registered in CourierX.",
            ),
        )

        connection.commit()
        return tracking_id
    finally:
        connection.close()


def get_branches():
    """
    Return all available branches.
    """
    connection = get_connection()
    try:
        return connection.execute(
            """
            SELECT
                id,
                branch_code,
                branch_name,
                city,
                state,
                address,
                phone
            FROM branches
            ORDER BY branch_name
            """
        ).fetchall()
    finally:
        connection.close()


def create_sample_branches():
    """
    Create initial branches if database has no branches.
    """
    connection = get_connection()
    try:
        count = connection.execute(
            "SELECT COUNT(*) AS count FROM branches"
        ).fetchone()["count"]

        if count == 0:
            branches = [
                (
                    "BR-PAT-001",
                    "Patna Central Hub",
                    "Patna",
                    "Bihar",
                    "Fraser Road, Patna",
                    "0612-4001001",
                ),
                (
                    "BR-DEL-001",
                    "Delhi Main Hub",
                    "New Delhi",
                    "Delhi",
                    "Connaught Place, New Delhi",
                    "011-4001002",
                ),
                (
                    "BR-KOL-001",
                    "Kolkata Hub",
                    "Kolkata",
                    "West Bengal",
                    "Park Street, Kolkata",
                    "033-4001003",
                ),
                (
                    "BR-MUM-001",
                    "Mumbai Central Hub",
                    "Mumbai",
                    "Maharashtra",
                    "Andheri East, Mumbai",
                    "022-4001004",
                ),
                (
                    "BR-BLR-001",
                    "Bangalore Hub",
                    "Bengaluru",
                    "Karnataka",
                    "MG Road, Bengaluru",
                    "080-4001005",
                ),
            ]

            connection.executemany(
                """
                INSERT INTO branches (
                    branch_code,
                    branch_name,
                    city,
                    state,
                    address,
                    phone
                )
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                branches,
            )
            connection.commit()
    finally:
        connection.close()


def get_parcel_by_tracking_id(tracking_id):
    """
    Get parcel details using tracking ID.
    """
    connection = get_connection()
    try:
        return connection.execute(
            """
            SELECT
                p.*,
                b1.branch_name AS booking_branch,
                b2.branch_name AS destination_branch,
                b3.branch_name AS current_branch,
                b1.city AS booking_city,
                b2.city AS destination_city,
                b3.city AS current_city,
                a.name AS agent_name,
                a.phone AS agent_phone,
                a.status AS agent_status
            FROM parcels p
            LEFT JOIN branches b1
                ON p.booking_branch_id = b1.id
            LEFT JOIN branches b2
                ON p.destination_branch_id = b2.id
            LEFT JOIN branches b3
                ON p.current_branch_id = b3.id
            LEFT JOIN agents a
                ON p.agent_id = a.id
            WHERE UPPER(p.tracking_id) = UPPER(?)
            """,
            (tracking_id.strip(),),
        ).fetchone()
    finally:
        connection.close()


def get_tracking_history(parcel_id):
    """
    Return complete tracking history.
    """
    connection = get_connection()
    try:
        return connection.execute(
            """
            SELECT
                status,
                location,
                description,
                updated_at
            FROM parcel_tracking
            WHERE parcel_id = ?
            ORDER BY datetime(updated_at) ASC, id ASC
            """,
            (parcel_id,),
        ).fetchall()
    finally:
        connection.close()


def get_all_parcels(search_text="", status_filter="All", branch_id=None, agent_id=None, start_date=None, end_date=None):
    """Return parcels with optional search, status, branch, agent and date filters."""
    connection = get_connection()
    try:
        query = """
            SELECT
                p.*,
                b1.branch_name AS booking_branch,
                b2.branch_name AS destination_branch,
                b3.branch_name AS current_branch,
                b1.city AS booking_city,
                b2.city AS destination_city,
                b3.city AS current_city,
                a.name AS agent_name,
                a.phone AS agent_phone,
                a.status AS agent_status
            FROM parcels p
            LEFT JOIN branches b1 ON p.booking_branch_id = b1.id
            LEFT JOIN branches b2 ON p.destination_branch_id = b2.id
            LEFT JOIN branches b3 ON p.current_branch_id = b3.id
            LEFT JOIN agents a ON p.agent_id = a.id
            WHERE 1 = 1
        """
        params = []
        search_text = (search_text or "").strip()
        if search_text:
            like = f"%{search_text}%"
            query += """ AND (
                p.tracking_id LIKE ? OR p.sender_name LIKE ? OR p.receiver_name LIKE ?
                OR p.sender_phone LIKE ? OR p.receiver_phone LIKE ?
                OR p.sender_address LIKE ? OR p.receiver_address LIKE ?
            )"""
            params.extend([like] * 7)
        if status_filter and status_filter != "All":
            query += " AND p.status = ?"
            params.append(status_filter)
        if branch_id is not None:
            query += " AND (p.booking_branch_id=? OR p.destination_branch_id=? OR p.current_branch_id=?)"
            params.extend([branch_id, branch_id, branch_id])
        if agent_id is not None:
            query += " AND p.agent_id = ?"
            params.append(agent_id)
        if start_date:
            query += " AND date(p.created_at) >= date(?)"
            params.append(str(start_date))
        if end_date:
            query += " AND date(p.created_at) <= date(?)"
            params.append(str(end_date))
        query += " ORDER BY p.id DESC"
        return connection.execute(query, params).fetchall()
    finally:
        connection.close()


def update_parcel_status(
    parcel_id,
    new_status,
    current_branch_id=None,
    description="",
):
    """
    Update parcel status and automatically append a tracking history record.
    """
    if new_status not in VALID_STATUSES:
        raise ValueError(f"Invalid parcel status: {new_status}")

    connection = get_connection()
    try:
        parcel = connection.execute(
            """
            SELECT
                p.*,
                b.branch_name AS current_branch_name,
                b.city AS current_city,
                destination_branch_id
            FROM parcels p
            LEFT JOIN branches b
                ON p.current_branch_id = b.id
            WHERE p.id = ?
            """,
            (parcel_id,),
        ).fetchone()

        if parcel is None:
            raise ValueError("Parcel not found.")

        if current_branch_id is None:
            current_branch_id = parcel["current_branch_id"]

        if new_status == "Delivered":
            current_branch_id = parcel["destination_branch_id"]

        branch = None
        if current_branch_id is not None:
            branch = connection.execute(
                """
                SELECT branch_name, city
                FROM branches
                WHERE id = ?
                """,
                (current_branch_id,),
            ).fetchone()

        location = (
            f"{branch['branch_name']} • {branch['city']}"
            if branch
            else "CourierX Network"
        )

        default_descriptions = {
            "Booked": "Parcel booking confirmed.",
            "In Transit": "Parcel is in transit through the CourierX network.",
            "Delayed": "Parcel delivery has been delayed and requires attention.",
            "Delivered": "Parcel successfully delivered to the destination.",
        }

        final_description = description.strip() or default_descriptions[new_status]

        connection.execute(
            """
            UPDATE parcels
            SET
                status = ?,
                current_branch_id = ?,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (new_status, current_branch_id, parcel_id),
        )

        connection.execute(
            """
            INSERT INTO parcel_tracking (
                parcel_id,
                status,
                location,
                description
            )
            VALUES (?, ?, ?, ?)
            """,
            (parcel_id, new_status, location, final_description),
        )

        connection.commit()

        return {
            "tracking_id": parcel["tracking_id"],
            "status": new_status,
            "location": location,
            "description": final_description,
        }
    finally:
        connection.close()

# =========================================================
# COURIERX MANAGEMENT EXTENSIONS
# =========================================================
import hashlib
import secrets


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 120000).hex()
    return f"{salt}${digest}"


def verify_password(password, stored_hash):
    try:
        salt, digest = stored_hash.split("$", 1)
        candidate = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 120000).hex()
        return secrets.compare_digest(candidate, digest)
    except (ValueError, AttributeError):
        return False


def create_default_admin():
    connection = get_connection()
    try:
        if connection.execute("SELECT id FROM users WHERE username='admin'").fetchone() is None:
            connection.execute(
                "INSERT INTO users(username,password_hash,full_name,role,status) VALUES(?,?,?,?,?)",
                ("admin", hash_password("admin123"), "System Administrator", "Admin", "Active"),
            )
            connection.commit()
    finally:
        connection.close()


def authenticate_user(username, password):
    connection = get_connection()
    try:
        user = connection.execute(
            "SELECT id,username,password_hash,full_name,role,status FROM users WHERE username=?",
            (username.strip(),),
        ).fetchone()
        if not user or user["status"] != "Active" or not verify_password(password, user["password_hash"]):
            return None
        connection.execute("UPDATE users SET last_login=CURRENT_TIMESTAMP WHERE id=?", (user["id"],))
        connection.commit()
        return dict(user) | {"password_hash": None}
    finally:
        connection.close()


def get_users(include_password_hash=False):
    """Return application users for the admin user-management screen."""
    connection = get_connection()
    try:
        fields = "id, username, full_name, role, status, created_at, last_login"
        if include_password_hash:
            fields = "id, username, password_hash, full_name, role, status, created_at, last_login"
        return connection.execute(
            f"SELECT {fields} FROM users ORDER BY id ASC"
        ).fetchall()
    finally:
        connection.close()


def add_user(username, password, full_name, role="Staff", status="Active"):
    """Create a user account with a securely hashed password."""
    username = username.strip()
    full_name = full_name.strip()
    role = role.strip() or "Staff"
    status = status.strip() or "Active"
    if len(username) < 3 or len(username) > 30:
        raise ValueError("Username must be between 3 and 30 characters.")
    if not username.replace(".", "").replace("_", "").replace("-", "").isalnum():
        raise ValueError("Username can contain only letters, numbers, dot, underscore and hyphen.")
    if len(password) < 8 or not any(ch.isdigit() for ch in password):
        raise ValueError("Password must be at least 8 characters and contain at least one number.")
    if not full_name:
        raise ValueError("Full name is required.")
    if role not in ("Admin", "Staff"):
        raise ValueError("Invalid user role.")
    if status not in ("Active", "Inactive"):
        raise ValueError("Invalid user status.")

    connection = get_connection()
    try:
        if connection.execute("SELECT id FROM users WHERE lower(username)=lower(?)", (username,)).fetchone():
            raise ValueError("That username already exists.")
        cur = connection.execute(
            "INSERT INTO users(username,password_hash,full_name,role,status) VALUES(?,?,?,?,?)",
            (username, hash_password(password), full_name, role, status),
        )
        connection.commit()
        return cur.lastrowid
    except ValueError:
        raise
    except Exception as exc:
        if "UNIQUE" in str(exc).upper():
            raise ValueError("That username already exists.") from exc
        raise
    finally:
        connection.close()


def update_user(user_id, full_name, role, status):
    """Update non-password account details."""
    full_name = full_name.strip()
    if not full_name:
        raise ValueError("Full name is required.")
    if role not in ("Admin", "Staff"):
        raise ValueError("Invalid user role.")
    if status not in ("Active", "Inactive"):
        raise ValueError("Invalid user status.")
    connection = get_connection()
    try:
        connection.execute(
            "UPDATE users SET full_name=?, role=?, status=? WHERE id=?",
            (full_name, role, status, user_id),
        )
        connection.commit()
    finally:
        connection.close()


def reset_user_password(user_id, new_password):
    """Reset a user's password after validating the new password."""
    if len(new_password) < 8 or not any(ch.isdigit() for ch in new_password):
        raise ValueError("Password must be at least 8 characters and contain at least one number.")
    connection = get_connection()
    try:
        exists = connection.execute("SELECT id FROM users WHERE id=?", (user_id,)).fetchone()
        if not exists:
            raise ValueError("User not found.")
        connection.execute(
            "UPDATE users SET password_hash=? WHERE id=?",
            (hash_password(new_password), user_id),
        )
        connection.commit()
    finally:
        connection.close()


def delete_user(user_id, current_user_id=None):
    """Delete a user, preventing accidental deletion of the current account."""
    connection = get_connection()
    try:
        if current_user_id is not None and int(user_id) == int(current_user_id):
            raise ValueError("You cannot delete the account you are currently using.")
        user = connection.execute("SELECT username FROM users WHERE id=?", (user_id,)).fetchone()
        if not user:
            raise ValueError("User not found.")
        if user["username"].lower() == "admin":
            raise ValueError("The default admin account cannot be deleted.")
        connection.execute("DELETE FROM users WHERE id=?", (user_id,))
        connection.commit()
    finally:
        connection.close()


def add_branch(branch_code, branch_name, city, state, address="", phone=""):
    connection = get_connection()
    try:
        cur = connection.execute(
            "INSERT INTO branches(branch_code,branch_name,city,state,address,phone) VALUES(?,?,?,?,?,?)",
            (branch_code.strip().upper(), branch_name.strip(), city.strip(), state.strip(), address.strip(), phone.strip()),
        )
        connection.commit()
        return cur.lastrowid
    finally:
        connection.close()


def update_branch(branch_id, branch_code, branch_name, city, state, address="", phone=""):
    connection = get_connection()
    try:
        connection.execute(
            "UPDATE branches SET branch_code=?,branch_name=?,city=?,state=?,address=?,phone=? WHERE id=?",
            (branch_code.strip().upper(), branch_name.strip(), city.strip(), state.strip(), address.strip(), phone.strip(), branch_id),
        )
        connection.commit()
    finally:
        connection.close()


def delete_branch(branch_id):
    connection = get_connection()
    try:
        used = connection.execute(
            "SELECT COUNT(*) count FROM parcels WHERE booking_branch_id=? OR destination_branch_id=? OR current_branch_id=?",
            (branch_id, branch_id, branch_id),
        ).fetchone()["count"]
        agents = connection.execute("SELECT COUNT(*) count FROM agents WHERE branch_id=?", (branch_id,)).fetchone()["count"]
        if used or agents:
            raise ValueError("This branch is linked to existing parcels or agents and cannot be deleted.")
        connection.execute("DELETE FROM branches WHERE id=?", (branch_id,))
        connection.commit()
    finally:
        connection.close()


def get_agents():
    connection = get_connection()
    try:
        return connection.execute(
            """SELECT a.*, b.branch_code,b.branch_name,b.city,
               COUNT(p.id) assigned_parcels,
               SUM(CASE WHEN p.status='Delivered' THEN 1 ELSE 0 END) delivered_parcels
               FROM agents a LEFT JOIN branches b ON a.branch_id=b.id
               LEFT JOIN parcels p ON p.agent_id=a.id GROUP BY a.id ORDER BY a.id DESC"""
        ).fetchall()
    finally:
        connection.close()


def add_agent(name, phone="", branch_id=None, status="Active"):
    connection = get_connection()
    try:
        cur = connection.execute("INSERT INTO agents(name,phone,branch_id,status) VALUES(?,?,?,?)", (name.strip(), phone.strip(), branch_id, status))
        connection.commit()
        return cur.lastrowid
    finally:
        connection.close()


def update_agent(agent_id, name, phone="", branch_id=None, status="Active"):
    connection = get_connection()
    try:
        connection.execute("UPDATE agents SET name=?,phone=?,branch_id=?,status=? WHERE id=?", (name.strip(), phone.strip(), branch_id, status, agent_id))
        connection.commit()
    finally:
        connection.close()


def delete_agent(agent_id):
    connection = get_connection()
    try:
        connection.execute("UPDATE parcels SET agent_id=NULL WHERE agent_id=?", (agent_id,))
        connection.execute("DELETE FROM agents WHERE id=?", (agent_id,))
        connection.commit()
    finally:
        connection.close()


def assign_parcel_to_agent(parcel_id, agent_id):
    connection = get_connection()
    try:
        if agent_id is not None:
            agent = connection.execute("SELECT status FROM agents WHERE id=?", (agent_id,)).fetchone()
            if not agent or agent["status"] != "Active":
                raise ValueError("Only active delivery agents can be assigned.")
        connection.execute("UPDATE parcels SET agent_id=?,updated_at=CURRENT_TIMESTAMP WHERE id=?", (agent_id, parcel_id))
        connection.commit()
    finally:
        connection.close()


def get_analytics_summary(start_date=None, end_date=None, branch_id=None):
    """Return dashboard analytics for the selected date/branch scope."""
    connection = get_connection()
    try:
        where = ["1=1"]
        params = []
        if start_date:
            where.append("date(p.created_at) >= date(?)")
            params.append(str(start_date))
        if end_date:
            where.append("date(p.created_at) <= date(?)")
            params.append(str(end_date))
        if branch_id is not None:
            where.append("(p.booking_branch_id=? OR p.destination_branch_id=? OR p.current_branch_id=?)")
            params.extend([branch_id, branch_id, branch_id])
        clause = " AND ".join(where)

        total = connection.execute(f"SELECT COUNT(*) count FROM parcels p WHERE {clause}", params).fetchone()["count"]
        delivered = connection.execute(f"SELECT COUNT(*) count FROM parcels p WHERE {clause} AND p.status='Delivered'", params).fetchone()["count"]
        transit = connection.execute(f"SELECT COUNT(*) count FROM parcels p WHERE {clause} AND p.status='In Transit'", params).fetchone()["count"]
        delayed = connection.execute(f"SELECT COUNT(*) count FROM parcels p WHERE {clause} AND p.status='Delayed'", params).fetchone()["count"]
        booked = connection.execute(f"SELECT COUNT(*) count FROM parcels p WHERE {clause} AND p.status='Booked'", params).fetchone()["count"]
        revenue = connection.execute(f"SELECT COALESCE(SUM(p.shipping_charge),0) total FROM parcels p WHERE {clause}", params).fetchone()["total"]
        statuses = connection.execute(f"SELECT p.status,COUNT(*) count FROM parcels p WHERE {clause} GROUP BY p.status ORDER BY count DESC", params).fetchall()
        destinations = connection.execute(f"""SELECT COALESCE(b.branch_name,'Unknown') branch_name, COUNT(p.id) count
            FROM parcels p LEFT JOIN branches b ON p.destination_branch_id=b.id WHERE {clause}
            GROUP BY p.destination_branch_id ORDER BY count DESC""", params).fetchall()
        daily = connection.execute(f"""SELECT date(p.created_at) report_date, COUNT(*) count, COALESCE(SUM(p.shipping_charge),0) revenue
            FROM parcels p WHERE {clause} GROUP BY date(p.created_at) ORDER BY report_date""", params).fetchall()
        agents = connection.execute(f"""SELECT COALESCE(a.name,'Unassigned') agent_name,
            COUNT(p.id) assigned, SUM(CASE WHEN p.status='Delivered' THEN 1 ELSE 0 END) delivered
            FROM parcels p LEFT JOIN agents a ON p.agent_id=a.id WHERE {clause}
            GROUP BY p.agent_id ORDER BY assigned DESC""", params).fetchall()
        return {
            "total": total, "delivered": delivered, "transit": transit, "delayed": delayed,
            "booked": booked, "revenue": float(revenue or 0), "by_status": statuses,
            "by_branch": destinations, "daily": daily, "by_agent": agents,
        }
    finally:
        connection.close()


def get_report_rows(status_filter="All", branch_id=None, agent_id=None, start_date=None, end_date=None):
    connection = get_connection()
    try:
        query = """SELECT p.tracking_id,p.sender_name,p.sender_phone,p.sender_address,
            p.receiver_name,p.receiver_phone,p.receiver_address,p.parcel_type,p.weight,p.shipping_charge,p.status,
            COALESCE(b1.branch_name,'') booking_branch,COALESCE(b2.branch_name,'') destination_branch,
            COALESCE(b3.branch_name,'') current_branch,COALESCE(a.name,'') delivery_agent,
            p.expected_delivery_date,p.created_at,p.updated_at,p.notes
            FROM parcels p LEFT JOIN branches b1 ON p.booking_branch_id=b1.id
            LEFT JOIN branches b2 ON p.destination_branch_id=b2.id
            LEFT JOIN branches b3 ON p.current_branch_id=b3.id
            LEFT JOIN agents a ON p.agent_id=a.id WHERE 1=1"""
        params=[]
        if status_filter and status_filter != "All":
            query += " AND p.status=?"; params.append(status_filter)
        if branch_id is not None:
            query += " AND (p.booking_branch_id=? OR p.destination_branch_id=? OR p.current_branch_id=?)"; params.extend([branch_id,branch_id,branch_id])
        if agent_id is not None:
            query += " AND p.agent_id=?"; params.append(agent_id)
        if start_date:
            query += " AND date(p.created_at)>=date(?)"; params.append(str(start_date))
        if end_date:
            query += " AND date(p.created_at)<=date(?)"; params.append(str(end_date))
        query += " ORDER BY p.id DESC"
        return connection.execute(query, params).fetchall()
    finally:
        connection.close()


# =========================================================
# COURIERX V4: AUDIT, NOTIFICATIONS & SEARCH
# =========================================================

def log_audit(user_id=None, username="", action="", entity_type="", entity_id=None, details=""):
    """Record a user/system action for accountability and college-demo audit trails."""
    connection = get_connection()
    try:
        connection.execute(
            """
            INSERT INTO audit_logs (user_id, username, action, entity_type, entity_id, details)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (user_id, username or "System", action, entity_type, entity_id, details),
        )
        connection.commit()
    finally:
        connection.close()


def get_audit_logs(limit=250, user_id=None, action_filter="All"):
    connection = get_connection()
    try:
        query = "SELECT * FROM audit_logs WHERE 1=1"
        params = []
        if user_id is not None:
            query += " AND user_id = ?"
            params.append(user_id)
        if action_filter and action_filter != "All":
            query += " AND action = ?"
            params.append(action_filter)
        query += " ORDER BY id DESC LIMIT ?"
        params.append(int(limit))
        return connection.execute(query, params).fetchall()
    finally:
        connection.close()


def get_notification_items(limit=12):
    """Build operational notifications from current parcel state without a separate notification service."""
    connection = get_connection()
    try:
        rows = connection.execute(
            """
            SELECT p.id, p.tracking_id, p.status, p.expected_delivery_date, p.created_at,
                   p.updated_at, p.agent_id, p.receiver_name,
                   b1.branch_name AS current_branch,
                   b2.branch_name AS destination_branch
            FROM parcels p
            LEFT JOIN branches b1 ON p.current_branch_id = b1.id
            LEFT JOIN branches b2 ON p.destination_branch_id = b2.id
            ORDER BY datetime(p.updated_at) DESC, p.id DESC
            """
        ).fetchall()
    finally:
        connection.close()

    notifications = []
    today = datetime.now().date()
    for row in rows:
        expected = None
        if row["expected_delivery_date"]:
            try:
                expected = datetime.strptime(str(row["expected_delivery_date"]), "%Y-%m-%d").date()
            except ValueError:
                pass
        if row["status"] == "Delayed":
            notifications.append({
                "level": "danger", "icon": "🚨", "title": "Delayed parcel",
                "message": f"{row['tracking_id']} is marked Delayed.", "tracking_id": row["tracking_id"]
            })
        elif row["status"] != "Delivered" and not row["agent_id"]:
            notifications.append({
                "level": "warning", "icon": "⚠️", "title": "Unassigned parcel",
                "message": f"{row['tracking_id']} has no delivery agent assigned.", "tracking_id": row["tracking_id"]
            })
        elif expected and row["status"] != "Delivered" and expected < today:
            notifications.append({
                "level": "danger", "icon": "⏰", "title": "Delivery date passed",
                "message": f"{row['tracking_id']} passed its expected delivery date.", "tracking_id": row["tracking_id"]
            })
        elif row["status"] == "Delivered":
            notifications.append({
                "level": "success", "icon": "✅", "title": "Parcel delivered",
                "message": f"{row['tracking_id']} has been delivered successfully.", "tracking_id": row["tracking_id"]
            })
    return notifications[:limit]


def global_parcel_search(search_text, limit=50):
    """Search the most useful parcel, person, phone, branch and agent fields."""
    search_text = (search_text or "").strip()
    if not search_text:
        return []
    connection = get_connection()
    try:
        like = f"%{search_text}%"
        return connection.execute(
            """
            SELECT p.id, p.tracking_id, p.sender_name, p.receiver_name,
                   p.sender_phone, p.receiver_phone, p.status, p.created_at,
                   b1.branch_name AS booking_branch,
                   b2.branch_name AS destination_branch,
                   b3.branch_name AS current_branch,
                   a.name AS agent_name
            FROM parcels p
            LEFT JOIN branches b1 ON p.booking_branch_id=b1.id
            LEFT JOIN branches b2 ON p.destination_branch_id=b2.id
            LEFT JOIN branches b3 ON p.current_branch_id=b3.id
            LEFT JOIN agents a ON p.agent_id=a.id
            WHERE p.tracking_id LIKE ? OR p.sender_name LIKE ? OR p.receiver_name LIKE ?
               OR p.sender_phone LIKE ? OR p.receiver_phone LIKE ?
               OR b1.branch_name LIKE ? OR b2.branch_name LIKE ? OR b3.branch_name LIKE ?
               OR a.name LIKE ?
            ORDER BY p.id DESC
            LIMIT ?
            """,
            (like, like, like, like, like, like, like, like, like, int(limit)),
        ).fetchall()
    finally:
        connection.close()
