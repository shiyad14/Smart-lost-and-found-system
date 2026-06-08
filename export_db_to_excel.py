import os
from datetime import datetime

import mysql.connector
import pandas as pd

DB_CONFIG = {
    "host": "127.0.0.1",
    "port": 3307,
    "user": "root",
    "password": "root123",
    "database": "smart_lost_found_management",
}


def main() -> None:
    conn = mysql.connector.connect(**DB_CONFIG)
    try:
        cursor = conn.cursor()
        cursor.execute("SHOW TABLES")
        tables = [row[0] for row in cursor.fetchall()]

        if not tables:
            raise RuntimeError("No tables found in database.")

        out_name = f"smart_lost_found_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        out_path = os.path.join(os.getcwd(), out_name)

        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            for table in tables:
                query = f"SELECT * FROM `{table}`"
                df = pd.read_sql(query, conn)
                sheet_name = table[:31]  # Excel sheet name max length is 31
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        print(f"Export complete: {out_path}")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
