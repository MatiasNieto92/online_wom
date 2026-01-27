import pyodbc
import pandas as pd
from datetime import datetime, timedelta

class SQLServerManager:
    def __init__(self):
        self.server = 'tpssgowf04.tpsouth.corp'
        self.database = 'FlashReports'
        self.username = 'reportingadmin'
        self.password = 'Teleperformance1234$'
        # Coincidir exactamente con el script funcional del usuario
        self.connection_string = (
            "DRIVER={SQL Server};"
            f"SERVER={self.server};"
            f"UID={self.username};"
            f"PWD={self.password};"
            f"DATABASE={self.database};"
            "APP=Microsoft Office 2016;"
            "WSID=T3-FORCE-SANTUR;"
        )

    def get_week_range(self):
        today = datetime.now().date()
        # Monday is 0, Sunday is 6
        start_of_week = today - timedelta(days=today.weekday())
        end_of_week = start_of_week + timedelta(days=6)
        return start_of_week.strftime('%Y-%m-%d'), end_of_week.strftime('%Y-%m-%d')

    def fetch_requeridos(self, campaña='WOM'):
        fecha_inicio, fecha_fin = self.get_week_range()
        connection = None
        try:
            connection = pyodbc.connect(self.connection_string, timeout=10)
            query = """
                SELECT tbOAU.Lob, tbOAU.Fecha, tbOAU.Franja, tbOAU.Req
                FROM FlashReports.dbo.tbOAU tbOAU (NOLOCK)
                WHERE (tbOAU.Campaña=?) AND (tbOAU.Fecha BETWEEN ? AND ?)
                """
            df = pd.read_sql(query, connection, params=(campaña, fecha_inicio, fecha_fin))
            return df
        except Exception as e:
            print(f"Error fetching data from SQL Server: {e}")
            raise e
        finally:
            if connection:
                connection.close()
