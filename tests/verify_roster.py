import pandas as pd
from Online_WOM import RosterProcessor

def test_roster_detection():
    # Create mock dataframe
    data = {
        0: [None, 'Supervisor', None],
        1: [None, 'Last Name', None],
        2: [None, 'First Name', None],
        3: [None, 'Lunes', None],
        4: [None, 'Martes', None],
        5: [None, 'Campaign', 'WOM - Retención IN'],
        6: [None, 'LogID', 'JPEREZ']
    }
    # Transpose to get rows as columns
    df = pd.DataFrame([
        [None]*10,
        ['Supervisor', 'Apellido', 'Nombre', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo', 'Campaign', 'LogID'],
        ['Boss', 'Perez', 'Juan', '09:00-18:00', 'OFF', '09:00-18:00', '09:00-18:00', '09:00-18:00', 'OFF', 'OFF', 'WOM - Retención IN', 'JPEREZ']
    ])

    # RosterProcessor expects to read from Excel, so we'll mock self.df
    rp = RosterProcessor("dummy.xlsx")
    rp.df = df
    rp._detectar_columnas()

    print("Detected columns:", rp.columnas)

    assert rp.columnas['supervisor'] == 0
    assert rp.columnas['apellido'] == 1
    assert rp.columnas['nombre'] == 2
    assert rp.columnas['campaign'] == 10
    assert rp.columnas['usuario_inb'] == 11
    assert rp.columnas['dias']['Lunes'] == 3

    # Test processing agents
    # We need to simulate the campaign filtering
    df_inb = df[df.iloc[:, rp.columnas['campaign']].astype(str).str.contains('Retención IN', na=False)].copy()
    agentes = rp._procesar_agentes(df_inb, rp.columnas['dias'], rp.columnas['usuario_inb'], 'INB')

    assert len(agentes) == 1
    assert agentes[0]['usuario'] == 'JPEREZ'
    assert agentes[0]['turnos']['Lunes']['inicio'] == '09:00'
    assert agentes[0]['turnos']['Martes']['tipo'] == 'permiso'

    print("RosterProcessor detection tests passed!")

if __name__ == "__main__":
    test_roster_detection()
