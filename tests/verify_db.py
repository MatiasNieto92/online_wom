import os
import sqlite3
from datetime import datetime
from Online_WOM import DatabaseManager, ConfigManager

def test_db():
    db_path = "test_asistencia.db"
    if os.path.exists(db_path):
        os.remove(db_path)

    db_mgr = DatabaseManager(db_path)

    # Test saving feedback
    db_mgr.guardar_feedback("INB", "JPEREZ", "Lunes", "Presente", "Todo OK")
    fb = db_mgr.obtener_feedback("INB", "JPEREZ", "Lunes")
    assert fb['feedback'] == "Presente"
    assert fb['ampliacion'] == "Todo OK"

    # Test saving shift modification
    db_mgr.guardar_modificacion_turno("INB", "JPEREZ", "Lunes", "09:00-18:00")
    mod = db_mgr.obtener_modificacion_turno("INB", "JPEREZ", "Lunes")
    assert mod == "09:00-18:00"

    # Test sync info
    ts1 = db_mgr.obtener_ultima_actualizacion()
    db_mgr.guardar_feedback("INB", "JPEREZ", "Martes", "Ausente", "")
    ts2 = db_mgr.obtener_ultima_actualizacion()
    assert ts2 > ts1

    # Test cleaning obsoletes
    db_mgr.limpiar_obsoletos(["INB_JPEREZ"])
    fb_martes = db_mgr.obtener_feedback("INB", "JPEREZ", "Martes")
    assert fb_martes['feedback'] == "Ausente" # Should still be there

    db_mgr.limpiar_obsoletos([])
    fb_jerez = db_mgr.obtener_feedback("INB", "JPEREZ", "Lunes")
    assert fb_jerez == {} # Should be gone

    print("DatabaseManager tests passed!")

def test_config_migration():
    json_path = "test_config.json"
    db_path = "test_asistencia_mig.db"

    if os.path.exists(json_path): os.remove(json_path)
    if os.path.exists(db_path): os.remove(db_path)

    config_data = {
        "rutas": {"config_dir": "."},
        "feedbacks": {
            "INB_ASMITH_Lunes": {"feedback": "VAC", "ampliacion": "Hasta 10/02"},
            "OUT_JDOE_Martes_replanificado": "10:00-19:00"
        }
    }
    import json
    with open(json_path, 'w') as f:
        json.dump(config_data, f)

    # We need to monkeypatch ConfigManager slightly to use our test paths
    # or just initialize it and then change attributes.
    # But ConfigManager.__init__ calls cargar_config and _inicializar_db.

    class TestConfigManager(ConfigManager):
        def __init__(self, json_f, db_f):
            self.ruta_config_dir = "."
            self.config_file = json_f
            self.db_file = db_f
            self.db_local = "local_test.db"
            self.default_config = {"feedbacks": {}}
            self.config = self.cargar_config()
            self.db_mgr = DatabaseManager(self.db_file)
            self._migrar_datos_json_a_sqlite()

    cm = TestConfigManager(json_path, db_path)

    # Check migration
    fb = cm.obtener_feedback("INB", "ASMITH", "Lunes")
    assert fb['feedback'] == "VAC"

    mod = cm.obtener_modificacion_turno("OUT", "JDOE", "Martes")
    assert mod == "10:00-19:00"

    # Check JSON is cleaned
    with open(json_path, 'r') as f:
        data = json.load(f)
        assert data['feedbacks'] == {}

    print("ConfigManager migration tests passed!")

if __name__ == "__main__":
    test_db()
    test_config_migration()
