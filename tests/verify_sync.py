import time
import threading
from Online_WOM import DatabaseManager, ConfigManager, AsistenciaWOMApp
import tkinter as tk

class MockRoot:
    def after(self, ms, func):
        print(f"Tkinter after called with {ms}ms")
        func()

class MockApp:
    def __init__(self):
        self.root = MockRoot()
        self.auto_sync = True
        self.config_mgr = ConfigManager()
        self.sync_called = False
        self._editing_in_progress = False
        self.roster_proc = None
        self.lilo_proc = None

    def sincronizar_cambios_externos(self):
        self.sync_called = True
        print("Sync triggered!")

    def iniciar_sync(self):
        # We need to use the actual implementation of iniciar_sincronizacion_automatica
        # but bound to our MockApp.
        AsistenciaWOMApp.iniciar_sincronizacion_automatica(self)

def test_sync():
    app = MockApp()
    app.iniciar_sync()

    time.sleep(1)
    assert app.sync_called == False

    # Simulate external update in DB
    app.config_mgr.db_mgr.guardar_feedback("INB", "TEST", "Lunes", "FB", "AMP")

    print("Waiting for sync poll (5s)...")
    time.sleep(7)

    assert app.sync_called == True
    print("Sync verification passed!")
    app.auto_sync = False

if __name__ == "__main__":
    test_sync()
