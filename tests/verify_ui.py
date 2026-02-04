import tkinter as tk
from Online_WOM import AsistenciaWOMApp, ShiftEditDialog

def test_ui_structure():
    # Check if ShiftEditDialog exists
    assert issubclass(ShiftEditDialog, tk.Toplevel)

    # Check if AsistenciaWOMApp has the new methods
    assert hasattr(AsistenciaWOMApp, 'mostrar_menu_contextual')
    assert hasattr(AsistenciaWOMApp, 'modificar_turno_manual')

    print("UI structure tests passed!")

if __name__ == "__main__":
    test_ui_structure()
