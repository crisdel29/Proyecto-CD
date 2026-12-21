import os
import subprocess
import sys

CARPETA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "MENU")

OPCIONES = {
    "1": ("Despacho / Recepción - Estados pegados", "DESPACHO_RECEPCION_ESTADOS_PEGADOS.PY"),
    "2": ("Pedidos pendientes de llegada a tienda", "pedidos_pendientes_de_llegada_a_tienda.py"),
    "3": ("Pendientes flujos OMNI", "actualizar_pendientes_omni.py"),
    "4": ("Pedidos en tienda", "pedidos_en_tienda.py"),
    "5": ("Control venta urbano SFS", "control_venta_urbano_sfs.py"),
    "6": ("Estados abiertos OMNICANAL", "estados_abiertos_omnicanal.py"),
    "7": ("Reporte final de turno", "reporte_final_turno.py")
}


def main():
    while True:
        print("\n" + "=" * 50)
        print(" MENÚ PRINCIPAL")
        print("=" * 50)
        for k, (nombre, _) in OPCIONES.items():
            print(f" {k}. {nombre}")
        print(" 0. Salir")
        op = input("Elige una opción: ").strip()

        if op == "0":
            break
        if op not in OPCIONES:
            print("Opción inválida.")
            continue

        # cada script corre aparte: si falla, el menú sigue abierto
        subprocess.run([sys.executable, os.path.join(CARPETA, OPCIONES[op][1])])
        input("\nPresiona Enter para volver al menú...")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print()
