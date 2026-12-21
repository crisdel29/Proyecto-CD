"""Lanzador. Uso en cmd: python comite.py"""
import os
import subprocess
import sys

RAIZ = os.path.dirname(os.path.abspath(__file__))
BUSCADOR = os.path.join(RAIZ, "SUBMENU", "buscar_sharepoint.py")


def main():
    while True:
        print("\n===== COMITE =====")
        print("1. Descargar archivos en DESCARGAS")
        print("2. Buscar archivo por nombre")
        print("0. Salir")
        opcion = input("Opción: ").strip()

        if opcion == "1":
            subprocess.run([sys.executable, BUSCADOR])
        elif opcion == "2":
            texto = input("Nombre a buscar: ").strip()
            if texto:
                subprocess.run([sys.executable, BUSCADOR, texto])
        elif opcion == "0":
            break
        else:
            print("Opción no válida")


if __name__ == "__main__":
    main()
