import sys
import sqlite3
from sqlite3 import Error
import datetime
from tabulate import tabulate
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side

DB_FILE = "coworking.db"

def convertir_a_db_fecha(fecha_mm_dd_aaaa: str) -> str:
    try:
        fecha_dt = datetime.datetime.strptime(fecha_mm_dd_aaaa, "%m-%d-%Y")
        return fecha_dt.strftime("%Y-%m-%d")
    except ValueError:
        return None

def convertir_a_ui_fecha(fecha_yyyy_mm_dd: str) -> str:
    try:
        fecha_dt = datetime.datetime.strptime(fecha_yyyy_mm_dd, "%Y-%m-%d")
        return fecha_dt.strftime("%m-%d-%Y")
    except ValueError:
        return None

def fecha_input_valida() -> str:
    while True:
        s = input("Ingrese la fecha de reservación (mm-dd-aaaa): ").strip()
        try:
            fecha = datetime.datetime.strptime(s, "%m-%d-%Y")
        except ValueError:
            print("Formato inválido. Use mm-dd-aaaa.")
            continue
            
        if fecha.weekday() == 6:
            lunes = fecha + datetime.timedelta(days=1)
            propuesta = lunes.strftime("%m-%d-%Y")
            aceptar = input(f"No se permiten reservaciones en domingo. ¿Desea usar el lunes siguiente {propuesta}? (s/n): ").strip().lower()
            if aceptar == "s":
                fecha = lunes
            else:
                continue
                
        hoy = datetime.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        if fecha <= hoy + datetime.timedelta(days=2):
            print("La fecha debe ser al menos dos días después de hoy.")
            continue
            
        return fecha.strftime("%Y-%m-%d")

def inicializar_bd() -> None:
    try:
        with sqlite3.connect(DB_FILE) as conn:
            cur = conn.cursor()
            cur.execute("""CREATE TABLE IF NOT EXISTS CLIENTES (
                                clave INTEGER PRIMARY KEY AUTOINCREMENT,
                                nombre TEXT NOT NULL,
                                apellidos TEXT NOT NULL)""")
            cur.execute("""CREATE TABLE IF NOT EXISTS SALAS (
                                clave_s INTEGER PRIMARY KEY AUTOINCREMENT,
                                nombre_sala TEXT NOT NULL,
                                cupo INTEGER NOT NULL)""")
            cur.execute("""CREATE TABLE IF NOT EXISTS RESERVACIONES (
                                folio INTEGER PRIMARY KEY AUTOINCREMENT,
                                clave INTEGER,
                                clave_s INTEGER,
                                fecha TEXT,
                                turno TEXT NOT NULL,
                                evento TEXT NOT NULL,
                                estado TEXT DEFAULT 'Activa',
                                FOREIGN KEY (clave) REFERENCES CLIENTES(clave),
                                FOREIGN KEY (clave_s) REFERENCES SALAS(clave_s))""")
            conn.commit()
    except Error as e:
        print("Error al inicializar la base de datos:", e)
        sys.exit(1)

def mostrar_tabla(datos: list, encabezado: list) -> None:
    if datos:
        print(tabulate(datos, headers=encabezado, tablefmt="grid"))
    else:
        print("No hay datos para mostrar.")

def leer_clientes() -> list:
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("SELECT clave, apellidos, nombre FROM CLIENTES ORDER BY apellidos, nombre")
    filas = cur.fetchall()
    conn.close()
    return filas

def registrar_cliente() -> None:
    nombre = input("Ingrese el nombre del cliente: ").strip()
    apellidos = input("Ingrese los apellidos del cliente: ").strip()
    if not nombre or not apellidos:
        print("Debe ingresar nombre y apellidos.")
        return
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("INSERT INTO CLIENTES (nombre, apellidos) VALUES (?, ?)", (nombre, apellidos))
    conn.commit()
    conn.close()
    print("Cliente registrado correctamente.")

def registrar_sala() -> None:
    nombre_sala = input("Ingrese el nombre de la sala: ").strip()
    if not nombre_sala:
        print("Debe ingresar un nombre de sala.")
        return
    while True:
        try:
            cupo = int(input("Ingrese el cupo máximo de la sala: ").strip())
            if cupo <= 0:
                print("El cupo debe ser mayor a 0.")
                continue
            break
        except ValueError:
            print("Cupo inválido.")
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("INSERT INTO SALAS (nombre_sala, cupo) VALUES (?, ?)", (nombre_sala, cupo))
    conn.commit()
    conn.close()
    print("Sala registrada correctamente.")

def listar_salas_disponibles(fecha_db_format: str) -> list:
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("SELECT clave_s, nombre_sala, cupo FROM SALAS")
    salas = cur.fetchall()
    disponibles = []
    for clave_s, nombre_sala, cupo in salas:
        cur.execute("SELECT turno FROM RESERVACIONES WHERE clave_s = ? AND fecha = ? AND estado = 'Activa'", (clave_s, fecha_db_format))
        ocupadas = [r[0] for r in cur.fetchall()]
        turnos = [t for t in ["Matutino", "Vespertino", "Nocturno"] if t not in ocupadas]
        if turnos:
            disponibles.append((clave_s, nombre_sala, cupo, ", ".join(turnos)))
    conn.close()
    return disponibles

def registrar_reservacion() -> None:
    clientes = leer_clientes()
    if not clientes:
        print("No hay clientes registrados. Registre un cliente primero.")
        return
    mostrar_tabla(clientes, ["Clave", "Apellidos", "Nombre"])
    while True:
        entrada = input("Ingrese la clave del cliente o 'C' para cancelar: ").strip()
        if entrada.upper() == "C":
            return
        try:
            clave = int(entrada)
        except ValueError:
            print("Clave inválida.")
            continue
        if not any(clave == c[0] for c in clientes):
            print("Clave no encontrada.")
            mostrar_tabla(clientes, ["Clave", "Apellidos", "Nombre"])
            continue
        break
        
    fecha_db = fecha_input_valida()
    
    disponibles = listar_salas_disponibles(fecha_db)
    if not disponibles:
        print("No hay salas disponibles en esa fecha.")
        return
        
    mostrar_tabla(disponibles, ["Clave", "Sala", "Cupo", "Turnos disponibles"])
    while True:
        try:
            clave_s = int(input("Seleccione la clave de la sala: ").strip())
            if not any(clave_s == s[0] for s in disponibles):
                print("Sala inválida.")
                continue
            break
        except ValueError:
            print("Clave inválida.")
            
    for item in disponibles:
        if item[0] == clave_s:
            turnos = [t.strip() for t in item[3].split(",")]
            break
            
    while True:
        turno = input("Seleccione turno (Matutino, Vespertino, Nocturno): ").strip().capitalize()
        if turno not in turnos:
            print("Turno no disponible.")
            continue
        break
        
    evento = input("Ingrese el nombre del evento: ").strip()
    if not evento:
        print("El nombre del evento no puede estar vacío.")
        return
        
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("""INSERT INTO RESERVACIONES (clave, clave_s, fecha, turno, evento)
                     VALUES (?, ?, ?, ?, ?)""", (clave, clave_s, fecha_db, turno, evento))
    conn.commit()
    conn.close()
    print("Reservación registrada correctamente.")

def exportar_excel_con_formato(df: pd.DataFrame, nombre_archivo: str) -> None:
    df.to_excel(nombre_archivo, index=False)
    wb = load_workbook(nombre_archivo)
    ws = wb.active
    bold_font = Font(bold=True)
    thick_border = Border(bottom=Side(style="thick"))
    center = Alignment(horizontal="center", vertical="center")
    for cell in ws[1]:
        cell.font = bold_font
        cell.border = thick_border
        cell.alignment = center
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = center
    wb.save(nombre_archivo)

def consultar_reservaciones() -> None:
    s = input("Ingrese la fecha (mm-dd-aaaa) o Enter para hoy: ").strip()
    if not s:
        fecha_ui = datetime.datetime.now().strftime("%m-%d-%Y")
    else:
        try:
            datetime.datetime.strptime(s, "%m-%d-%Y")
            fecha_ui = s
        except ValueError:
            print("Formato inválido.")
            return

    fecha_db = convertir_a_db_fecha(fecha_ui)
    
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("""SELECT R.folio, C.nombre || ' ' || C.apellidos, S.nombre_sala, R.turno, R.evento
                      FROM RESERVACIONES R
                      JOIN CLIENTES C ON R.clave = C.clave
                      JOIN SALAS S ON R.clave_s = S.clave_s
                      WHERE R.fecha = ? AND R.estado = 'Activa'
                      ORDER BY R.folio""", (fecha_db,))
    registros = cur.fetchall()
    conn.close()
    
    if not registros:
        print("No hay reservaciones en esa fecha.")
        return
        
    mostrar_tabla(registros, ["Folio", "Cliente", "Sala", "Turno", "Evento"])
    
    exportar = input("¿Desea exportar el reporte? (s/n): ").strip().lower()
    if exportar != "s":
        return
        
    print("Formatos disponibles:\n1. CSV\n2. JSON\n3. Excel")
    opcion = input("Seleccione formato: ").strip()
    
    df = pd.DataFrame(registros, columns=["Folio", "Cliente", "Sala", "Turno", "Evento"])
    nombre_archivo = f"reservaciones_{fecha_ui.replace('-', '')}"
    
    if opcion == "1":
        df.to_csv(nombre_archivo + ".csv", index=False)
        print("Exportado a CSV.")
    elif opcion == "2":
        df.to_json(nombre_archivo + ".json", orient="records", indent=4)
        print("Exportado a JSON.")
    elif opcion == "3":
        exportar_excel_con_formato(df, nombre_archivo + ".xlsx")
        print("Exportado a Excel con formato.")
    else:
        print("Opción inválida.")

def editar_evento() -> None:
    fi_ui = input("Ingrese la fecha inicial (mm-dd-aaaa): ").strip()
    ff_ui = input("Ingrese la fecha final (mm-dd-aaaa): ").strip()
    
    try:
        datetime.datetime.strptime(fi_ui, "%m-%d-%Y")
        datetime.datetime.strptime(ff_ui, "%m-%d-%Y")
    except ValueError:
        print("Formato inválido.")
        return
        
    fi_db = convertir_a_db_fecha(fi_ui)
    ff_db = convertir_a_db_fecha(ff_ui)
    
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("""SELECT folio, fecha, evento FROM RESERVACIONES
                      WHERE fecha BETWEEN ? AND ? AND estado = 'Activa'
                      ORDER BY fecha, folio""", (fi_db, ff_db))
    reservas_db = cur.fetchall()
    
    if not reservas_db:
        print("No hay reservaciones en ese rango.")
        conn.close()
        return
        
    reservas_ui = []
    for folio, fecha_db, evento in reservas_db:
        fecha_ui = convertir_a_ui_fecha(fecha_db)
        reservas_ui.append((folio, fecha_ui, evento))
        
    while True:
        mostrar_tabla(reservas_ui, ["Folio", "Fecha", "Evento"])
        entrada = input("Ingrese el folio a editar o 'C' para cancelar: ").strip()
        if entrada.upper() == "C":
            conn.close()
            return
            
        try:
            folio = int(entrada)
        except ValueError:
            print("Folio inválido.")
            continue
            
        if folio not in [r[0] for r in reservas_db]:
            print("Folio fuera del rango.")
            continue
            
        nuevo = input("Ingrese el nuevo nombre del evento: ").strip()
        if not nuevo:
            print("El nombre no puede estar vacío.")
            continue
            
        cur.execute("UPDATE RESERVACIONES SET evento = ? WHERE folio = ?", (nuevo, folio))
        conn.commit()
        print("Evento actualizado correctamente.")
        break
        
    conn.close()

def cancelar_reservacion() -> None:
    fi_ui = input("Ingrese la fecha inicial (mm-dd-aaaa): ").strip()
    ff_ui = input("Ingrese la fecha final (mm-dd-aaaa): ").strip()

    try:
        datetime.datetime.strptime(fi_ui, "%m-%d-%Y")
        datetime.datetime.strptime(ff_ui, "%m-%d-%Y")
    except ValueError:
        print("Formato inválido.")
        return

    fi_db = convertir_a_db_fecha(fi_ui)
    ff_db = convertir_a_db_fecha(ff_ui)

    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("""SELECT R.folio, C.nombre || ' ' || C.apellidos, S.nombre_sala, R.fecha, R.turno, R.evento
                      FROM RESERVACIONES R
                      JOIN CLIENTES C ON R.clave = C.clave
                      JOIN SALAS S ON R.clave_s = S.clave_s
                      WHERE R.fecha BETWEEN ? AND ? AND R.estado = 'Activa'
                      ORDER BY R.fecha, R.folio""", (fi_db, ff_db))
    reservas = cur.fetchall()

    if not reservas:
        print("No hay reservaciones activas en ese rango.")
        conn.close()
        return

    reservas_ui = []
    for folio, cliente, sala, fecha_db, turno, evento in reservas:
        fecha_ui = convertir_a_ui_fecha(fecha_db)
        reservas_ui.append((folio, cliente, sala, fecha_ui, turno, evento))

    while True:
        mostrar_tabla(reservas_ui, ["Folio", "Cliente", "Sala", "Fecha", "Turno", "Evento"])
        entrada = input("Ingrese el folio a cancelar o 'C' para salir: ").strip()
        if entrada.upper() == "C":
            conn.close()
            return
        try:
            folio = int(entrada)
        except ValueError:
            print("Folio inválido.")
            continue
        if folio not in [r[0] for r in reservas]:
            print("Folio fuera del rango.")
            continue

        cur.execute("SELECT fecha FROM RESERVACIONES WHERE folio = ?", (folio,))
        fecha_res = cur.fetchone()[0]
        fecha_dt = datetime.datetime.strptime(fecha_res, "%Y-%m-%d")
        hoy = datetime.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

        if fecha_dt <= hoy + datetime.timedelta(days=2):
            print("Solo se pueden cancelar reservaciones con al menos dos días de anticipación.")
            conn.close()
            return

        confirmar = input("¿Confirma que desea cancelar esta reservación? (s/n): ").strip().lower()
        if confirmar != "s":
            conn.close()
            return

        cur.execute("UPDATE RESERVACIONES SET estado = 'Cancelada' WHERE folio = ?", (folio,))
        conn.commit()
        print("Reservación cancelada exitosamente.")
        break

    conn.close()

def confirmar_salida() -> bool:
    return input("¿Confirma que desea salir? (s/n): ").strip().lower() == "s"

def menu() -> None:
    inicializar_bd()
    print("Bienvenido al sistema de reservas Coworking.")
    while True:
        print("""
==============================
  SISTEMA DE RESERVAS COWORKING
==============================
1. Registrar una reservación
2. Editar nombre de evento
3. Consultar reservaciones
4. Registrar cliente
5. Registrar sala
6. Cancelar reservación
7. Salir
""")
        try:
            op = int(input("Seleccione una opción: ").strip())
        except ValueError:
            print("Opción inválida.")
            continue
            
        if op == 1:
            registrar_reservacion()
        elif op == 2:
            editar_evento()
        elif op == 3:
            consultar_reservaciones()
        elif op == 4:
            registrar_cliente()
        elif op == 5:
            registrar_sala()
        elif op == 6:
            cancelar_reservacion()
        elif op == 7:
            if confirmar_salida():
                print("Saliendo del sistema.")
                break
        else:
            print("Opción no válida.")

if __name__ == "__main__":
    menu()