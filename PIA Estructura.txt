import sqlite3
from datetime import datetime, timedelta, date
import sys
from sqlite3 import Error
from openpyxl import Workbook
import pandas as pd

def Crear_Base_Datos():
    try:    
        with sqlite3.connect("Database.db") as bd:
            cursor = bd.cursor()
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS Alumnos (
                    IDAlumno INTEGER PRIMARY KEY AUTOINCREMENT,
                    Nombre TEXT NOT NULL,
                    Carrera TEXT NOT NULL,
                    Telefono TEXT NOT NULL
                );
            """)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS AFIS (
                    ClaveAFI INTEGER PRIMARY KEY AUTOINCREMENT,
                    NombreAFI TEXT NOT NULL,
                    Descripcion TEXT NOT NULL,
                    Fecha TIMESTAMP NOT NULL,
                    Capacidad INTEGER NOT NULL
                );
            """)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS AlumnosAFI (
                    Folio INTEGER PRIMARY KEY AUTOINCREMENT,
                    IDAlumno INTEGER NOT NULL,
                    ClaveAFI INTEGER NOT NULL,                    
                    FOREIGN KEY (IDAlumno) REFERENCES Alumnos(IDAlumno),
                    FOREIGN KEY (ClaveAFI) REFERENCES AFIS(ClaveAFI)
                );
            """)
    except Exception as e:
        print(f"Error al crear la base de datos: {e}")
def Alumnos():
    while (True):
        try:
            print("-----Registro AFIS Alumnos-----")
            print("1.- Registrar una AFI a un alumno")
            print("2.- Eliminar una AFI de un alumno")
            print("3.- Regresar al menu principal")
            opcion1 = int(input("Ingrese una opcion: "))
            if opcion1 == 1:
                try:
                    while(True):
                        print("-----Registro de AFI para Alumno-----")
                        clave_alumno = int(input("Ingrese la Matricula del alumno: "))
                        if not clave_alumno:
                            print("La clave no puede estar vacía.")
                            continue
                        try:
                            clave_alumno = int(clave_alumno)
                            if clave_alumno <= 0:
                                print("La clave debe ser un número positivo.")
                            break
                        except ValueError:
                            print("La clave debe ser un número entero.")    
                    try:
                        with sqlite3.connect("Database.db") as bd:
                            cursor = bd.cursor()
                            cursor.execute("SELECT * FROM Alumnos WHERE IDAlumno = ?", (clave_alumno,))
                            alumno = cursor.fetchone()
                            if alumno is None:
                                print("No existe un Alumno con esa clave.")
                                continue
                            print(f"Alumno encontrado: {alumno}")
                    except Error as e:
                        print(f"Error de base de datos: {e}")
                        continue
                    except Exception as e:
                        print(f"Error, motivo: {e}")
                        continue

                    try:
                        clave_afi = int(input("Ingresa la clave del AFI: "))
                    except ValueError:
                        print("Error, ingrese un numero valido")
                        return                    
                    try:
                        with sqlite3.connect("Database.db") as bd:
                            cursor = bd.cursor()
                            cursor.execute("SELECT * FROM AFIS WHERE ClaveAFI = ?", (clave_afi,))
                            afi = cursor.fetchone()
                            
                            if afi is None:
                                print("No existe una AFI con esa clave.")
                                return  
                            
                            nombre_afi = afi[1]
                            capacidad = afi[4]                          
                            cursor.execute("SELECT COUNT(*) FROM AlumnosAFI WHERE ClaveAFI = ?", (clave_afi,))
                            inscritos = cursor.fetchone()[0]
                            disponibles = capacidad - inscritos

                            print(f"\nAFI: {nombre_afi}")
                            print(f"Inscritos: {inscritos} de {capacidad}")
                            print(f"Lugares disponibles: {disponibles}")

                    except Error as e:
                        print(f"Error de base de datos: {e}")
                        return
                    try:
                        with sqlite3.connect("Database.db") as bd:
                            cursor = bd.cursor()
                            cursor.execute("SELECT Capacidad FROM AFIS WHERE ClaveAFI = ?", (clave_afi,))
                            resultado = cursor.fetchone()
                            if resultado is None:
                                print("No se encontró la capacidad de la AFI.")
                                return
                            capacidad_maxima = resultado[0]

                            cursor.execute("SELECT COUNT(*) FROM AlumnosAFI WHERE ClaveAFI = ?", (clave_afi,))
                            inscritos = cursor.fetchone()[0]

                            if inscritos >= capacidad_maxima:
                                print("La AFI ha alcanzado su capacidad máxima. No se pueden registrar más alumnos.")
                                return
                          
                            valores = {
                                "idalumno": clave_alumno,
                                "claveafi": clave_afi
                            }       
                            cursor.execute("""
                                INSERT INTO AlumnosAFI (IDAlumno,  ClaveAFI) 
                                VALUES(:idalumno,  :claveafi)
                            """, valores)
                            bd.commit()

                            folio_generado = cursor.lastrowid
                            print("\n¡AFI registrada exitosamente en para el Alumno!")
                            print(f"Folio de AFI: {folio_generado}")
                            print(f"AFI: {afi[1]}")
                    except Error as e:
                        print(f"Error de base de datos: {e}")
                    except Exception as e:
                        print(f"Error: {e}")                   
                except Error as e:
                        print(f"Error de base de datos: {e}")
                except Exception as e:
                        print(f"Error: {e}")

            elif opcion1 == 2:
                print("Función para eliminar una AFI de un alumno.")
                try:
                    folio = input("Ingrese el folio generado de la AFI del alumno que desea eliminar: ").strip()

                    if not folio.isdigit() or int(folio) <= 0:
                        print("El folio debe ser un número entero positivo.")
                        return

                    folio = int(folio)

                    with sqlite3.connect("Database.db") as bd:
                        cursor = bd.cursor()

                        cursor.execute("SELECT * FROM AlumnosAFI WHERE Folio = ?", (folio,))
                        registro = cursor.fetchone()

                        if registro is None:
                            print("No se encontró ninguna registro con ese folio.")
                            return

                        cursor.execute("DELETE FROM AlumnosAFI WHERE Folio = ?", (folio,))
                        bd.commit()

                        print(f"Registro de AFI con folio {folio} eliminada exitosamente.")
                except sqlite3.Error as e:
                    print(f"Error de base de datos: {e}")
                except Exception as e:
                    print(f"Error inesperado: {e}")
    
            elif opcion1 == 3:
                return
        except ValueError:
            print("Ingrese un valor numérico válido.")

def Reportes():
    while (True):
        try:
            print("-----Reportes-----")
            print("1.- Reporte de Alumnos inscritos en una AFI por EXCEL")
            print("2.- Reporte Alumnos inscritos en AFI por PANDAS")
            print("3.- Regresar al menu principal")
            opcion2 = int(input("Ingrese una opcion: "))
            if opcion2 == 1:
                try:
                    with sqlite3.connect("Database.db") as bd:
                        cursor = bd.cursor()
                        cursor.execute("""
                            SELECT a.IDAlumno, a.Nombre, a.Carrera, a.Telefono,
                                af.ClaveAFI, af.NombreAFI, af.Fecha
                            FROM AlumnosAFI aa
                            JOIN Alumnos a ON aa.IDAlumno = a.IDAlumno
                            JOIN AFIS af ON aa.ClaveAFI = af.ClaveAFI
                        """)
                        registros = cursor.fetchall()

                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Reporte AFI"

                    encabezados = ["IDAlumno", "Nombre", "Carrera", "Teléfono", "ClaveAFI", "NombreAFI", "Fecha"]
                    ws.append(encabezados)

                    for fila in registros:
                        ws.append(fila)

                    nombre_archivo = "ReporteAFI.xlsx"
                    wb.save(nombre_archivo)
                    print(f"Reporte guardado como '{nombre_archivo}'")
                except Exception as e:
                    print(f"Error al generar el reporte: {e}")
            elif opcion2 == 2:
                try:
                    with sqlite3.connect("Database.db") as bd:
                        query = """
                            SELECT a.IDAlumno, a.Nombre, a.Carrera, a.Telefono,
                                   af.ClaveAFI, af.NombreAFI, af.Fecha
                            FROM AlumnosAFI aa
                            JOIN Alumnos a ON aa.IDAlumno = a.IDAlumno
                            JOIN AFIS af ON aa.ClaveAFI = af.ClaveAFI
                        """
                        df = pd.read_sql_query(query, bd)

                    print("\nReporte de alumnos inscritos en AFIs:\n")
                    print(df.to_string(index=False))
                except Exception as e:
                    print(f"Error al generar el reporte con pandas: {e}")
            elif opcion2 == 3:
                return
        except ValueError:
            print("Ingrese un valor numérico válido.")

def RegistrarAFI():
    while (True):
        NombreAFI = input("Ingrese el nombre del AFI: ").strip()
        if not NombreAFI:
            print("El nombre no puede estar vacío.")
            continue
        Descripcion = input("Ingrese la descripcion del AFI: ").strip()
        if not Descripcion:
            print("La descripcion no puede estar vacía.")
            continue    
        Fecha_input = input("Ingrese la fecha del AFI (YYYY-MM-DD HH:MM): ").strip()
        try:
            Fecha = datetime.strptime(Fecha_input, "%Y-%m-%d %H:%M")
        except ValueError:
            print("Formato de fecha incorrecto. Use YYYY-MM-DD HH:MM.")
            continue
        Capacidad_input = input("Ingrese la capacidad del AFI: ").strip()
        try:
            Capacidad = int(Capacidad_input)
            if Capacidad <= 0:
                print("La capacidad debe ser un número positivo.")
                continue
        except ValueError:
            print("La capacidad debe ser un número entero.")
            continue

        try:
            with sqlite3.connect("Database.db") as bd:
                cursor = bd.cursor()
                valores = {"nombreafi": NombreAFI, "descripcion":Descripcion,"fecha":Fecha_input, "capacidad": Capacidad}
                cursor.execute("INSERT INTO AFIS (NombreAFI, Descripcion, Fecha, Capacidad) VALUES(:nombreafi, :descripcion, :fecha, :capacidad)", valores)
                bd.commit()                
                clave_generada = cursor.lastrowid
                
                print("AFI ha sido registrada")
                print(f"Tu clave de AFI es: {clave_generada}")
                return
        except Error as e:
            print(f"Error de base de datos: {e}")
        except Exception as e:
            print(f"Error, motivo: {e}")

def RegistrarAlumno():
    while (True):
        nombre = input("Ingrese el nombre del alumno: ").strip()
        if not nombre:
            print("El nombre no puede estar vacío.")
            continue
        carrera = input("Ingrese la carrera del alumno: ").strip()
        if not carrera:
            print("La carrera no puede estar vacía.")
            continue
        telefono = input("Ingrese el teléfono del alumno: ").strip()
        if not telefono:
            print("El teléfono no puede estar vacío.")
            continue
        try:
            with sqlite3.connect("Database.db") as bd:
                cursor = bd.cursor()
                valores = {"nombre": nombre, "carrera":carrera ,"telefono": telefono}
                cursor.execute("INSERT INTO Alumnos (Nombre, Carrera, Telefono) VALUES(:nombre, :carrera, :telefono)", valores)
                bd.commit()                
                clave_generada = cursor.lastrowid
                
                print("Alumno ha sido registrado")
                print(f"Tu clave de Alumno es: {clave_generada}")
                return
        except Error as e:
            print(f"Error de base de datos: {e}")
        except Exception as e:
            print(f"Error, motivo: {e}")    
def ModificarAlumno():
    try:
        id_alumno = input("Ingrese el ID del alumno a modificar: ").strip()
        if not id_alumno.isdigit():
            print("El ID debe ser un número entero.")
            return
        id_alumno = int(id_alumno)

        with sqlite3.connect("Database.db") as bd:
            cursor = bd.cursor()
            cursor.execute("SELECT * FROM Alumnos WHERE IDAlumno = ?", (id_alumno,))
            alumno = cursor.fetchone()

            if alumno is None:
                print("No se encontró un alumno con ese ID.")
                return

            print(f"Alumno actual: Nombre: {alumno[1]}, Carrera: {alumno[2]}, Teléfono: {alumno[3]}")

            nuevo_nombre = input("Nuevo nombre (dejar en blanco para no cambiar): ").strip()
            nueva_carrera = input("Nueva carrera (dejar en blanco para no cambiar): ").strip()
            nuevo_telefono = input("Nuevo teléfono (dejar en blanco para no cambiar): ").strip()

            nuevo_nombre = nuevo_nombre if nuevo_nombre else alumno[1]
            nueva_carrera = nueva_carrera if nueva_carrera else alumno[2]
            nuevo_telefono = nuevo_telefono if nuevo_telefono else alumno[3]

            cursor.execute("""
                UPDATE Alumnos
                SET Nombre = ?, Carrera = ?, Telefono = ?
                WHERE IDAlumno = ?
            """, (nuevo_nombre, nueva_carrera, nuevo_telefono, id_alumno))
            bd.commit()

            print("Alumno modificado exitosamente.")
    except sqlite3.Error as e:
        print(f"Error de base de datos: {e}")


def ModificarAFI():
    try:
        clave_afi = input("Ingrese la clave del AFI a modificar: ").strip()
        if not clave_afi.isdigit():
            print("La clave debe ser un número entero.")
            return
        clave_afi = int(clave_afi)

        with sqlite3.connect("Database.db") as bd:
            cursor = bd.cursor()
            cursor.execute("SELECT * FROM AFIS WHERE ClaveAFI = ?", (clave_afi,))
            afi = cursor.fetchone()

            if afi is None:
                print("No se encontró una AFI con esa clave.")
                return

            print(f"AFI actual: Nombre: {afi[1]}, Descripción: {afi[2]}, Fecha: {afi[3]}, Capacidad: {afi[4]}")

            nuevo_nombre = input("Nuevo nombre (dejar en blanco para no cambiar): ").strip()
            nueva_descripcion = input("Nueva descripción (dejar en blanco para no cambiar): ").strip()
            nueva_fecha = input("Nueva fecha (YYYY-MM-DD HH:MM, dejar en blanco para no cambiar): ").strip()
            nueva_capacidad = input("Nueva capacidad (dejar en blanco para no cambiar): ").strip()

            nuevo_nombre = nuevo_nombre if nuevo_nombre else afi[1]
            nueva_descripcion = nueva_descripcion if nueva_descripcion else afi[2]
            nueva_fecha = nueva_fecha if nueva_fecha else afi[3]
            nueva_capacidad = int(nueva_capacidad) if nueva_capacidad.isdigit() else afi[4]

            cursor.execute("""
                UPDATE AFIS
                SET NombreAFI = ?, Descripcion = ?, Fecha = ?, Capacidad = ?
                WHERE ClaveAFI = ?
            """, (nuevo_nombre, nueva_descripcion, nueva_fecha, nueva_capacidad, clave_afi))
            bd.commit()

            print("AFI modificada exitosamente.")
    except sqlite3.Error as e:
        print(f"Error de base de datos: {e}")


def main():
    Crear_Base_Datos()
    while (True):
        try:
            print("------ MENU PRINCIPAL ------")
            print("1.- Alumnos")
            print("2.- Reportes")
            print("3.- Registrar una AFI")
            print("4.- Registrar un Alumno")
            print("5.- Modificar Alumno")
            print("6.- Modificar AFI")
            print("7.- Salir")
            opcion = int(input("Ingrese una opcion: "))
            if opcion == 1:
                Alumnos()
            elif opcion == 2:
                Reportes()
            elif opcion == 3:
                RegistrarAFI()
            elif opcion == 4:
                RegistrarAlumno() 
            elif opcion == 5:
                ModificarAlumno()
            elif opcion == 6:
                ModificarAFI()
            elif opcion == 7:
                print("Saliendo del programa...")
                break
        except ValueError:  
            print("Ingrese un valor numérico válido.")

if __name__ == "__main__":
    main()