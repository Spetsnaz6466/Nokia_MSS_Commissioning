from core import *
from mss import *
from termcolor import colored
from parametros import *

if __name__ == "__main__":

    # Instanciar Cliente y Tipo de elemento [MSS / MGW]
    elemento = Core(customer, elemento_core)
    elemento.menu()
    if customer == "":
        customer = elemento.seleccionar_cliente()
    if elemento_core == "":
        elemento_core = elemento.seleccionar_elemento(elemento_core)
    if elemento_name == "":
        elemento_name = elemento.seleccionar_elemento(elemento_core)

    # Crear directorio de trabajo: Cliente/[MSS, MGW]
    dir = elemento.crear_directorio_trabajo(customer,elemento_core)
    #print(colored(f"Directorio de trabajo: {dir}","green"))

    ###################################
    ##     Operaciones MSS - MML     ##
    ###################################

    # Instanciando MSS Seleccionado
    mss_instancia = MSS(customer, elemento_core, elemento_name)

    # Validar instantacion de la clase MSS
    mss_instancia.imprimir()

    # Crear directorio de trabajo con el nombre del elemento
    mss_dir = mss_instancia.crear_directorio_trabajo()
    print("directorio de trabajo de elemento: ", mss_dir)

    #Seleccionar Datafill con formato Excel
    archivo = mss_instancia.seleccionar_file()

    # Obtener Categorias y sus hojas relacionadas por version
    diccionario = mss_instancia.cargar_datafill_MML_Category(archivo, df_version)

    # Crear comandos
    output_txt = mss_instancia.crear_comando_mml(diccionario, archivo, accion,mss_dir,df_version)
    print(f'Se han creado {output_txt} comandos MML')
