import pandas as pd
import numpy as np
import os
from termcolor import colored

class Core:

    def __init__(self, customer,tipo_elemento):
        self.customer = customer
        self.elemento = tipo_elemento

    def menu(self):

        """
        Menu de incio de programa
        """
        os.system("clear")
        Core.enmarcar(self, frase='Datafill Tool',color='cyan', caracter="#")
        print(colored("Este tool crea los comandos necesarios para un comisionamiento","cyan"))
        print(colored("MML: crear, borrar, activar, bloquear","cyan"))
        print(colored("Para configurar por defecto actualize archivo: parametros.py\n","red"))

    def seleccionar_cliente(self):

        """
        Seleccionar nombre del cliente (Proveedor de servicios)
        """
        print(colored("Ingrese cliente: ","cyan"), end="")
        return input()

    def seleccionar_elemento(self,elemento_red):

        """
        Seleccion del elemento de red [MSS o MGW]
        Seleccion del nombre del elemento que contenga palabras MSS o MGW
        """
        if elemento_red == "":
            elemento_red = "MSS/MGW"
        elif elemento_red == "MSS":
            elemento_red = "Nombre_MSS"
        elif elemento_red == "MGW":
            elemento_red = "Nombre_MGW"

        print(colored(f"Ingrese elemento [ {elemento_red} ]: ","yellow"),end="")
        elemento = input().upper()

        # Seleecionar el tipo de elemento [MSS o MGW]
        if elemento in ["MSS", "MGW"]:
            return elemento

        # Verificacion del nombre del elemento que contenga MSS o MGW
        for row in ["MSS", "MGW"]:
            valor = elemento.find(row)
            if valor > -1:
                return elemento
        if valor == -1:
            return Core.seleccionar_elemento(self, elemento_red)

    def crear_directorio_trabajo(self,customer,elemento):

        """
        Se crea el directorio de trabajo con nombre del cliente, advierte en rojo si el directorio existe
        """
        #os.system("ls -dl */")
        path_ = os.getcwd()
        if not os.path.isdir(customer):
            print(colored(f'Creando directorio de Cliente: {customer}',"green"))
            os.mkdir(customer)
            os.chdir(customer)
            print(colored(f'Creando directorio del elemento: {elemento}',"green"))
            os.mkdir(elemento)
            os.chdir(elemento)
            directorio = os.getcwd()
        else:
            print(colored(f'Directorio de cliente previamente creado: {customer}',"yellow"))
            os.chdir(self.customer)
            if not os.path.isdir(self.elemento):
                print(colored(f'Creando directorio de elemento: {elemento}',"green"))
                os.mkdir(elemento)
                os.chdir(elemento)
                directorio = os.getcwd()
            else:
                print(colored(f'Directorio de elemento previamente creado: {elemento}',"yellow"))
                os.chdir(elemento)
                directorio = os.getcwd()
        os.chdir(path_)
        return directorio

    def seleccionar_file(self):

        """
        Seleccion del Excel de trabajo devolviendo lista de files xlsm
        """
        print("\n")
        lista = os.listdir()
        lista2 =[]
        for row in range(len(lista)):
            if lista[row].endswith("xlsm"):
                lista2.append(lista[row])
            elif lista[row].endswith("xlsx"):
                lista2.append(lista[row])
        print(colored("Archivos XLSM:","green"))
        for row in range(len(lista2)):
            print(f'[{row}] - {lista2[row]}')
        print(colored("Seleccione Datafill number: ","yellow"),end="")
        try:
            file = int(input())
            if file not in range(len(lista2)):
                return Core.seleccionar_file(self)
        except:
            return Core.seleccionar_file(self)
        return lista2[file]

    def cargar_datafill_index(self, archivo, valor):

        """
        Lectura del Datafill Index por version (valor). Devuelve el listado de hojas Excel
        """
        # Seleccion de las hojas a trabajar
        file = pd.read_excel(archivo,sheet_name="Index",header=7,usecols=range(1,7))
        if valor == "":
            valor = "nan"
        lista = []
        for index, row in file.iterrows():
            if str(file['Remarks/Comments'][index]) == str(valor):
                if str(file['SI No.'][index]) != "nan":
                    lista.append(file['Sheets'][index].strip())
        #print(lista)
        return lista

    def cargar_datafill_MML_Category(self, archivo, value):

        # Seleccion de las hojas a trabajar
        dataframe = pd.read_excel(archivo,sheet_name="Index",header=7,usecols=range(1,7))
        categoria = ""
        sub_categoria = []
        diccionario = {}
        if value == "":
            value = "nan"

        #for index, row in dataframe.iterrows():            print(index,row)
        flag = "vacio"
        for index, row in dataframe.iterrows():

            # Seleccionando la Categoria
            # Categoria tiene colum ['SI No.'] y ['Status'] vacios ('nan')
            if str(dataframe['SI No.'][index]) == "nan":
                if str(dataframe['Status'][index]) == "nan":

                    if flag == "vacio":
                        categoria = str(dataframe['Sheets'][index]).strip()
                        flag = "busy"
                    elif flag == "busy":
                        if len(sub_categoria) == 0:
                            categoria = str(dataframe['Sheets'][index]).strip()
                        elif len(sub_categoria) > 0:
                            diccionario[categoria] = sub_categoria.copy()
                            categoria = str(dataframe['Sheets'][index]).strip()
                            flag = "busy"
                            sub_categoria.clear()

            # Seleccionando la subcategoria u hojas que pertenecen a esa categoria
            elif str(dataframe['SI No.'][index]) != "nan":

                if str(dataframe['Sheets'][index]) != "nan":
                    # Se busca la version especificada en parametros
                    if value in str(dataframe['Remarks/Comments'][index]):
                        sub_categoria.append(dataframe['Sheets'][index].strip())
                    """if str(dataframe['Remarks/Comments'][index]) == str(value):
                        sub_categoria.append(dataframe['Sheets'][index].strip())"""
                #print(sub_categoria)

        if categoria !="" and len(sub_categoria) !=0:
            diccionario[categoria] = sub_categoria.copy()

        for row in diccionario: print(row,":\n", diccionario[row], "\n")
        #print("llaves del diccionario",diccionario.keys())
        return diccionario

    def cargar_datafill_sheet(self, archivo, hoja, accion, df_version):
        """
        Lectura de la hoja del Datafill, se devuelven llaves y lineas especificadas en accion
        """

        # Seleccion de la ubicacion de las llaves
        if hoja in ['MeasurementControl', 'Meas_ObjectLists']:
            header = 9
        elif hoja in ['plmn_parameters_msc_or_vlr', 'vlr_parameters']:
            header = 3
        else:
            header = 2

        dataframe = pd.read_excel(archivo, sheet_name=hoja, header=header)
        print("Tamaño del dataframe antes: ",dataframe.shape  )
        # llave indica que accion vamos a tomar como: CREATE, DELETE, UPDATE
        llave = dataframe.keys()[1]


        # Seleccionando lineas
        for index, row in dataframe.iterrows():

            #### and  dataframe['REMARKS'][index] != df_version
            if hoja not in ['tcp_ip_static_routes', 'tcp_ip_policy_route', 'plmn_parameters_msc_or_vlr', 'vlr_parameters']:
                if str(dataframe[llave][index]) not in accion and str(dataframe['REMARKS'][index]) != df_version:
                    dataframe.drop(index, inplace=True)
            else:
                if str(dataframe[llave][index]) != accion :
                    dataframe.drop(index, inplace=True)
            ##############
        #print(dataframe.keys())
        print("Tamaño del dataframe despues: ",dataframe.shape  )
        return dataframe


    def cargar_datafill_sheet_keys(self, archivo, hoja, accion,key,df_version):
        """
        Lectura de la hoja del Datafill, se devuelven llaves y lineas especificadas en accion
        Permite seleccionar campos por tupla en fila y columna
        key = numero de la columna
        accion = valor(es) a buscar dentro del numero de columna especificado
        """

        # Seleccion de la ubicacion de las llaves
        if hoja in ['MeasurementControl', 'Meas_ObjectLists']:
            header = 9
        else:
            header = 2

        dataframe = pd.read_excel(archivo, sheet_name=hoja, header=header)
        print("Tamaño del dataframe antes: ",dataframe.shape  )

        # llave indica que accion vamos a tomar como: CREATE, DELETE, UPDATE
        llave = dataframe.keys()[key]
        #print(llave)
        # Removiendo lineas indeseables
        for index, row in dataframe.iterrows():
            #### and  dataframe['REMARKS'][index] != df_version
            if str(dataframe[llave][index]) not in accion and str(dataframe['REMARKS'][index]) != df_version:
                dataframe.drop(index, inplace=True)
        #print(dataframe.keys())
        print("Tamaño del dataframe despues: ",dataframe.shape  )
        return dataframe

    def grabar_mml(self, llave, hoja, mml, accion):
        """
            mml = Graba la lista de comandos MML
            llave = Categoria definida en el menu a la que pertenece la hoja Excel
            hoja = Nombre de la hoja Excel
            acciones = Crear, Revisar, Activar
        """
        output_txt = f'{llave}_{hoja}_{accion}.TXT'
        print(colored(f"Grabando: {output_txt}",'blue'))
        with open(output_txt, mode = "a", encoding="utf-8") as file:
            for row in mml:
                row = str(row) + "\n"
                file.write(row)

    def enmarcar(self,frase, color, caracter):
        """
        Docstring for enmarcar
        :param frase: Frase dentro de la caja
        :param color: Color de la caja y contenido
        :param caracter: simbolo que se usa para enmarcar
        """
        marco1 = marco2 = ""

        for number in range(len(frase) + 4):
            marco1 = marco1 + caracter
        marco2 = f'{caracter} {frase} {caracter}'
        print(colored(f"\n{marco1}", color=color))
        print(colored(marco2, color=color))
        print(colored(marco1, color=color))

    def grabando(self, mss_dir, llave, hoja, mml, mml_activate ):
        """
        Grabando hoja en directorio
        """
        # Directorio antes de ir al nuevo directorio
        dir_antes = os.getcwd()

        # Grabando comandos ...
        os.chdir(mss_dir)
        os.chdir(llave)
        if mml != "":
            Core.grabar_mml(self, llave, hoja, mml,"CREAR")
        if mml_activate != "":
            Core.grabar_mml(self, llave, hoja, mml_activate,"REVISAR")
        # Regresando al directorio por
        os.chdir(dir_antes)

    def variable_llaves(self, dataframe):
        cont=0
        print( f'llaves = {dataframe.keys()}')
        for key0 in dataframe.keys():
            print( f"\'{key0}\', ")

        for key1 in [key0 for key0 in dataframe.keys()]:
            key2 = key1.split("-")
            if len(key2) > 1:
                print( f'{key2[-2]} = llaves[{cont}]')
            else:
                print( f'{key2[0]}= llaves[{cont}]')
            cont+=1

    def formar_mml(mml_command, parametro, valor, separador, comillas)-> str:
        """
            mml_command = String conteniendo el comando MML
            valor = valor en la hoja Excel
            parametro = nombre del parametro al que se asigna el valor
            separador = coma o punto y comillas, se considera si no existe
            comillas = ingreso o no de comillas ("\n")
        """


        # Aun cuando previamente se ha revisado que el valor sea diferente de vacío,
        # se vuelve a pedir para usar el else y añadir el separador

        if str(valor) == "0.0.0.0" :
            mml_command =  f'{mml_command}{separador}'
        elif str(valor) != "nan" and parametro != "":
            mml_command = f'{mml_command}{parametro}={comillas}{valor}{comillas}{separador}'
        elif str(valor) != "nan" and parametro == "":
            mml_command = f'{mml_command}{comillas}{valor}{comillas}{separador}'
        elif str(valor) == "nan" and parametro == "":
            mml_command =  f'{mml_command}{separador}'
        elif str(valor) == "nan" and ":" in separador:
            mml_command =  f'{mml_command}{separador}'
        elif str(valor) == "nan" and ";" in separador:
            mml_command =  f'{mml_command}{separador}'
        return mml_command


    ##############################
    ##  Redefiniendo funciones  ##
    ##############################

    def grabando_v2(self, mss_dir, llave, hoja, mml, accion ):
        """
        Grabando hoja en directorio
        mss_dir: Nombre del MSS
        llave: Categoria del Menu a la pertenece la hoja Excel
        hoja: Hoja Excel
        mml: Lista que contiene los comandos MML a grabar
        accion: Etiqueta para saber que contiene el file
        """
        # Directorio antes de ir al nuevo directorio
        dir_antes = os.getcwd()

        # Cambiando a directorio destino
        os.chdir(mss_dir)
        os.chdir(llave)

        # Grabando comandos ...
        Core.grabar_mml(self, llave, hoja, mml, accion=accion)
        # Regresando al directorio por

        # Regresando al directorio de ejecucion
        os.chdir(dir_antes)
