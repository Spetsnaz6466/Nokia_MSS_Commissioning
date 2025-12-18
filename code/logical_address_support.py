from core import *


class Logical_Address_Support(Core):
    """
    Contiene metodos para mss
    """

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        Lectura de hoja por condicon, creacion de comandos MML & salvado a archivo TXT
        archivo = Nombre del Datafill
        llave = Nombre de la categoria de comando por ejem: TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico, cliente, elemento
        """

        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        # hojas_categoria contiene las hojas bajo esta categoria
        hojas_categoria =  ['change_unit_info']
        if hoja not in hojas_categoria:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion="S-GRP2",key=5, df_version= df_version)
        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == 'change_unit_info':

            #-------------------------------# COMANDOS MML #-------------------------------#
            # ZUST CHANGE UNIT INFO:  ZUST:OMU,0:S-FLTY;
            #
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN0946065","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_INDEX', 'UNIT_GROUP', 'INFO_TRANSITION']

            # Asignacion de parametros
            UNIT_TYPE= llaves[2]
            UNIT_INDEX= llaves[3]
            UNIT_GROUP= llaves[4]
            INFO_TRANSITION= llaves[5]

            mml = []
            mml_activate = ["ZUSI:IPDU;"]

            # Contador de comandos
            cont=0

            for index, row in dataframe.iterrows():

                # ZUST CHANGE UNIT INFO
                # ZUST:OMU,0:S-FLTY;
                """
                    UST: <unit type>,
                    [<unit index> | <unit group>, <unit index>]:
                    <info transition>;
                """
                if str(dataframe[INFO_TRANSITION][index]) == 'S-GRP2':
                    mml_command = "ZUST:"
                    mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_TYPE][index], separador=",", comillas="")
                    mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[UNIT_INDEX][index], separador= ":",comillas= "")
                    mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[INFO_TRANSITION][index], separador= ";",  comillas="")
                    mml.append(mml_command)
                    cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
