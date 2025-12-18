from core import *

class Date_and_Time(Core):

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
        hojas =  ['sntp_configuration_handling', 'time_and_date_setting']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0


        # Cargando datafill con la caracteristica en accion
        if hoja in ['time_and_date_setting']:
            print("seleccionado")
            dataframe = Core.cargar_datafill_sheet_keys(self, archivo, hoja, accion=["OFF"], key=4,df_version= df_version)
        else:
            dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "sntp_configuration_handling":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            DC - Clock Handling
            # DCP DISPLAY SNTP CONFIGURATION       :   ZDCP;
            # DCF MODIFY SNTP CONFIGURATION        :   ZDCF:2:100:,
            # DCW MODIFY SNTP RELATED IP ADDRESSES :   ZDCW:2,"10.64.0.66":;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN70542712","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'IDETIFYING_THE_ADDRESS_USED_-ADDRESS_ID-',   'IP_ADDRESS_-ADDRESS-', 'POLL_INTERVAL_-POOL_INTERVAL-',
                      'MINIMUM_CORRECTED_CALENDAR_TIME_DIFFERENCE_-MINIMUM_CORRECTED_DIFFERENCE-']

            # Asignacion de parametros
            ADDRESS_ID = llaves[2]
            ADDRESS = llaves[3]
            POOL_INTERVAL = llaves[4]
            MINIMUM_CORRECTED_DIFFERENCE = llaves[5]

            # Directorio raíz donde se encuentra el documento Excel
            dir_antes = os.getcwd()

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = ['ZDCP;']
                clase = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # DCF MODIFY SNTP CONFIGURATION
                    # ZDCF:2:100:,
                    """
                        POLL INTERVAL <option>: MINIMUM CORRECTED DIFFERENCE <option>: SAFETY
                        LIMIT <option>;
                    """
                    if str(dataframe[POOL_INTERVAL][index]) != clase :
                        clase = str(dataframe[POOL_INTERVAL][index])
                        mml_command = "ZDCF:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[POOL_INTERVAL][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[MINIMUM_CORRECTED_DIFFERENCE][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # DCW MODIFY SNTP RELATED IP ADDRESSES
                    # ZDCW:2,"10.64.0.66":;
                    """
                        DCW: <hex_number> , <"IP-address" | "host name">;
                    """
                    if str(dataframe[ADDRESS][index]) != 'nan' :
                        mml_command = "ZDCW:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[POOL_INTERVAL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ADDRESS][index],separador=";", comillas="\"")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "time_and_date_setting":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #         DC - Clock Handling
            # DCS SET DATE, TIME AND SUMMER TIME   :
            # DCE SET TIMEZONE   :
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN70542712","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'DATE', 'TIME', 'SUMMER_TIME_-ST-',
                      'TIME_ZONE', 'DIRECTION', 'DIFFERENCE', 'DIRECTION_ZDCA', 'TIME_OFFSET_ZDCA' ]

            # Asignacion de parametros
            DATE= llaves[2]
            TIME= llaves[3]
            ST = llaves[4]
            TIME_ZONE= llaves[5]
            DIRECTION= llaves[6]
            DIFFERENCE= llaves[7]
            DIRECTION_ZDCA= llaves[8]
            TIME_OFFSET_ZDCA= llaves[9]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = ['ZDCD;']

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # DCS SET DATE, TIME AND SUMMER TIME
                    # ZDCS:2022-08-09,08-50-53:ST=OFF:;
                    """
                         DCS: <date> , <time> :
                        ST = <summer timer> ;
                    """
                    if str( dataframe[DATE][index] ) != "nan"  :
                        mml_command = "ZDCS:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[DATE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TIME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ST", valor=dataframe[ST][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
