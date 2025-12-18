from core import *

class Measurement(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """

        hojas = ['announcement_parameters', 'voice_announcement']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        #print(dataframe.keys())
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "_announcement_parameters":
            #-------------------------------# COMANDOS MML #-------------------------------#
            # RAA ADD ANNOUNCEMENT PARAMETER:            ZRAA:ANAM=PRECO,DEV=VAN,LCL=1;
            # RAL INTERROGATE ANNOUNCEMENT PARAMETER:    ZRAL:ANAM=PRECO;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99106917","green"))

            llaves = ['ANNOUNCEMENT_PARAMETER_NAME_-ANAM-', 'ANNOUNCEMENT_DEVICE_-DEV-',
                      'LISTENING_COUNT_LIMIT_-LCL-']

            ANAM   = llaves[0]
            DEV  = llaves[1]
            LCL = llaves[2]

            if accion == accion:
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():
                    mml_command = "ZRAA:"
                    mml_command_activate = "ZRAL:"

                    if dataframe[ANAM][index].strip() != "nan":
                        cont+=1
                        mml_command = Core.formar_mml(mml_command,parametro="ANAM",valor=dataframe[ANAM][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="ANAM",valor=dataframe[ANAM][index],separador=";",comillas="")

                        if dataframe[DEV][index] != "nan":
                            mml_command = Core.formar_mml(mml_command, valor=dataframe[DEV][index],separador=",",parametro="DEV",comillas="")
                            mml_command = Core.formar_mml(mml_command, valor=dataframe[LCL][index],separador=";",parametro="LCL",comillas="")

                        mml.append(mml_command)
                        mml_activate.append(mml_command_activate)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        elif hoja == "_voice_announcement":
            #-------------------------------# COMANDOS MML #-------------------------------#
            # RAC CREATE ANNOUNCEMENT:         ZRAC:SPR=100,DEV=VAN::AIND=100,ALLO=OND,ANAM=VANG1,AFIL=1983,:::;
            # RAM MODIFY ANNOUNCEMENT:         ZRAM:PHA=MAI,SPR=195,:AFIL=463&3461&V101&3462&V201;
            # RAI INTERROGATE ANNOUNCEMENT:    ZRAI:SPR=100;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99106917","green"))

            llaves = ['SPECIAL_ROUTE_NUMBER_-SPR-', 'ANNOUNCEMENT_DEVICE_-DEV-', 'ANNOUNCEMENT_-_ANNOUNCEMENT_INDEX_-AIND-',
                      'ANNOUNCEMENT_-_ALLOCATION_TYPE_-ALLO-', 'ANNOUNCEMENT_-_ANNOUNCEMENT_PARAMETER_NAME_-ANAM-',
                      'ANNOUNCEMENT_-_ANNOUNCEMENT_FILE_AND_VARIABLE_PART_-AFIL-', 'TG_TONE_TSL_-TONE-',  'TG_LISTENING_TIME_-LTIM-', 'ANNOUNCEMENT_STATE_-STATE-',
                      'ANNOUNCEMENT_PHASE_-PHA-']

            SPR   = llaves[0]
            DEV  = llaves[1]
            AIND = llaves[2]
            ALLO   = llaves[3]
            ANAM  = llaves[4]
            AFIL = llaves[5]
            TONE   = llaves[6]
            LTIM  = llaves[7]
            PHA = llaves[8]

            if accion == accion:
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():
                    mml_command = "ZRAC:"
                    mml_command_activate = "ZRAI:"

                    if dataframe[DEV][index] == "VAN":
                        cont+=1
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="SPR",valor= dataframe[SPR][index],separador=";",comillas="")
                        FLAG = dataframe[SPR][index]

                        if dataframe[DEV][index] != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="DEV", valor=dataframe[DEV][index],separador="::",comillas="")

                        if str(dataframe[AIND][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="AIND", valor=dataframe[AIND][index],separador=",",comillas="")

                        if str(dataframe[ALLO][index]) != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="ALLO", valor=dataframe[ALLO][index],separador=",",comillas="")

                        if dataframe[ANAM][index] != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="ANAM", valor=dataframe[ANAM][index],separador=",",comillas="")

                        if dataframe[AFIL][index] != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="AFIL", valor=dataframe[AFIL][index],separador=",:::;",comillas="")
                        mml.append(mml_command)
                        mml_activate.append(mml_command_activate)

                    elif str(dataframe[DEV][index]) == "nan":
                        cont+=1
                        mml_command = "ZRAM:"
                        mml_command = Core.formar_mml(mml_command,parametro="SPR", valor=FLAG,separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="PHA", valor=dataframe[PHA][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="AFIL", valor=dataframe[AFIL][index],separador=";",comillas="")
                        mml.append(mml_command)

                    elif dataframe[DEV][index] != "TG":
                        cont+=1
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,arametro="SPR", valor=dataframe[SPR][index],separador=";",pcomillas="")

                        if dataframe[DEV][index] != "nan":
                            mml_command = Core.formar_mml(mml_command,parametro="DEV",valor=dataframe[DEV][index],separador=":",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="TONE", valor=dataframe[TONE][index],separador=",",comillas="")
                            mml_command = Core.formar_mml(mml_command,parametro="LTIM",valor=dataframe[LTIM][index],separador="::;",comillas="")

                        mml.append(mml_command)
                        mml_activate.append(mml_command_activate)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
