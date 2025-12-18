from core import *

class Announcement(Core):

    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir,df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        df_version = version de datafill
        """

        hojas = ['announcement_parameters', 'voice_announcement']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion y df_version
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion,df_version)
        # Dataframe Keys()
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "announcement_parameters":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #             RA - Announcement Handling
            # RAA ADD ANNOUNCEMENT PARAMETER:            ZRAA:ANAM=PRECO,DEV=VAN,LCL=1;
            # RAL INTERROGATE ANNOUNCEMENT PARAMETER:    ZRAL:ANAM=PRECO;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99106917","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'ANNOUNCEMENT_PARAMETER_NAME_-ANAM-', 'ANNOUNCEMENT_DEVICE_-DEV-', 'MAXIMUM_LISTENER_GROUP_COUNT',
                      'LISTENING_COUNT_LIMIT_-LCL-', 'LISTENING_TIME_LIMIT_-LTL-',  'PHASE_TIME']

            # Variables
            ANAM = llaves[2]
            DEV = llaves[3]
            MAXIMUM_LISTENER_GROUP_COUNT= llaves[4]
            LCL = llaves[5]
            LTL = llaves[6]
            PHASE_TIME= llaves[7]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RAL INTERROGATE ANNOUNCEMENT PARAMETER:
                    # ZRAL:ANAM=PRECO;
                    """
                        RAL : [ ANAM = < announcement parameter name > | < all > def ];
                    """
                    if dataframe[ANAM][index].strip() != "nan":
                        mml_command_activate = "ZRAL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ANAM", valor= dataframe[ANAM][index], separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RAA ADD ANNOUNCEMENT PARAMETER:
                    # ZRAA:ANAM=PRECO,DEV=VAN,LCL=1;
                    """
                        RAA : ANAM = < announcement parameter name >,
                        DEV = < announcement device >,
                        [ LCL = < listening count limit > |
                        LTL = < listening time limit > ];
                    """
                    if dataframe[ANAM][index].strip() != "nan":
                        mml_command = "ZRAA:"
                        mml_command = Core.formar_mml(mml_command, parametro="ANAM", valor= dataframe[ANAM][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEV", valor= dataframe[DEV][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LCL", valor= dataframe[LCL][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LTL", valor= dataframe[LTL][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
                print(colored(f"Se han creado {cont} comandos MML", "green"))
                return cont

            if accion == "AUDIT":
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RAL INTERROGATE ANNOUNCEMENT PARAMETER:
                    # ZRAL:ANAM=PRECO;
                    """
                        RAL : [ ANAM = < announcement parameter name > | < all > def ];
                    """
                    if dataframe[ANAM][index].strip() != "nan":
                        mml_command_activate = "ZRAL:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="ANAM", valor= dataframe[ANAM][index], separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, accion="AUDIT" )
                print(colored(f"Se han creado {cont} comandos MML", "green"))
                return cont


        if hoja == "voice_announcement":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #                 RA - Announcement Handling
            # RAC CREATE ANNOUNCEMENT:         ZRAC:SPR=100,DEV=VAN::AIND=100,ALLO=OND,ANAM=VANG1,AFIL=1983,:::;
            # RAM MODIFY ANNOUNCEMENT:         ZRAM:PHA=MAI,SPR=195,:AFIL=463&3461&V101&3462&V201;
            # RAI INTERROGATE ANNOUNCEMENT:    ZRAI:SPR=100;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN99106917","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SPECIAL_ROUTE_NUMBER_-SPR-',  'PREANNOUNCEMENT_DEVICE_-PDEV-',
                      'ANNOUNCEMENT_DEVICE_-DEV-', 'POST_ANNOUNCEMENT_DEVICE_-ADEV-', 'TEXT_ANNOUNCEMENT_INDEX_-TXIND-',
                      'TEXT_ANNOUNCEMENT_TEXT_CONTENTS_-TXTEXT-', 'ANNOUNCEMENT_PHASE_-PHA-',  'DELETE_ANNOUNCEMENT_PHASE_-DEL-',
                      'PRE-ANNOUNCEMENT_-_ANNOUNCEMENT_INDEX_-AIND-',  'PRE-ANNOUNCEMENT_-_ALLOCATION_TYPE_-ALLO-',
                      'PRE-ANNOUNCEMENT_-_ANNOUNCEMENT_PARAMETER_NAME_-ANAM-',
                      'PRE-ANNOUNCEMENT_-_ANNOUNCEMENT_FILE_AND_VARIABLE_PART_-AFIL-', 'ANNOUNCEMENT_-_ANNOUNCEMENT_INDEX_-AIND-',
                      'ANNOUNCEMENT_-_ALLOCATION_TYPE_-ALLO-', 'ANNOUNCEMENT_-_ANNOUNCEMENT_PARAMETER_NAME_-ANAM-',
                      'ANNOUNCEMENT_-_ANNOUNCEMENT_FILE_AND_VARIABLE_PART_-AFIL-', 'POST-ANNOUNCEMENT_-_ANNOUNCEMENT_INDEX_-AIND-',
                      'POST-ANNOUNCEMENT_-_ALLOCATION_TYPE_-ALLO-', 'POST-ANNOUNCEMENT_-_ANNOUNCEMENT_PARAMETER_NAME_-ANAM-',
                      'POST-ANNOUNCEMENT_-_ANNOUNCEMENT_FILE_AND_VARIABLE_PART_-AFIL-', 'BEGINNING_TONE_-BTO-', 'TG_TONE_TSL_-TONE-',
                      'TG_LISTENING_TIME_-LTIM-', 'ANNOUNCEMENT_STATE_-STATE-']

            # Variables

            SPR = llaves[2]
            PDEV = llaves[3]
            DEV = llaves[4]
            ADEV = llaves[5]
            TXIND = llaves[6]
            TXTEXT = llaves[7]
            PHA = llaves[8]
            DEL = llaves[9]
            AIND0 = llaves[10]
            ALLO0 = llaves[11]
            ANAM0 = llaves[12]
            AFIL0 = llaves[13]
            AIND = llaves[14]
            ALLO = llaves[15]
            ANAM = llaves[16]
            AFIL = llaves[17]
            AIND1 = llaves[18]
            ALLO1 = llaves[19]
            ANAM1 = llaves[20]
            AFIL1 = llaves[21]
            BTO = llaves[22]
            TONE = llaves[23]
            LTIM = llaves[24]
            STATE = llaves[25]

            if 'CREATE' in accion:
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # RAI INTERROGATE ANNOUNCEMENT:
                    # ZRAI:SPR=100;
                    """
                        RAI: SPR = < special route >... ,
                        [ DEV = < announcement device > ]:
                        [ TXANN = < text announcement contents ];
                    """
                    if str(dataframe[DEV][index]) != "nan":
                        mml_command_activate = "ZRAI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="SPR",valor=dataframe[SPR][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # RAC CREATE ANNOUNCEMENT:        ---->> VAN
                    # ZRAC:SPR=100,DEV=VAN::AIND=100,ALLO=OND,ANAM=VANG1,AFIL=1983,:::;
                    """
                        RAC: SPR = < special route number >,
                        DEV = VAN: :
                        AIND = < announcement index >,
                        ALLO = < allocation type >,
                        ANAM = < announcement parameter name >,
                        AFIL = < announcement file and variable part >: :
                        [ BTO = < beginning tone > ];
                    """
                    if str(dataframe[DEV][index]) == "VAN":
                        mml_command = "ZRAC:"
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEV",valor=dataframe[DEV][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AIND",valor=dataframe[AIND][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALLO",valor=dataframe[ALLO][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANAM",valor=dataframe[ANAM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AFIL",valor=dataframe[AFIL][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BTO",valor=dataframe[BTO][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                        # RAM MODIFY ANNOUNCEMENT:
                        # ZRAM:PHA=MAI,SPR=195,:AFIL=463&3461&V101&3462&V201;
                        """
                            RAM: SPR = < special route number >,
                            PHA = < announcement phase >,
                            DEV = VAN:
                            [ AIND = < announcement index > |
                            ALLO = < allocation type > |
                            ANAM = < announcement parameter name > |
                            AFIL = < announcement file and variable part > ];
                        """
                        mml_command = "ZRAM:"
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PHA",valor=dataframe[PHA][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEV",valor=dataframe[DEV][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AFIL",valor=dataframe[AFIL][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1


                    # ZRAC:SPR=104,DEV=TG,::TONE=16,LTIM=10,;
                    """
                        RAC: SPR = < special route number >, DEV = TG: :
                        TONE = < tone tsl >,
                        LTIM = < listening time >: :
                        [ BTO = < beginning tone > ];
                    """
                    if str(dataframe[DEV][index]) == "TG":
                        mml_command = "ZRAC:"
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEV",valor=dataframe[DEV][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TONE",valor=dataframe[TONE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LTIM",valor=dataframe[LTIM][index],separador="::",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BTO",valor=dataframe[BTO][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                        # ZRAM:PHA=MAI,SPR=195,:AFIL=463&3461&V101&3462&V201;
                        """
                            RAM: SPR = < special route number >,
                            PHA = < announcement phase >, DEV = TG:
                            [ TONE = < tone tsl > |
                            LTIM = < listening time > ];
                        """
                        mml_command = "ZRAM:"
                        mml_command = Core.formar_mml(mml_command, parametro="SPR",valor=dataframe[SPR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PHA",valor=dataframe[PHA][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEV",valor=dataframe[DEV][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TONE",valor=dataframe[TONE][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LTIM",valor=dataframe[LTIM][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
