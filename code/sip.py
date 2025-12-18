from core import *


class SIP(Core):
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
        hojas_categoria =  ['sip_address_modification']
        if hoja not in hojas_categoria:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "sip_address_modification":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # ZJIC CREATE SIP ADDRESS:
            #    ZJIC:GISU,0::REALM=NON-REALM,INTTYPE=NNI,PORT=5060,TRANSPORT=UDP/TCP:IP="10.40.119.193":;
            # JII INTERROGATE SIP ADDRESSES:   ZJII:GISU,0:ID=0;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN05227808","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'UNIT_TYPE', 'UNIT_ID', 'REALM_NAME',   'INTERFACE_TYPE', 'TRANSPORT', 'PORT', 'IP_ADDRESSES',
                      'SCTP_IP_ADDRESSES_NON-MULTI-HOMED',
                      'SCTP_IP_ADDRESSES_MULTI-HOMED_PRIMARY',
                      'SCTP_IP_ADDRESSES_MULTI-HOMED_SECONDARY',
                      'SCTP_PARAMETER_SET_NUMBER_-SCTPPSN-',
                      'SIP_INTERFACE_ID',
                      'INTERFACE_TYPE_-INTTYPE-',
                      'ID_OF_THE_SIP_LISTENING_POINT_-ID-']

            # Asignacion de parametros
            UNIT_TYPE= llaves[2]
            UNIT_ID= llaves[3]
            REALM_NAME= llaves[4]
            INTERFACE_TYPE= llaves[5]
            TRANSPORT= llaves[6]
            PORT= llaves[7]
            IP_ADDRESSES= llaves[8]
            MULTI = llaves[9]
            SCTP_IP_ADDRESSES_MULTI = llaves[10]
            SCTP_IP_ADDRESSES_MULTI = llaves[11]
            SCTPPSN = llaves[12]
            SIP_INTERFACE_ID= llaves[13]
            INTTYPE = llaves[14]
            ID = llaves[15]


            # Directorio raíz donde se encuentra el documento Excel
            dir_antes = os.getcwd()

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []

                # Cabecera de comando MML de creacion / actualizacion / borrado segun corresponda
                if accion == "CREATE":
                    # Contador de comandos
                    cont=0
                    gisu0 = ""

                for index, row in dataframe.iterrows():

                    # JII INTERROGATE SIP ADDRESSES:
                    # ZJII:GISU,0:ID=0;
                    """
                        JII:[<UNIT TYPE>],[<UNIT ID>]:[REALM=<REALM NAME>]|[ID=<Listening point ID>];
                    """
                    if str(dataframe[UNIT_ID][index]) != gisu0 :
                        gisu0 = str(dataframe[UNIT_ID][index])
                        mml_command_activate = "ZJII:"
                        mml_command_activate= Core.formar_mml(mml_command_activate, parametro="",valor= dataframe[UNIT_TYPE][index],separador=",",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate, parametro="", valor=dataframe[UNIT_ID][index],separador=":",comillas="")
                        mml_command_activate= Core.formar_mml(mml_command_activate, parametro="REALM", valor=dataframe[REALM_NAME][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZJIC:GISU,0::REALM=NON-REALM,INTTYPE=NNI,PORT=5060,TRANSPORT=UDP/TCP:IP="10.40.119.193":;
                    """
                        JIC:<UNIT TYPE>,<UNIT ID>::
                        [REALM=<Realm name>|<NON-REALM>def],
                        <INTTYPE=NNI>,
                        <TRANSPORT=UDP/TCP|SCTP>,
                        [PORT=<Local port>|<5060>def]:
                        [IP=<IP address for UDP/TCP>]|
                        [[NMHIP=<Non-MH SCTP IP address>]|
                        [PRIIP=<Primary MH SCTP IP address>,
                        SECIP=<Secondary MH SCTP IP address>]]:
                        [SCTPPSN=<SCTP parameter set number>];
                    """
                    if dataframe[UNIT_TYPE][index] in ["GISU"] :
                        mml_command = "ZJIC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[UNIT_TYPE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[UNIT_ID][index], separador="::", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REALM", valor=dataframe[REALM_NAME][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INTTYPE", valor=dataframe[INTTYPE][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRANSPORT", valor=dataframe[TRANSPORT][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT", valor= dataframe[PORT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IP", valor=dataframe[IP_ADDRESSES][index], separador=":", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="SCTPPSN", valor=dataframe[SCTPPSN][index], separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando_v2(self, mss_dir, llave, hoja, mml, "CREAR" )
            Core.grabando_v2(self, mss_dir, llave, hoja, mml_activate, "REVISAR" )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
