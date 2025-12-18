from core import *

class Smsc_Analyses(Core):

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
        hojas = ['sms_routing_analysis', 'smsc_denial_analysis']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)

        # Dataframe Keys()
        #Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "sms_routing_analysis":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #            CF - MSC/VLR Digit Analysis Handling
            # CFI INTERROGATE ANALYSIS        :   ZCFI:TYPE=SMS;
            # CFE CREATE SMS ROUTING ANALYSIS :   ZCFE:PID=N,SAP=N,:SMSC=573103150030,SAN=COMCEL_SMS1,;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986207","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PROTOCOL_IDENTIFIER_-PID-', 'SERVICE_APPLICATION_PREFIX_-SAP-',
                      'SERVICE_APPLICATION_PREFIX_TYPE_-SAPTYPE-',  'SHORT_MESSAGE_SERVICE_CENTRE_ADDRESS_-SMSC-', 'TARIFF_CLASS_-TC-',
                      'SERVICE_APPLICATION_NAME_-SAN-', 'SUPPLEMENTARY_SERVICE_CODE_-SSCODE-']

            # Asignacion de parametros
            PID = llaves[2]
            SAP = llaves[3]
            SAPTYPE = llaves[4]
            SMSC = llaves[5]
            TC = llaves[6]
            SAN = llaves[7]
            SSCODE = llaves[8]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = ['ZCFI:TYPE=SMS;']
                clase = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # CFI INTERROGATE ANALYSIS
                    # ZCFI:TYPE=SMS;
                    """
                        CFI: TYPE=[<analysis type> | IMSI def]: [DIG=[<digits>
                        | ALL def] | SSCODE=[<supplementary service code><option> | ALL
                        def SAP=[<service application prefix><option> | ALL def],
                        SAPTYPE=[<service application prefix type><option> | N def] | PID=[<protocol
                        identifier><option> | ALL def]|NUMBER=<Prevented number msisdn>|ALL def],TON=[<Type of
                        number>|INT def][<output format> | LIMITED def];
                    """
                    if str(dataframe[PID][index]) != 'nan' :
                        mml_command_activate = "ZCFI:TYPE=SMS,"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SSCODE", valor=dataframe[SSCODE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SAP", valor=dataframe[SAP][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SAPTYPE", valor=dataframe[SAPTYPE][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="PID", valor=dataframe[PID][index],separador=";", comillas="")

                        mml_activate.append(mml_command_activate)


                    # CFE CREATE SMS ROUTING ANALYSIS
                    # ZCFE:PID=N,SAP=N,:SMSC=573103150030,SAN=COMCEL_SMS1,;
                    """
                        CFE:SSCODE=<supplementary service code><option>,
                        PID=<protocol
                        identifier>,
                        SAP=<service application prefix>,
                        SAPTYPE=[<service
                        application prefix type><option> | N def]:
                        ((SMSC=<short message
                        service centre address> | TC=<tariff class>)... | [SAN=<service
                        application name>])...;
                    """
                    if str(dataframe[PID][index]) != 'nan' :
                        mml_command = "ZCFE:"
                        mml_command = Core.formar_mml(mml_command, parametro="SSCODE", valor=dataframe[SSCODE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PID", valor=dataframe[PID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAP", valor=dataframe[SAP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAPTYPE", valor=dataframe[SAPTYPE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SMSC", valor=dataframe[SMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TC", valor=dataframe[TC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAN", valor=dataframe[SAN][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "smsc_denial_analysis":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #         CF - MSC/VLR Digit Analysis Handling
            # CFI INTERROGATE ANALYSIS :   ZCFI:TYPE=MO-DENY:DIG=ALL:;
            # CFL CREATE SMSC DENIAL   :   ZCFL:SMSC=0,DIRECTION=MO,DENYOBJ=HOME,:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986207","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'SHORT_MESSAGE_SERVICE_CENTRE_ADDRESS_-SMSC-',
                      'DIRECTION_OF_DENIAL_-DIRECTION-', 'DENIAL_OBJECT_-DENYOBJ-']

            # Asignacion de parametros
            SMSC = llaves[2]
            DIRECTION = llaves[3]
            DENYOBJ = llaves[4]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = ['ZCFI:TYPE=MO-DENY:DIG=ALL:;']

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # CFL CREATE SMSC DENIAL
                    # ZCFL:SMSC=0,DIRECTION=MO,DENYOBJ=HOME,:;
                    """
                        CFL: SMSC=<SMSC address>... ,
                        [<direction of denial> | MO  def],
                        DENYOBJ=[<denyobj> | ALL def];
                    """
                    if str( dataframe[SMSC][index] ) != "nan"  :
                        mml_command = "ZCFL:"
                        mml_command = Core.formar_mml(mml_command, parametro="SMSC", valor=dataframe[SMSC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DIRECTION", valor=dataframe[DIRECTION][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DENYOBJ", valor=dataframe[DENYOBJ][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
