from core import *

class Signalling_Parameters(Core):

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
        hojas = ['map_error_alarm_thresholds', 'map_parameters', 'sccp_parameter_set',
                 'ss7_level_3_parameters', 'ss7_signalling_link_set_params', 'ss7_signalling_route_set_params']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        # print(dataframe.keys())
        # Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "map_error_alarm_thresholds":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                     OP - MAP Parameter Handling
            # OPQ INTERROGATE ERROR ALARM THRESHOLDS   :   ZOPQ:2:;
            # OPS SET ERROR ALARM THRESHOLDS    :   ZOPS:2:1:LOW=340,MEDIUM=500,HIGH=1000;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986558","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'MAP_OPERATION_CODE',
                      'MAP_OPERATION_CODE_NAME', 'MAP_PROTOCOL_VERSION_-VER-',
                      'THRESHOLD_LEVEL_LOW__-LOW-', 'THRESHOLD_LEVEL_MEDIUM__-MEDIUM-',
                      'THRESHOLD_LEVEL_HIGH_-HIGH-']

            # Asignacion de parametros
            MAP_OPERATION_CODE= llaves[2]
            MAP_OPERATION_CODE_NAME= llaves[3]
            VER = llaves[4]
            LOW = llaves[5]
            MEDIUM = llaves[6]
            HIGH = llaves[7]

            if accion == accion:
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clase = ""
                cont=0

                for index, row in dataframe.iterrows():

                    # OPQ INTERROGATE ERROR ALARM THRESHOLDS   :
                    # ZOPQ:2:;
                    """
                        OPQ: [<MAP operation code>|<all MAP operation codes> def];
                    """
                    if str(dataframe[MAP_OPERATION_CODE][index]) != 'nan' :
                        mml_command_activate = "ZOPQ:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[MAP_OPERATION_CODE][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # OPS SET ERROR ALARM THRESHOLDS    :
                    # ZOPS:2:1:LOW=340,MEDIUM=500,HIGH=1000;
                    """
                        OPS: [<MAP operation code>|<all MAP operation codes> def]:
                        [<MAP version>|<all allowed MAP versions> def]:
                        (LOW=<threshold level low>|
                        MEDIUM=<threshold level medium>|
                        HIGH=<threshold level high>)...;
                    """
                    if dataframe[VER][index] != 'nan' :
                        if dataframe[MAP_OPERATION_CODE][index] != clase  and str(dataframe[MAP_OPERATION_CODE][index]) != 'nan':
                            clase = dataframe[MAP_OPERATION_CODE][index]
                        mml_command = "ZOPS:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=clase ,separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[VER][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LOW",valor=dataframe[LOW][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MEDIUM",valor=dataframe[MEDIUM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HIGH",valor=dataframe[HIGH][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "map_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # OPH MODIFY OR INTERROGATE APPLICATION CONTEXT SPECIFIC DEFAULTS:        ZOPH:MODIFY:AC=1:VER=3:;
            # OPM MODIFY DEFAULT MAP PARAMETERS:
            # WVI INTERROGATE NETWORK AND NETWORK ELEMENT SPECIFIC NUMBER:   ZOPJ:DEF:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986558","green"))

             # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'OPERATION', 'APPLICATION_CONTEXT_-AC-',
                        'NAME_OF_APPLICATION_CONTEXT', 'EXTENSIONS_IN_USE_-EXT-',
                        'ALARM_0X1647_-ALARM1-', 'ALARM_0X2646_-ALARM2-',
                        'TRANSLATION_TYPE_-TTYPE-', 'DEVICE_MANAGEMENT_IN_USE_-DMWL-',
                        'MULTIMEDIA_IN_USE_-MMWL-', 'ANY_MEMBER_IN_USE_-AMWL-',
                        'MAP_PROTOCOL_VERSION_-VER-', 'SCCP_RETURN_OPTION_-SCCP-',
                        'ABORT_IN_OVERLOAD_CONTROL_-OLC-', 'STANDARD_OF_TCAP_-TCAP-',
                        'STANDARD_OF_SCCP_ADDRESS_-ADDR-',
                        'STANDARD_OF_OBJECT_IDENTIFIER_-OBID-',
                        'NUMBER_OF_AUTHENTICATION_SETS_1_-NAS1-',
                        'NUMBER_OF_AUTHENTICATION_SETS2_-NAS2-', 'MAP_OPERATION_CODE',
                        'MAP_OPERATION_CODE_NAME', 'TIMER_-SECONDS-', 'RESET_TIME_INTERVAL',
                        'MINIMUM_LIMIT']

            # Asignacion de parametros
            OPERATION= llaves[2]
            AC = llaves[3]
            NAME_OF_APPLICATION_CONTEXT= llaves[4]
            EXT = llaves[5]
            ALARM1 = llaves[6]
            ALARM2 = llaves[7]
            TTYPE = llaves[8]
            DMWL = llaves[9]
            MMWL = llaves[10]
            AMWL = llaves[11]
            VER = llaves[12]
            SCCP = llaves[13]
            OLC = llaves[14]
            TCAP = llaves[15]
            ADDR = llaves[16]
            OBID = llaves[17]
            NAS1 = llaves[18]
            NAS2 = llaves[19]
            MAP_OPERATION_CODE= llaves[20]
            MAP_OPERATION_CODE_NAME= llaves[21]
            SECONDS = llaves[22]
            RESET_TIME_INTERVAL= llaves[23]
            MINIMUM_LIMIT= llaves[24]


            if accion == accion:
                # Lista para almacenar comandos MML
                mml = []
                mml_review = ["ZOPJ:DEF:;", "ZOPA:::;", "ZOPP:4:;"]

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # OPH MODIFY OR INTERROGATE APPLICATION CONTEXT SPECIFIC DEFAULTS:
                    # ZOPH:MODIFY:AC=1:VER=3:;
                    """
                        OPH: MODIFY :
                        [AC=<application context> | <all application contexts> def] |
                        [EXT=<extensions in use> | <current> def]...:
                        [VER=<MAP version> | <current> def] |
                        [ALARM1=<alarm 0x1647> | <current> def] |
                        [ALARM2=<alarm 0x2646> | <current> def] |
                        [TTYPE=<translation type> <option> | 0 def>]...;
                    """
                    if str(dataframe[AC][index]) != 'nan' :
                        # Cabecera de comando MML de creacion / actualizacion / borrado segun corresponda
                        mml_command = "ZOPH:MODIFY:"
                        mml_command = Core.formar_mml(mml_command, parametro="AC",valor=dataframe[AC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EXT",valor=dataframe[EXT][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VER",valor=dataframe[VER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALARM1",valor=dataframe[ALARM1][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ALARM2",valor=dataframe[ALARM2][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TTYPE",valor=dataframe[TTYPE][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OPM MODIFY DEFAULT MAP PARAMETERS:
                    #
                    """
                        OPM: (SCCP=<SCCP return option>|
                        OLC=<abort in overload control>|
                        TCAP=<standard of TCAP><option> |
                        ADDR=<standard of SCCP address><option>|
                        OBID=<standard of object identifier><option>|
                        NAS1=<number of authentication sets 1>|
                        NAS2=<number of authentication sets 2>)...;
                    """
                    if str(dataframe[SCCP][index]) != 'nan' :
                        # Cabecera de comando MML de creacion / actualizacion / borrado segun corresponda
                        mml_command = "ZOPM:MODIFY:"
                        mml_command = Core.formar_mml(mml_command, parametro="SCCP",valor=dataframe[SCCP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OLC",valor=dataframe[OLC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TCAP",valor=dataframe[TCAP][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR",valor=dataframe[ADDR][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OBID",valor=dataframe[OBID][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAS1",valor=dataframe[NAS1][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAS2",valor= dataframe[NAS2][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_review )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "sccp_parameter_set":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            OC - SCCP Parameter Set Handling
            # OCI INTERROGATE SCCP SIGNALLING POINT PARAMETER SETS :   ZOCI:6;
            # OCC CREATE SCCP SIGNALLING POINT PARAMETER SET       :   ZOCC:3,3GPAR:;
            # OCM MODIFY SCCP SIGNALLING POINT PARAMETER SET       :   ZOCM:0:8,600;
            #
            # OCJ INTERROGATE SCCP SUBSYSTEM PARAMETER SETS        :   ZOCJ:0;
            # OCA CREATE SCCP SUBSYSTEM PARAMETER SET              :   ZOCA:10,ITU-T;
            # OCN MODIFY SCCP SUBSYSTEM PARAMETER SET              :   ZOCN:0:1,90;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986488","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NAME', 'PARAMETER_SET_NUMBER',
                      'PARAMETER_SET_TYPE', 'PARAMETER_NUMBER', 'PARAMETER_VALUE',
                      'PARAMETER_NAME']

            # Asignacion de parametros
            PARAMETER_SET_NAME= llaves[2]
            PARAMETER_SET_NUMBER= llaves[3]
            PARAMETER_SET_TYPE= llaves[4]
            PARAMETER_NUMBER= llaves[5]
            PARAMETER_VALUE= llaves[6]
            PARAMETER_NAME= llaves[7]

            if accion == accion:
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():


                    # OCI INTERROGATE SCCP SIGNALLING POINT PARAMETER SETS
                    # ZOCI:6;
                    """
                        OCI: [ [<signalling point parameter numbers>... |
                        <all parameter sets> def] |
                        <signalling point parameter set name>; ] ;
                    """
                    if str(dataframe[PARAMETER_SET_TYPE][index]) == "SP" :
                        if str(dataframe[PARAMETER_SET_NUMBER][index]) != clave:
                            clave = str(dataframe[PARAMETER_SET_NUMBER][index])
                            mml_command_activate = "ZOCI:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=";", comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1

                            # OCC CREATE SCCP SIGNALLING POINT PARAMETER SET
                            # ZOCC:3,3GPAR:;
                            """
                                OCC: [<signalling point parameter set number> | <next free number> def],
                                <signalling point parameter set name> ;
                            """
                            mml_command = "ZOCC:"
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NAME][index],separador=";", comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # OCM MODIFY SCCP SIGNALLING POINT PARAMETER SET
                    # ZOCM:0:8,600;
                    """
                        OCM: (<signalling point parameter set number> |
                        <signalling point parameter set name>) :
                        <parameter number>, <parameter value>;
                    """
                    if str(dataframe[PARAMETER_SET_NUMBER][index]) != "nan" and str(dataframe[PARAMETER_SET_TYPE][index]) == "SP" :
                        mml_command = "ZOCM:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_VALUE][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # OCJ INTERROGATE SCCP SUBSYSTEM PARAMETER SETS
                    # ZOCJ:0;
                    """
                        OCJ: [ [<subsystem para set numbers>... | <all parameter sets>def ] |
                        <subsystem parameter set name>; ] ;
                    """
                    if str(dataframe[PARAMETER_SET_TYPE][index]) == "SS" :
                        if str(dataframe[PARAMETER_SET_NUMBER][index]) != clave:
                            clave = str(dataframe[PARAMETER_SET_NUMBER][index])
                            mml_command_activate = "ZOCJ:"
                            mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=";", comillas="")
                            mml_activate.append(mml_command_activate)
                            cont+=1

                            # OCA CREATE SCCP SUBSYSTEM PARAMETER SET
                            # ZOCA:10,ITU-T;
                            """
                                OCA: [<subsystem parameter set number> | <next free number> def],
                                <subsystem parameter set name> ;
                            """
                            mml_command = "ZOCA:"
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                            mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NAME][index],separador=";", comillas="")
                            mml.append(mml_command)
                            cont+=1

                    # OCN MODIFY SCCP SUBSYSTEM PARAMETER SET              :
                    # ZOCN:0:1,90;
                    """
                        OCN: (<subsystem parameter set number> |
                        <subsystem parameter set name>) :
                        <parameter number>, <parameter value> ;
                    """
                    if str(dataframe[PARAMETER_SET_NUMBER][index]) != "nan" and str(dataframe[PARAMETER_SET_TYPE][index]) == "SS" :
                        mml_command = "ZOCN:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_VALUE][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_level_3_parameters":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            NM - CCS7 Level 3 Parameters Handling
            # ZNMM, ZNMC
            # NMI INTERROGATE CCS7 LEVEL 3 PARAMETERS     :   ZNMI:D,N:;
            # NMM MODIFY CCS7 LEVEL 3 PARAMETER           :   ZNMM:A:A3=RES;
            # NMC MODIFY CCS7 NETWORK SPECIFIC PARAMETER  :    -----------------------------
            # NMO INTERROGATE CCS7 NETWORK SPECIFIC PARAMETERS   :
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986394","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'NETWORK', 'PARAMETER_GROUP',
                      'PARAMETER_GROUP_NAME', 'PARAMETER_INDEX', 'PARAMETER_NAME',
                      'PARAMETER_VALUE']

            # Asignacion de parametros
            NETWORK= llaves[2]
            PARAMETER_GROUP= llaves[3]
            PARAMETER_GROUP_NAME= llaves[4]
            PARAMETER_INDEX= llaves[5]
            PARAMETER_NAME= llaves[6]
            PARAMETER_VALUE= llaves[7]


            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = ""
                NA0 = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    cont+=1

                    # NMI INTERROGATE CCS7 LEVEL 3 PARAMETERS
                    # ZNMI:D,N:;
                    """
                        NMI: [ < parameter group > | < all > def ] ... ,
                        [ < display mode > | N def ] ;
                    """
                    if str(dataframe[PARAMETER_GROUP][index]) != clave and str(dataframe[NETWORK][index]) == 'nan' :
                        clave = str(dataframe[PARAMETER_GROUP][index])
                        mml_command_activate = "ZNMI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=",N;", comillas="")
                        mml_activate.append(mml_command_activate)

                    # NMM MODIFY CCS7 LEVEL 3 PARAMETER
                    # ZNMM:A:A3=RES;
                    """
                        NMM: < parameter group > :
                        ( < parameter name > = < parameter value > ) ;
                    """
                    if str(dataframe[PARAMETER_GROUP][index]) == clave and str(dataframe[PARAMETER_VALUE][index]) != 'nan' :
                        mml_command = "ZNMM:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_GROUP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_NAME][index],separador="=", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_VALUE][index],separador=";", comillas="")
                        mml.append(mml_command)

                    # NMO INTERROGATE CCS7 NETWORK SPECIFIC PARAMETERS
                    # ZNMO:NA0,J,N;
                    """
                        NMO: [ < network > | < all > def ] ... ,
                        [ < parameter group > | < all > def ] ... ,
                        [ < display mode > | N def ] ;
                    """
                    if str(dataframe[NETWORK][index]) != 'nan' and str(dataframe[PARAMETER_GROUP][index]) != NA0:
                        NA0 = str(dataframe[PARAMETER_GROUP][index])
                        mml_command_activate = "ZNMO:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[NETWORK][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=",N;", comillas="")
                        mml_activate.append(mml_command_activate)

                    # NMC MODIFY CCS7 NETWORK SPECIFIC PARAMETER
                    # ZNMC:NA0:J:J0=INT:;
                    """
                        NMC: < network > :
                        < parameter group >:
                        ( < parameter name > = < parameter value > ) ;
                    """
                    if str(dataframe[NETWORK][index]) != 'nan' and str(dataframe[PARAMETER_NAME][index]) != 'nan' :
                        NA0 = str(dataframe[PARAMETER_GROUP][index])
                        mml_command = "ZNMC:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[NETWORK][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_NAME][index],separador="=", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_VALUE][index],separador=":;", comillas="")
                        mml.append(mml_command)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_signalling_link_set_params":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #         NO - Signalling Link Parameter Handling
            # NOI INTERROGATE SIGNALLING LINK PARAMETER SETS :   ZNOI:0,A;
            # NOC CREATE SIGNALLING LINK PARAMETER SET       :
            # NOM MODIFY SIGNALLING LINK PARAMETER SET       :   ZNOM:0,,A:A0,STANDARD:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986413","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NAME', 'PARAMETER_SET_NUMBER', 'PARAMETER_GROUP',
                      'PARAMETER_NUMBER', 'PARAMETER_VALUE',   'PARAMETER_NAME']

            # Asignacion de parametros
            PARAMETER_SET_NAME= llaves[2]
            PARAMETER_SET_NUMBER= llaves[3]
            PARAMETER_GROUP= llaves[4]
            PARAMETER_NUMBER= llaves[5]
            PARAMETER_VALUE= llaves[6]
            PARAMETER_NAME= llaves[7]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = "";  NA0 = ""; name = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    cont+=1

                    # NOI INTERROGATE SIGNALLING LINK PARAMETER SETS
                    # ZNOI:0,A;
                    """
                        NOI: [ <signalling link parameter set number>... | <all> def ],
                        [ <parameter groups>... | <all> def ],
                        [ <display mode> | <all> def ];
                    """
                    if str(dataframe[PARAMETER_GROUP][index]) != clave :
                        clave = str(dataframe[PARAMETER_GROUP][index])
                        NA0   = str(dataframe[PARAMETER_SET_NUMBER][index])
                        mml_command_activate = "ZNOI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=",Y;", comillas="")
                        mml_activate.append(mml_command_activate)

                    # NOC CREATE SIGNALLING LINK PARAMETER SET
                    # ZNOC:;
                    """
                        NOC: [ <signalling link parameter set number> |
                        <next free parameter set number> def ],
                        [ <signalling link parameter set name> ];
                    """
                    if str(dataframe[PARAMETER_SET_NAME][index]) != name  :
                        name = str(dataframe[PARAMETER_SET_NAME][index])
                        mml_command = "ZNOC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NAME][index],separador=";", comillas="")
                        mml.append(mml_command)

                    # NOM MODIFY SIGNALLING LINK PARAMETER SET
                    # ZNOM:0,,A:A0,STANDARD:;
                    """
                        NOM: [ <signalling link parameter set number> ],
                        [ <signalling link parameter set name> ],
                        <parameter group>:
                        <parameter number>, <parameter value>;
                    """
                    if str(dataframe[PARAMETER_SET_NAME][index]) != 'nan' :
                        mml_command = "ZNOM:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_SET_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_VALUE][index],separador=";", comillas="")
                        mml.append(mml_command)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "ss7_signalling_route_set_params":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #         NN - Signalling Route Set Parameter Handling
            # NNI INTERROGATE SIGNALLING ROUTE SET PARAMETER SETS :   ZNNI:0,A;
            # NNC CREATE SIGNALLING ROUTE SET PARAMETER SET       :
            # NNM MODIFY SIGNALLING ROUTE SET PARAMETER SET       :   ZNNM:0,ITU-T,A:A0=8:;

            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986401","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NAME', 'PARAMETER_SET_NUMBER', 'PARAMETER_GROUP', 'PARAMETER_IDENTIFIER',
                      'PARAMETER_VALUE', 'PARAMETER_NAME' ]

            # Asignacion de parametros
            PARAMETER_SET_NAME= llaves[2]
            PARAMETER_SET_NUMBER= llaves[3]
            PARAMETER_GROUP= llaves[4]
            PARAMETER_IDENTIFIER= llaves[5]
            PARAMETER_VALUE= llaves[6]
            PARAMETER_NAME= llaves[7]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = "";  NA0 = ""; name = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    cont+=1

                    # NNI INTERROGATE SIGNALLING ROUTE SET PARAMETER SETS
                    # ZNNI:0,A;
                    """
                        NNI: [ <signalling route set parameter set numbers>... | <all> def ],
                        [ <parameter group>... | <all> def ],
                        [ <display mode> | N def ];
                    """
                    if str(dataframe[PARAMETER_GROUP][index]) != clave or str(dataframe[PARAMETER_SET_NUMBER][index]) != NA0:
                        clave = str(dataframe[PARAMETER_GROUP][index])
                        NA0   = str(dataframe[PARAMETER_SET_NUMBER][index])
                        mml_command_activate = "ZNNI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=",Y;", comillas="")
                        mml_activate.append(mml_command_activate)


                    # NNC CREATE SIGNALLING ROUTE SET PARAMETER SET
                    # ZNNC:;
                    """
                        NNC: [ <signalling route set parameter set number> |
                        <next free parameter set number> def ],
                        <signalling route set parameter set name>;
                    """
                    if str(dataframe[PARAMETER_SET_NAME][index]) != name  :
                        name = str(dataframe[PARAMETER_SET_NAME][index])
                        mml_command = "ZNNC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_SET_NAME][index],separador=";", comillas="")
                        mml.append(mml_command)

                    # NNM MODIFY SIGNALLING ROUTE SET PARAMETER SET
                    #  ZNNM:0,ITU-T,A:A0=8:;
                    """
                        NNM: [ <signalling route set parameter set number> ],
                        [ <signalling route set parameter set name> ],
                        <parameter group>:
                        <parameter number> = <parameter value>;
                    """
                    if str(dataframe[PARAMETER_SET_NAME][index]) != 'nan' :
                        mml_command = "ZNNM:"
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_SET_NUMBER][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_SET_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_GROUP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_IDENTIFIER][index],separador="=", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="",valor=dataframe[PARAMETER_VALUE][index],separador=":;", comillas="")
                        mml.append(mml_command)

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
