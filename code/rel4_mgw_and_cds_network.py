from core import *

class Rel4_MGW_and_CDS_Network(Core):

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
        hojas =  ['mgw_creation', 'mgw_fullmeshed_subnetwork', 'mgw_interconnection', 'mgw_parameter_set']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        # Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "mgw_creation":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #            JG - Media Gateway Data Handling for MSS
            # JGI INTERROGATE MGW :   ZJGI:MODE=0:MGWID=0;
            # JGC CREATE MGW      :   ZJGC:ADDR="10.40.119.67",MGWID=0,PORT=8015,NAME=MGVE4MSVE2V00:IPDUIDX=3:AESA="E-573103150086",LBCU=170,NBR=3,MODE=H248SCTP,REGA=Y,NETWDEL=5:USEPARS=0,DEFPARS=0;
            # JGM MODIFY MGW      :
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01174302","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'MGW_DOMAIN_NAME_-DMN-', 'MGW_IP_ADDRESS_-ADDR-',
                      'PORT_NUMBER_-PORT-',  'MGW_NAME_-NAME-',
                    'MGW_ID_-MGWID-', 'MGW_TYPE_-MGWTYP-', 'ROUTE_NUMBER_-ROU-',
                    'CTRL_UNIT_TYPE_-UTYP-', 'CTRL_UNIT_INDEX_-UINX-',
                    'PRIMARY_CTRL_ADDRESS_-UADDR-', 'SECONDARY_CTRL_ADDRESS_-UADDRSEC-',
                    'ATM_END_SYSTEM_ADDRESS_-AESA-', 'LOCAL_BCU-ID_-LBCU-',
                    'IP-ATM_TRUNK_CAPABILITY_-IPATM-', 'REGISTRATION_-REGA-',
                    'REGISTRATION_METHOD_-METD-', 'DELAY_-DELAY-',
                    'TONE_GENERATOR_HANDLING_INDICATOR_-HNDLTONE-', 'TRANSPORT_TYPE_-TTY-',
                    'SCTP_PARAMETER_SET_NUMBER_-NBR-', 'THROUGH-CONNECTION_CAPABILITY_-TCCAP-',
                    'THROUGH-CONNECTION_CONTROL_-TCCTR-', 'VIRTUAL_MSC_ID_-VMSCID-',
                    'CODEC_MODIFICATION_CAPABILITY_-CMC-', 'TIMER_VALUE_FOR_NETWORK_DELAY_-NETWDEL-',
                    'UDI_ROUTE_NUMBER_-UDI-',   'AUDIO_ROUTE_NUMBER_-AUD-', 'SPEECH_ROUTE_NUMBER_-SPE-',
                    'PARAMETER_SET_ATTACHMENT_METHOD_-USEPARS-', 'DEFAULT_PARAMETER_SET_INDEX_-DEFPARS-',
                    'SCTP_MODE_-MODE-',  'IPDU_INDEX', 'MODIFY_CONTROL_UNIT_DATA_-MODCTRL-',
                    'MODIFY_IPDU_INDEX_-MODIPDU-', 'LOCAL_PORT', 'AUDIT_STATUS',
                    'UNIT_POOL_INDEX_-UPOOL-', 'REGISTRATION_STATUS', 'HIDDEN'      ]

            # Asignacion de parametros
            DMN = llaves[2]
            ADDR = llaves[3]
            PORT = llaves[4]
            NAME = llaves[5]
            MGWID = llaves[6]
            MGWTYP = llaves[7]
            ROU = llaves[8]
            UTYP = llaves[9]
            UINX = llaves[10]
            UADDR = llaves[11]
            UADDRSEC = llaves[12]
            AESA = llaves[13]
            LBCU = llaves[14]
            IPATM = llaves[15]
            REGA = llaves[16]
            METD = llaves[17]
            DELAY = llaves[18]
            HNDLTONE = llaves[19]
            TTY = llaves[20]
            NBR = llaves[21]
            TCCAP = llaves[22]
            TCCTR = llaves[23]
            VMSCID = llaves[24]
            CMC = llaves[25]
            NETWDEL = llaves[26]
            UDI = llaves[27]
            AUD = llaves[28]
            SPE = llaves[29]
            USEPARS = llaves[30]
            DEFPARS = llaves[31]
            MODE = llaves[32]
            IPDU_INDEX= llaves[33]
            MODCTRL = llaves[34]
            MODIPDU = llaves[35]
            LOCAL_PORT= llaves[36]
            AUDIT_STATUS= llaves[37]
            UPOOL = llaves[38]
            REGISTRATION_STATUS= llaves[39]
            HIDDEN= llaves[40]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # JGI INTERROGATE MGW
                    # ZJGI:MODE=0:MGWID=0;
                    """
                        JGI:( MODE =(<Information mode> | 0 def):
                        NAME = <MGW name> |
                        MGWID = <MGW index number> |
                        AESA = <ATM end system address> |
                        PARSET = <PARAM SET index> |
                        IPDUIDX = <IPDU index>    );
                    """
                    if str(dataframe[NAME][index]) != 'nan' :
                        mml_command_activate = "ZJGI:MODE=0:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="MGWID",valor=dataframe[MGWID][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # JGC CREATE MGW
                    # ZJGC:ADDR="10.40.119.67",MGWID=0,PORT=8015,NAME=MGVE4MSVE2V00:IPDUIDX=3:AESA="E-573103150086",LBCU=170,NBR=3,MODE=H248SCTP,REGA=Y,NETWDEL=5:USEPARS=0,DEFPARS=0;
                    """
                        JGC:( ( DMN = <MGW domain name>,
                        ADDR = <MGW address>,
                        MGWID = <MGW index number>,)
                        PORT = <PORT number>,
                        NAME = <MGW name>:
                        ( HIDDEN = <hidden parameter>:)
                        IPDUIDX = <IPDU index>:

                        AESA = <ATM end system address>,
                        LBCU = <local BCU-ID>,
                        UTYP = <CTRL unit type>,
                        UINX = <CTRL unit index>,
                        UADDR = <CTRL unit primary address>,
                        ( UADDRSEC = <CTRL unit secondary address>,
                        TTY = <SCTP def | TCP>,
                        NBR = <SCTP parameter set number>,
                        MODE = <H248SCTP def | H248TCP | HIDDENTCP | NOH248REQREP>,
                        REGA = <registration allowance>,
                        VMSCID = <virtual MSC index number> <option>,

                        NETWDEL = <timer value for network delay>:)
                        USEPARS = <parameter set attachment method>,
                        DEFPARS = <default parameter set index>          );
                    """
                    if str(dataframe[ADDR][index]) != 'nan' :
                        mml_command = "ZJGC:"
                        mml_command = Core.formar_mml(mml_command, parametro="DMN",valor=dataframe[DMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR",valor=dataframe[ADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="MGWID",valor=dataframe[MGWID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT",valor=dataframe[PORT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPDUIDX",valor=dataframe[IPDU_INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AESA",valor=dataframe[AESA][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="LBCU",valor=dataframe[LBCU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UTYP",valor=dataframe[UTYP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UINX",valor=dataframe[UINX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UADDR",valor=dataframe[UADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UADDRSEC",valor=dataframe[UADDRSEC][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="TTY",valor=dataframe[TTY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NBR",valor=dataframe[NBR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MODE",valor=dataframe[MODE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REGA",valor=dataframe[REGA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VMSCID",valor=dataframe[VMSCID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NETWDEL",valor=dataframe[NETWDEL][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="USEPARS",valor=dataframe[USEPARS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFPARS",valor=dataframe[DEFPARS][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # JGM MODIFY MGW
                    #
                    """
                        JGM:( ( NAME = <MGW name> | MGWID = <MGW ID> ):
                        [ DMN = <MGW domain name> | ADDR = <MGW address> ],
                        PORT = <port number>:
                        MODCTRL = <modify control unit> | MODIPDU = <modify IPDU index>:
                        UTYP = <CTRL unit type>,
                        UINX = <CTRL unit index>,
                        UADDR = <CTRL unit primary address>,
                        UADDRSEC = <CTRL unit secondary address>,
                        IPDUIDX = <IPDU index>:
                        ROU = <route number>,
                        AESA = <ATM end system address>,
                        LBCU = <local BCU-ID>,
                        REGA = <Y | N> <option>,
                        VMSCID = <virtual MSC index number>,
                        TTY = <SCTP | TCP >,
                        NBR = <SCTP parameter set number>,
                        MODE = <H248TCP | HIDDENTCP | NOH248REQREP | H248SCTP>,
                        NETWDEL = <timer value for network delay>:
                        USEPARS = <parameter set attachment method>,
                        DEFPARS = <default parameter set index>
                        );
                    """
                    if str(dataframe[ADDR][index]) != 'nan' :
                        mml_command = "ZJGM:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MGWID",valor=dataframe[MGWID][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DMN",valor=dataframe[DMN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADDR",valor=dataframe[ADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT",valor=dataframe[PORT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MODCTRL",valor=dataframe[MODCTRL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MODIPDU",valor=dataframe[MODIPDU][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UTYP",valor=dataframe[UTYP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UINX",valor=dataframe[UINX][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UADDR",valor=dataframe[UADDR][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UADDRSEC",valor=dataframe[UADDRSEC][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IPDUIDX",valor=dataframe[IPDU_INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ROU",valor=dataframe[ROU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AESA",valor=dataframe[AESA][index],separador=",", comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="LBCU",valor=dataframe[LBCU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REGA",valor=dataframe[REGA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VMSCID",valor=dataframe[VMSCID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TTY",valor=dataframe[TTY][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NBR",valor=dataframe[NBR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MODE",valor=dataframe[MODE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NETWDEL",valor=dataframe[NETWDEL][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="USEPARS",valor=dataframe[USEPARS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFPARS",valor=dataframe[DEFPARS][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "mgw_fullmeshed_subnetwork":
            #-------------------------------# COMANDOS MML #-------------------------------#

            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN986413","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NAME', 'PARAMETER_SET_NUMBER', 'PARAMETER_GROUP', 'PARAMETER_NUMBER', 'PARAMETER_VALUE',
                      'PARAMETER_NAME']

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
                    pass



            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "mgw_interconnection":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #         JF - User Plane Topology Data Handling
            # JFG INTERROGATE MGW INTERCONNECTIONS   :   ZJFG:NMGW=MGVE4MSVE2V00:NMGW=ALL:;
            # JFT CREATE MGW INTERCONNECTION   :   ZJFT:NMGW=MGVE4MSVE2V00:NMGW=MGVE4MSVE2V01:BNCC=IPV4::::ADD=Y:;

            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01179703","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'SOURCE_MGW_NAME_-NMGW-', 'SOURCE_MGW_ID_-MGW-', 'DESTINATION_MGW_NAME_-NMGW-',
                      'DESTINATION_MGW_ID_-MGW-', 'BNC_CHARACTERISTICS',  'TDM_ROUTE_1_AND_HUNTED_MGW_ID_-ROUTE1-',
                      'TDM_ROUTE_2_AND_HUNTED_MGW_ID_-ROUTE2-',  'TDM_ROUTE_3_AND_HUNTED_MGW_ID_-ROUTE3-', 'LOAD_SHARING_WEIGHT_-LSWGHT-',
                      'IPNWR_FOR_IPV4_-IPV4NWR-', 'IPNWR_FOR_IPV6_-IPV6NWR-', 'ADD']

            # Asignacion de parametros
            SNMGW = llaves[2]
            SMGW = llaves[3]
            NMGW = llaves[4]
            MGW = llaves[5]
            BNC_CHARACTERISTICS= llaves[6]
            ROUTE1 = llaves[7]
            ROUTE2 = llaves[8]
            ROUTE3 = llaves[9]
            LSWGHT = llaves[10]
            IPV4NWR = llaves[11]
            IPV6NWR = llaves[12]
            ADD= llaves[13]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # JFG INTERROGATE MGW INTERCONNECTIONS
                    # ZJFG:NMGW=MGVE4MSVE2V00:NMGW=ALL:;
                    """
                        JFG: ( NMGW = <MGW name> | MGW = <MGW ID> ):
                        ( NMGW = <MGW name | ALL> | MGW = <MGW ID | ALL> );
                    """
                    if str(dataframe[SNMGW][index]) != clave:
                        clave = str(dataframe[SNMGW][index])
                        mml_command_activate = "ZJFG:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NMGW",valor=dataframe[SNMGW][index],separador=":NMGW=ALL:;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # JFT CREATE MGW INTERCONNECTION
                    # ZJFT:NMGW=MGVE4MSVE2V00:NMGW=MGVE4MSVE2V01:BNCC=IPV4::::ADD=Y:;
                    """
                        JFT:
                        [ NMGW = <MGW name> | MGW = <MGW ID> ]:
                        [ NMGW = <MGW name> | MGW = <MGW ID> ] :
                        [ BNCC = AAL2|IPV4|IPV6|TDM|ALL ]:
                        [ ROUTE1 = <route>-<hunted mgw id>,
                        ROUTE2 = <route>-<hunted mgw id>,
                        ROUTE3 = <route>-<hunted mgw id> ]:
                        [ LSWGHT = <load sharing weight> | 10 def <option> ]:
                        [ [ IPV4NWR = <IPNWR> | <empty> def <option> ],
                        [ IPV6NWR = <IPNWR> | <empty> def <option> ] ]:
                        [ ADD = Y|N | Y def ];
                    """
                    if str(dataframe[NMGW][index]) != "nan"  :
                        mml_command = "ZJFT:"
                        mml_command = Core.formar_mml(mml_command, parametro="NMGW",valor=dataframe[SNMGW][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NMGW",valor=dataframe[NMGW][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BNCC",valor=dataframe[BNC_CHARACTERISTICS][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ROUTE1",valor=dataframe[ROUTE1][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ROUTE2",valor=dataframe[ROUTE2][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ROUTE3",valor=dataframe[ROUTE3][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LSWGHT",valor=dataframe[LSWGHT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPV4NWR",valor=dataframe[IPV4NWR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPV6NWR",valor=dataframe[IPV6NWR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ADD",valor=dataframe[ADD][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "mgw_parameter_set":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #         JG - Media Gateway Data Handling for MSS
            # JGQ INTERROGATE MGW PARAMETER SET :   ZJGQ:NAME=NOKIAMGW0;
            # JGN CREATE MGW PARAMETER SET      :   ZJGN:NAME=NOKIAMGW0:TEMP=NOKIAMGW1:;
            # JGG MODIFY MGW PARAMETER SET      :   ZJGG:NAME=WILLGER:TYPE=AUDITPARAM::PACKAGE:AUDIT=AMGW:::::::;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01174302","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_SET_NAME_-NAME-', 'TEMPLATE_-TEMP-', 'PARAMETER_SET_-PARSET-',
                      'PARAMETER_SET_INDEX_-INDEX-', 'PARAMETER_TYPE_-TYPE-', 'ACTION_-JGG-', 'PROFILE_NAME_-NAME-', 'PROFILE_VERSION_-VERSION-',
                      'PARAMETER_NAME_-NAME-', 'AUDIT_INFO_-AUDIT-', 'DEFBOOL', 'DEFWORD', 'DEFDWORD', 'TIMER_NAME_-NAME-', 'VALUE_-DUR-',
                      'PROVISIONAL_PARAMETER_NUMBER_-NUMBER-', 'BOOLVALUE', 'DWORDVALUE',  'CODEC_NUMBER_-CODEC-', 'VALUE', 'LOW', 'HIGH']

            # Asignacion de parametros
            NAME = llaves[2]
            TEMP = llaves[3]
            PARSET = llaves[4]
            INDEX = llaves[5]
            TYPE = llaves[6]
            JGG = llaves[7]
            PROFILE_NAME = llaves[8]
            VERSION = llaves[9]
            PARAMETER_NAME = llaves[10]
            AUDIT = llaves[11]
            DEFBOOL= llaves[12]
            DEFWORD= llaves[13]
            DEFDWORD= llaves[14]
            TIMER_NAME = llaves[15]
            DUR = llaves[16]
            NUMBER = llaves[17]
            BOOLVALUE= llaves[18]
            DWORDVALUE= llaves[19]
            CODEC = llaves[20]
            VALUE= llaves[21]
            LOW= llaves[22]
            HIGH= llaves[23]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # JGQ INTERROGATE MGW PARAMETER SET
                    # ZJGQ:NAME=NOKIAMGW0;
                    """
                        JGQ:(NAME = <parameter set name>),
                        INDEX = <parameter set index>;
                    """
                    if str(dataframe[NAME][index]) != clave:
                        clave = str(dataframe[NAME][index])
                        mml_command_activate = "ZJGQ:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="INDEX",valor=dataframe[INDEX][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                        # JGN CREATE MGW PARAMETER SET
                        # ZJGN:NAME=NOKIAMGW0:TEMP=NOKIAMGW1:;
                        """
                            JGN:(NAME = <parameter set name> :
                            TEMP = <parameter template name>,
                            PARSET = <parameter set name>);
                        """
                        mml_command = "ZJGN:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TEMP",valor=dataframe[TEMP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PARSET",valor=dataframe[PARSET][index],separador=":;", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # JGG MODIFY MGW PARAMETER SET
                    # ZJGG:NAME=WILLGER:TYPE=AUDITPARAM::PACKAGE:AUDIT=AMGW:::::::;
                    """
                        JGG:
                        (
                        [ NAME = <parameter set name> | INDEX = <parameter set index> ]:
                        TYPE = <PROFILE | AUDITPARAM | PROVTIMER | PROVPARAM | PROVCODEC | H248VER >:
                        ACTION = < ADD | DEL >,
                        NAME = <profile name>,
                        VERSION = <profile version>:
                        < TRFO | TFO2G | TFOAMR | PACKAGE | CODECS | PTIME | MGORIGPEND | MGCORIGPEND | MGNORMEXEC
                        | MGCNORMEXEC | MGPROVRESP | MGCPROVRESP >:
                        AUDIT = <AMGW | DEF | DEFSET>:
                        DEFWORD = <default value>,
                        DEFDWORD = <default value>,
                        DEFBOOL = <T | F>:
                        NAME = <NEHEARTBEAT | CTXTERMHBEAT | TWTIMER>,
                        DUR = <timer duration>:
                        NUMBER = <parameter number>:
                        DWORDVALUE = <default value>,
                        BOOLVALUE = <Y | N>:
                        CODEC = <1 | 2>,
                        VALUE = <T | F>:
                        LOW = <lowest allowed H.248 version>,
                        HIGH = <highest allowed H.248 version>
                        );
                    """
                    if str(dataframe[NAME][index]) != 'nan'  :
                        mml_command = "ZJGG:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[NAME][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="INDEX",valor=dataframe[INDEX][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE",valor=dataframe[TYPE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACTION",valor=dataframe[JGG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[PROFILE_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VERSION",valor=dataframe[VERSION][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AUDIT",valor=dataframe[AUDIT][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFWORD",valor=dataframe[DEFWORD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFDWORD",valor=dataframe[DEFDWORD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFBOOL",valor=dataframe[DEFBOOL][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NAME",valor=dataframe[TIMER_NAME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DUR",valor=dataframe[DUR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NUMBER",valor=dataframe[NUMBER][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DWORDVALUE",valor=dataframe[DWORDVALUE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BOOLVALUE",valor=dataframe[BOOLVALUE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CODEC",valor=dataframe[CODEC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="VALUE",valor=dataframe[VALUE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LOW",valor=dataframe[LOW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HIGH",valor=dataframe[HIGH][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            ## Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
