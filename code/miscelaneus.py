from core import *


class Micelaneus(Core):
    def mss_cloud(self, archivo, llave, hoja, accion, mss_dir, gisu, df_version):
        """
        archivo = Nombre del Datafill
        llave = TCP_IP_DEFINITIONS
        hoja = nombre de la hoja Excel
        accion = CREATE; DELETE, UPDATE, ECT.
        mss_dir = Directorio del MSS especifico
        """
        hojas =  ['call_handling_time_outs', 'fifile', 'load_balancer_config_handling',
                  'prfile', 'traffica_and_simo', 'unit_pool_handling']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        print(colored(f"\n\nCategoria: {llave}, Hoja: {hoja}, Accion: {accion}", "cyan"))
        #Core.variable_llaves(self,dataframe=dataframe)

        if hoja == "call_handling_time_outs":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #                         CT - Call Handling Time Supervision
            # CTI INTERROGATE TIME SUPERVISION VALUES   :    ZCTI:SIGN=ALL;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN987221","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'SET_NAME_-CTM-', 'SIGNALLING_NAME',
                      'TEMPLATE_SET_NAME', 'CIRCUIT_GROUP_NUMBER_-CGR-',  'CIRCUIT_GROUP_NAME_-NCGR-', 'ROUTE_NUMBER_-ROU-',
                      'BSSAP_DIRECTION_-BSSAP-',  'ADVANCED_SAM_TIMER_-ASA-', 'TIME_SUPERVISION_-_GRT', 'TIME_SUPERVISION_-_SAM',
                      'TIME_SUPERVISION_-_PAT', 'TIME_SUPERVISION_-_ACM', 'TIME_SUPERVISION_-_ANT', 'TIME_SUPERVISION_-_RET',
                      'TIME_SUPERVISION_-_CDT', 'TIME_SUPERVISION_-_DAC', 'TIME_SUPERVISION_-_LUID', 'TIME_SUPERVISION_-_ESA',
                      'TIME_SUPERVISION_-_CDB',  'TIME_SUPERVISION_-_COT', 'TIME_SUPERVISION_-_ASA' ]

            CTM = llaves[2]
            SIGNALLING_NAME= llaves[3]
            TEMPLATE_SET_NAME= llaves[4]
            CGR = llaves[5]
            NCGR = llaves[6]
            ROU = llaves[7]
            BSSAP = llaves[8]
            ASA = llaves[9]
            GRT = llaves[10]
            SAM = llaves[11]
            PAT = llaves[12]
            ACM = llaves[13]
            ANT = llaves[14]
            RET = llaves[15]
            CDT = llaves[16]
            DAC = llaves[17]
            LUID = llaves[18]
            ESA = llaves[19]
            CDB = llaves[20]
            COT = llaves[21]
            ASA = llaves[22]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # CTI INTERROGATE TIME SUPERVISION VALUES   :
                    # ZCTI:SIGN=ALL;
                    """
                        CTI:
                        [ SET = ( <set name> | ALL ) |
                        SIGN = ( <signaling name> | ALL ) |
                        [ RTIND = <routing timer index> |
                        CTIND = <circuit group timer index> |
                        [ CGR = <circuit group number> |
                        NCGR = <circuit group name> ] |
                        ROU = <route number> |
                        BSSAP = <direction of BSSAP> ]... ];
                    """
                    if str(dataframe[SIGNALLING_NAME][index]) != "nan":
                        mml_command_activate = "ZCTI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SET", valor=dataframe[CTM][index], separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="SIGN", valor= dataframe[SIGNALLING_NAME][index], separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    #CTC CREATE SPECIAL TIME SUPERVISION VALUE SET
                    """
                        CTC:
                        <set name>,
                        <signaling name>,
                        [<template set name>]:
                        [ GRT = <general request time> |
                        SAM = <subsequent address message time> |
                        PAT = <premature ACM time> |
                        ACM = <address complete time> |
                        ANT = <answer time> |
                        RET = <reanswer time> |
                        CDT = <complete dialing determination time> |
                        DAC = <delayed ACM time> |
                        ESA = <extra SAM time> |
                        CDB = <call drop back answer time> |
                        COT = <continuity check time> |
                        ASA = <additonal SAM timer> ]...;
                    """
                    if str(dataframe[SIGNALLING_NAME][index]) != "nan":
                        mml_command = "ZCTC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CTM][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_NAME][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[TEMPLATE_SET_NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GRT", valor=dataframe[GRT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAM", valor=dataframe[SAM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PAT", valor=dataframe[PAT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACM", valor=dataframe[ACM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANT", valor=dataframe[ANT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RET", valor=dataframe[RET][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDT", valor=dataframe[CDT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DAC", valor=dataframe[DAC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESA", valor=dataframe[ESA][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDB", valor=dataframe[CDB][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="COT", valor=dataframe[COT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASA", valor=dataframe[ASA][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # CTM MODIFY SPECIAL TIME SUPERVISION VALUES
                    """
                        CTM:
                        <set name>:
                        [ GRT = <general request time> |
                        SAM = <subsequent address message time> |
                        PAT = <premature ACM time> |
                        ACM = <address complete time> |
                        ANT = <answer time> |
                        RET = <reanswer time> |
                        CDT = <complete dialing determination time> |
                        DAC = <delayed ACM time> |
                        LUID = <long user interaction duration time> |
                        ESA = <extra SAM time> |
                        CDB = <call drop back answer time> |
                        COT = <continuity check time> |
                        ASA = <additonal SAM timer> ]...;
                    """
                    if str(dataframe[LUID][index]) != 'nan' and str(dataframe[SIGNALLING_NAME][index]) != "nan" or str(dataframe[CTM][index]) != "nan"  :
                        mml_command = "ZCTM:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[CTM][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[SIGNALLING_NAME][index], separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="GRT", valor=dataframe[GRT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAM", valor=dataframe[SAM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PAT", valor=dataframe[PAT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACM", valor=dataframe[ACM][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANT", valor=dataframe[ANT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RET", valor=dataframe[RET][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDT", valor=dataframe[CDT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DAC", valor=dataframe[DAC][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LUID", valor=dataframe[LUID][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ESA", valor=dataframe[ESA][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDB", valor=dataframe[CDB][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="COT", valor=dataframe[COT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ASA", valor=dataframe[ASA][index],separador=";",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "fifile":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # WOA ACTIVATE / DEACTIVATE OPTIONAL FEATURE:  ZWOA:1,148,D:;
            # WOS OUTPUT FEATURES ACTIVATION STATUS:       ZWOS:1,148:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN987221","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_CLASS', 'PARAMETER_NUMBER',   'PARAMETER_NAME', 'ACTIVATION_STATUS'  ]


            PARAMETER_CLASS= llaves[2]
            PARAMETER_NUMBER= llaves[3]
            PARAMETER_NAME= llaves[4]
            ACTIVATION_STATUS= llaves[5]

            if accion == "CREATE":
                mml = []
                mml_activate = []


                cont=0
                for index, row in dataframe.iterrows():

                    # WOS OUTPUT FEATURES ACTIVATION STATUS:
                    # ZWOS:1,148:;
                    """
                        WOS:[<parameter class>] | [<parameter class>,<parameter number>...];
                    """
                    if str(dataframe[PARAMETER_CLASS][index]) != "nan":
                        mml_command_activate = "ZWOS:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor=dataframe[PARAMETER_CLASS][index], separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="", valor= dataframe[PARAMETER_NUMBER][index], separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # WOA ACTIVATE / DEACTIVATE OPTIONAL FEATURE:
                    # ZWOA:1,148,D:;
                    """
                        WOA:<parameter class>,<parameter number>,<activation status>;
                    """
                    if str(dataframe[PARAMETER_CLASS][index]) != "nan":
                        mml_command = "ZWOA:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_CLASS][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_NUMBER][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ACTIVATION_STATUS][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "load_balancer_config_handling":
            #-------------------------------# COMANDOS MML #-------------------------------#
            # JJE CONFIGURE LOAD BALANCER PARAMETERS:
            # ZJJE:CREATE:NAME=SIPILB0,TYPE=SIP:SPER=50,RENT=120,REST=10,HASHT=120,:PROT=TCP,PORT=5060,PROLE=1,IP="10.40.119.193",:UNIT=GISU,IND=0:;
            # ZJJE:MODIFY:NAME=SIPILB0,TYPE=SIP::PROT=UDP,PORT=5060,PROLE=1,IP="10.40.119.193":UNIT=GISU,IND=1;

            # JJI INTERROGATE LOAD BALANCER DATA:    ZJJI:TYPE=LBS:LTYPE=SIP,LNAME=SIPILB0,:;

            # JJC CONFIGURE LOAD BALANCER UNIT: ZJJC:CREATE:IPDU,3:INT=EL0,NAME=M3UALB0:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN0931259","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'LBS_UNIT_TYPE_-UNIT_TYPE-', 'LBS_UNIT_INDEX_-UNIT_INDEX-', 'INTERNAL_INTERFACE_OF_LBS_-INT-',
                      'NAME_OF_LBS_-NAME-', 'TYPE_OF_LBS_CONFIGURATION_-TYPE-', 'LBS_STARTUP_PERCENTAGE_-SPER-', 'LBS_RENDEZVOUS_TIMER_-RENT-',
                      'LBS_RESURRECTION_TIMER_-REST-', 'LBS_HASH_TABLE_TIMER_-HASHT-_', 'SOCKET_PROTOCOL_-PROT-',
                      'PORT_NUMBER_-PORT-', 'PORT_ROLE_-PROLE-', 'IP_ADDRESS_OF_PORT_-IP-', 'SIGNALLING_UNIT_-UNIT-', 'UNIT_INDEX_-IND-',
                      'PRIORITY_-PRIO-', 'IP_ADDRESS_OF_SIGNALLING_UNIT_-IPV4-',
                      'FILE_DESCRIPTOR_LIMIT_-FDLIM-', 'INTERNAL_SOCKET_TIMER_-SOCKT-', 'SCTP_SECONDARY_IP_ADDRESS_-IP2-', ]

            UNIT_TYPE = llaves[2]
            UNIT_INDEX = llaves[3]
            INT = llaves[4]
            NAME = llaves[5]
            TYPE = llaves[6]
            SPER = llaves[7]
            RENT = llaves[8]
            REST = llaves[9]
            HASHT = llaves[10]
            PROT = llaves[11]
            PORT = llaves[12]
            PROLE = llaves[13]
            IP = llaves[14]
            SIGNALLING_UNIT = llaves[15]
            IND = llaves[16]
            PRIO = llaves[17]
            IPV4 = llaves[18]
            FDLIM = llaves[19]
            SOCKT = llaves[20]
            IP2 = llaves[21]

            if accion == "CREATE":

                mml = []
                mml_activate = ["ZJJI:TYPE=UNIT:UTYPE=IPDU,;", "ZJJI:TYPE=LBS:LTYPE=SIP,;",
                                "ZJJI:TYPE=LBS:LTYPE=H248;", "ZJJI:TYPE=LBS:LTYPE=M3UA;"]

                FLAG = "OFF"
                cont=0
                clase = ""
                IPDU = ""

                for index, row in dataframe.iterrows():

                    mml_command_activate = "ZJJI:"

                    # JJI INTERROGATE LOAD BALANCER DATA:
                    # ZJJI:TYPE=LBS:LTYPE=SIP,LNAME=SIPILB0,:;
                    """
                        JJI: TYPE= <interrogation type>:
                        ([UTYPE=<unit type | IPDU def],
                        [UIND=<unit index> | <all> def] |
                        LTYPE=<lbs type>,
                        [LNAME=<lbs name> | <all> def] );

                    """
                    if str(dataframe[NAME][index]) != clase and str(dataframe[TYPE][index]) == 'SIP':
                        GISU0 = 0
                        clase = str(dataframe[NAME][index])
                        mml_command_activate = "ZJJI:TYPE=LBS:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="LTYPE", valor=str(dataframe[TYPE][index]) , separador=",", comillas="" )
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="LNAME", valor=str(dataframe[NAME][index]) , separador=";", comillas="" )
                        mml_activate.append(mml_command_activate)

                    # C R E A T E
                    # JJE CONFIGURE LOAD BALANCER PARAMETERS
                    # ZJJE:CREATE:NAME=SIPILB0,TYPE=SIP:SPER=50,RENT=120,REST=10,HASHT=120,:PROT=TCP,PORT=5060,PROLE=1,IP="10.40.119.193",:UNIT=GISU,IND=0:;
                    """
                        JJE: <operation=CREATE>:
                        NAME=<lbs name>,
                        TYPE=<lbs type>:
                        [ SPER=<lbs startup percentage> | 50 def,
                        RENT=<lbs rendezvous timer> | 120 def,
                        REST=<lbs resurrection timer> | 10 def,
                        HASHT=<lbs hash table timer> | 120 def],
                        FDLIM=<lbs file descriptor limit> | 100000 def,
                        SOCKT=<lbs internal socket timer> | 5 def,
                        HBINT=<sctp heart beat interval> | 3 def <option>]...:
                        PROT=<socket protocol>,
                        PORT=<port number>,
                        PROLE=<port role>,
                        IP=<ip address>,

                        [IP2=<sctp secondary ip address> <option>]:
                        UNIT=<signalling unit>,
                        IND=<unit index>;
                    """
                    if str(dataframe[NAME][index]) != "nan" and GISU0 == 0 and str(dataframe[UNIT_INDEX][index]) == 'nan':
                        mml_command = "ZJJE:CREATE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index], separador=":", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SPER", valor=dataframe[SPER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RENT",  valor=dataframe[RENT][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REST", valor=dataframe[REST][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HASHT", valor=dataframe[HASHT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FDLIM", valor=dataframe[FDLIM][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCKT", valor=dataframe[SOCKT][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROT", valor=dataframe[PROT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT", valor=dataframe[PORT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROLE", valor=dataframe[PROLE][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="IP", valor=dataframe[IP][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IP2", valor=dataframe[IP2][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UNIT",valor= dataframe[SIGNALLING_UNIT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=GISU0,separador=";",comillas="")
                        mml.append(mml_command)
                        GISU0 +=1
                        cont +=1
                    elif str(dataframe[NAME][index]) != "nan" and GISU0 in range(1,4) and str(dataframe[TYPE][index]) == 'SIP':
                        # M O D I F Y   -- CRE GISU 1 AL 3
                        # JJE CONFIGURE LOAD BALANCER PARAMETERS
                        # ZJJE:MODIFY:NAME=SIPILB0,TYPE=SIP::PROT=UDP,PORT=5060,PROLE=1,IP="10.40.119.193":UNIT=GISU,IND=1;
                        """
                            JJE: <operation=MODIFY>:
                            NAME=<lbs name>,
                            TYPE=<lbs type>:
                            [ SPER=<lbs startup percentage>,
                            RENT=<lbs rendezvous timer>,
                            REST=<lbs resurrection timer>,
                            HASHT=<lbs hash table timer>,
                            FDLIM=<lbs file descriptor limit>,
                            SOCKT=<lbs internal socket timer>,
                            HBINT=<sctp heart beat interval> <option>]...:
                            [ PROT=<socket protocol>,
                            PORT=<port number>,
                            PROLE=<port role>,
                            IP=<ip address>,
                            IP2=<sctp secondary ip address> <option>]:
                            [ UNIT=<signalling unit>,
                            IND=<unit index>];
                        """
                        mml_command = "ZJJE:MODIFY:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index], separador=":", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SPER", valor=dataframe[SPER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RENT",  valor=dataframe[RENT][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REST", valor=dataframe[REST][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HASHT", valor=dataframe[HASHT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FDLIM", valor=dataframe[FDLIM][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCKT", valor=dataframe[SOCKT][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROT", valor=dataframe[PROT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT", valor=dataframe[PORT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROLE", valor=dataframe[PROLE][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="IP", valor=dataframe[IP][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IP2", valor=dataframe[IP2][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UNIT",valor= dataframe[SIGNALLING_UNIT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND",valor=GISU0,separador=";",comillas="")
                        mml.append(mml_command)
                        GISU0 +=1
                        cont +=1

                    # M O D I F Y ---  CREA GISU DEL 4 AL FINAL
                    # JJE CONFIGURE LOAD BALANCER PARAMETERS
                    # ZJJE:MODIFY:NAME=SIPILB0,TYPE=SIP::PROT=UDP,PORT=5060,PROLE=1,IP="10.40.119.193":UNIT=GISU,IND=1;
                    """
                        JJE: <operation=MODIFY>:
                        NAME=<lbs name>,
                        TYPE=<lbs type>:
                        [ SPER=<lbs startup percentage>,
                        RENT=<lbs rendezvous timer>,
                        REST=<lbs resurrection timer>,
                        HASHT=<lbs hash table timer>,
                        FDLIM=<lbs file descriptor limit>,
                        SOCKT=<lbs internal socket timer>,
                        HBINT=<sctp heart beat interval> <option>]...:
                        [ PROT=<socket protocol>,
                        PORT=<port number>,
                        PROLE=<port role>,
                        IP=<ip address>,
                        IP2=<sctp secondary ip address> <option>]:
                        [ UNIT=<signalling unit>,
                        IND=<unit index>];
                    """
                    if str(dataframe[IND][index]) != 'nan' and int(dataframe[IND][index]) in range(4,100) and str(dataframe[TYPE][index]) == 'SIP':
                        mml_command = "ZJJE:MODIFY:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index], separador=":", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SPER", valor=dataframe[SPER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RENT", valor=dataframe[RENT][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REST", valor=dataframe[REST][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HASHT", valor=dataframe[HASHT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FDLIM", valor=dataframe[FDLIM][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCKT", valor=dataframe[SOCKT][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROT", valor=dataframe[PROT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT", valor=dataframe[PORT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROLE", valor=dataframe[PROLE][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="IP", valor=dataframe[IP][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IP2", valor=dataframe[IP2][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UNIT", valor=dataframe[SIGNALLING_UNIT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND", valor=dataframe[IND][index] ,separador=";",comillas="")
                        mml.append(mml_command)
                        cont +=1

                    # M O D I F Y ---  NO GISU's
                    # JJE CONFIGURE LOAD BALANCER PARAMETERS
                    # ZJJE:MODIFY:NAME=SIPILB0,TYPE=SIP::PROT=UDP,PORT=5060,PROLE=1,IP="10.40.119.193":UNIT=GISU,IND=1;
                    """
                        JJE: <operation=MODIFY>:
                        NAME=<lbs name>,
                        TYPE=<lbs type>:
                        [ SPER=<lbs startup percentage>,
                        RENT=<lbs rendezvous timer>,
                        REST=<lbs resurrection timer>,
                        HASHT=<lbs hash table timer>,
                        FDLIM=<lbs file descriptor limit>,
                        SOCKT=<lbs internal socket timer>,
                        HBINT=<sctp heart beat interval> <option>]...:
                        [ PROT=<socket protocol>,
                        PORT=<port number>,
                        PROLE=<port role>,
                        IP=<ip address>,
                        IP2=<sctp secondary ip address> <option>]:
                        [ UNIT=<signalling unit>,
                        IND=<unit index>];
                    """
                    if str(dataframe[INT][index]) == 'nan' and str(dataframe[TYPE][index]) in ['H248', 'M3UA'] and str(dataframe[UNIT_INDEX][index]) == 'nan':
                        mml_command = "ZJJE:CREATE:"
                        mml_command = Core.formar_mml(mml_command, parametro="NAME", valor=dataframe[NAME][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TYPE", valor=dataframe[TYPE][index], separador=":", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SPER", valor=dataframe[SPER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RENT", valor=dataframe[RENT][index],separador= ",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REST", valor=dataframe[REST][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="HASHT", valor=dataframe[HASHT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="FDLIM", valor=dataframe[FDLIM][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCKT", valor=dataframe[SOCKT][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROT", valor=dataframe[PROT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PORT", valor=dataframe[PORT][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PROLE", valor=dataframe[PROLE][index], separador=",", comillas= "")
                        mml_command = Core.formar_mml(mml_command, parametro="IP", valor=dataframe[IP][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IP2", valor=dataframe[IP2][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="UNIT", valor= dataframe[SIGNALLING_UNIT][index], separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IND", valor=dataframe[IND][index] ,separador=";",comillas="")
                        mml.append(mml_command)
                        cont +=1

                    # JJC CONFIGURE LOAD BALANCER UNIT:
                    # ZJJC:CREATE:IPDU,3:INT=EL0,NAME=M3UALB0:;
                    """
                        JJC: <operation=CREATE|MODIFY>:
                        <unit type>, <unit index>:
                        INT=<internal interface>,
                        NAME=<lbs name>;
                    """
                    if str(dataframe[UNIT_INDEX][index]) != IPDU and dataframe[INT][index] in ["EL0"]:
                        GISU0 = -100
                        IPDU = str(dataframe[UNIT_INDEX][index])
                        mml_command = "ZJJC:CREATE:IPDU,"
                        mml_command = Core.formar_mml(mml_command,parametro= "",  valor=dataframe[UNIT_INDEX][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro= "INT", valor=dataframe[INT][index], separador=",",comillas= "")
                        mml_command = Core.formar_mml(mml_command,parametro="NAME", valor=dataframe[NAME][index],separador= ";",  comillas="")
                        mml.append(mml_command)
                        cont +=1
                    elif str(dataframe[UNIT_INDEX][index]) == IPDU and dataframe[INT][index] in ["EL0"]:
                        # JJC CONFIGURE LOAD BALANCER UNIT:
                        # ZJJC:MODIFY:IPDU,3:INT=EL0,NAME=M3UALB0:;
                        """
                            JJC: <operation=CREATE|MODIFY>:
                            <unit type>, <unit index>:
                            INT=<internal interface>,
                            NAME=<lbs name>;
                        """
                        GISU0 = -100
                        mml_command = "ZJJC:MODIFY:IPDU,"
                        mml_command = Core.formar_mml(mml_command,parametro= "",  valor=dataframe[UNIT_INDEX][index],separador= ":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro= "INT", valor=dataframe[INT][index], separador=",",comillas= "")
                        mml_command = Core.formar_mml(mml_command,parametro="NAME", valor=dataframe[NAME][index],separador= ";",  comillas="")
                        mml.append(mml_command)
                        cont +=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "prfile":
            #-------------------------------# COMANDOS MML #-------------------------------#
            # WOC CHANGE PARAMETER VALUE:       ZWOC:0,9,0030:;
            # WOI INTERROGATE PARAMETER VALUES: ZWOI:0,9:;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN987221","green"))

            llaves = ['Unnamed: 0', 'ACTION $', 'PARAMETER_CLASS', 'PARAMETER_CLASS_NAME',
                      'PARAMETER_NUMBER', 'PARAMETER_VALUE', 'PARAMETER_NAME', 'CHANGE_POSSIBILITY']

            PARAMETER_CLASS= llaves[2]
            PARAMETER_CLASS_NAME= llaves[3]
            PARAMETER_NUMBER= llaves[4]
            PARAMETER_VALUE= llaves[5]
            PARAMETER_NAME= llaves[6]
            CHANGE_POSSIBILITY= llaves[7]

            if accion == "CREATE":
                mml = []
                mml_activate = []

                cont=0
                for index, row in dataframe.iterrows():

                    # WOI INTERROGATE PARAMETER VALUES:
                    # ZWOI:0,9:;
                    """
                        WOI:[<parameter class>] | [<parameter class>,<parameter number>...];
                    """
                    if dataframe[PARAMETER_CLASS][index].strip() != "nan":
                        mml_command_activate = "ZWOI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="", valor= dataframe[PARAMETER_CLASS][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="", valor=dataframe[PARAMETER_NUMBER][index],separador=":;",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # WOC CHANGE PARAMETER VALUE:
                    # ZWOC:0,9,0030:;
                    """
                        WOC:<parameter class>,<parameter number>,<parameter value>;
                    """
                    if dataframe[PARAMETER_CLASS][index].strip() != "nan":
                        mml_command = "ZWOC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_CLASS][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_NUMBER][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PARAMETER_VALUE][index],separador=":;",comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "traffica_and_simo":
            #-------------------------------# COMANDOS MML #-------------------------------#
            # C1M MODIFY/SET INTERFACE CONNECTION:   ZC1M:NAME=TRAFFICA:CONNID=1:UNITIND=0:REPORTS=RTT&USSD:INTIP="169.250.0.1":EXTIP="10.66.27.81";
            # REVIEW: ZC1I:NAME=ALL;
            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN09101879","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'INTERFACE_NAME_-NAME-', 'TRAFFICA_CONNECTION_IDENTIFICATION_-CONNID-',
                      'GISU_OR_IPDU_UNIT_IDENTIFICATION_-UNITIND-', 'REPORT_LIST_-REPORTS-',
                      'INTERNAL_IP_ADDRESS_TRAFFICA_CONNECTIONS_-INTIP-', 'EXTERNAL_IP_ADDRESS_TRAFFICA_CONNECTIONS_-EXTIP-',
                      'LOCAL_IP_ADDRESS_-IPADDR-' ]
            if llave not in llaves:
                print(colored(f'{hoja} no pertenece a la clase {llave}'))

            NAME = llaves[2]
            CONNID = llaves[3]
            UNITIND = llaves[4]
            REPORTS = llaves[5]
            INTIP = llaves[6]
            EXTIP = llaves[7]
            IPADDR = llaves[8]


            if accion == accion:
                mml = []
                mml_activate = ["ZC1I:NAME=ALL;"]

                cont=0
                for index, row in dataframe.iterrows():

                    # C1I INTERROGATE INTERFACE CONNECTION PARAMETERS
                    # "ZC1I:NAME=ALL;"
                    """
                        C1I: [NAME = <Interface name>] <all> def
                        CONNID = <TRAFFICA connection id>;
                    """
                    if dataframe[NAME][index] == "TRAFFICA":
                        mml_command_activate = "ZC1I:"
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="NAME", valor=dataframe[NAME][index],separador=",",comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate,parametro="CONNID", valor=dataframe[CONNID][index],separador=";",comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # C1M MODIFY/SET INTERFACE CONNECTION:   ZC1M:NAME=TRAFFICA:CONNID=1:UNITIND=0:REPORTS=RTT&USSD:INTIP="169.250.0.1":EXTIP="10.66.27.81";
                    """
                        C1M: NAME = <Interface name>:
                        CONNID = <Traffica connection id>:
                        UNITIND = <GISU unit identification or WO-EX IPDU index>:
                        REPORTS = <& separated report type list>:
                        INTIP = <IPDU internal IP>:
                        EXTIP = <IPDU external IP>;
                        IPADDR = <Local IP address>;
                    """
                    if dataframe[NAME][index] == "TRAFFICA":
                        cont+=1
                        mml_command = "ZC1M:"
                        mml_command = Core.formar_mml(mml_command,parametro="NAME", valor=dataframe[NAME][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="CONNID", valor=dataframe[CONNID][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="UNITIND", valor=dataframe[UNITIND][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="REPORTS", valor=dataframe[REPORTS][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command,parametro="INTIP", valor=dataframe[INTIP][index],separador=":",comillas="\"")
                        mml_command = Core.formar_mml(mml_command,parametro="EXTIP", valor=dataframe[EXTIP][index],separador=";",comillas="\"")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "unit_pool_handling":

            #-------------------------------# COMANDOS MML #-------------------------------#
            # JEA ADD UNIT TO THE UNIT POOL:
            # ZJEA:UTYPE=IPDU,UIDX=3:IPADDR="10.40.119.129",IPADDRSEC="10.41.119.129",IPADDRLOGINT="169.250.0.4":;

            ##################################################################################################

            print(colored("Documento MML Commands a usar: DN70665945","green"))


            llaves = ['Unnamed: 0', 'ACTION $', 'IDENTIFIER_OF_A_POOL_-POOL_ID-',  'NAME_OF_THE_POOL_-POOL_NAME-',
                      'PRIMARY_IP_ADDRESS_OF_THE_IPDU_-POOLADDR-', 'SECONDARY_IP_ADDRESS_OF_IPDU_-POOLADDRESEC-',
                      'UNIT_INDEX_OF_THE_IPD_UNIT_-UIDX-', 'UNIT_TYPE_-UTYPE-',  'UNIT_INDEX_OF_UNIT_-UIDX-',
                      'IP_ADDRESS_OF_SIGNALLING_UNIT_-IPADDR-',  'ROLE_OF_SIGNALLING_UNIT_-ROLE-', 'SECUNCEL',
                      'SCTP_PARAMETER',  'INTERNAL_LOGICAL_IP_ADDRESS_OF_IPD_-IPADDRLOGINT-',
                      'TIME_LIMIT_OF_UNIT_REMOVAL_-TLIMIT-', 'METHOD_OF_REMOVAL_-METHOD-',
                      'EXPTERNAL_SEC._IP_ADDRESS_OF_THE_IPD_-IPADDRSEC-'  ]

            POOL_ID = llaves[2]
            POOL_NAME = llaves[3]
            POOLADDR = llaves[4]
            POOLADDRESEC = llaves[5]
            UIDX = llaves[6]
            UTYPE = llaves[7]
            UIDX = llaves[8]
            IPADDR = llaves[9]
            ROLE = llaves[10]
            SECUNCEL= llaves[11]
            SCTP_PARAMETER= llaves[12]
            IPADDRLOGINT = llaves[13]
            TLIMIT = llaves[14]
            METHOD = llaves[15]
            IPADDRSEC = llaves[16]

            if accion == accion:
                mml = []
                mml_activate = []
                mml_command_activate = "ZJEI:ALL;"
                cont=0
                for index, row in dataframe.iterrows():

                    # JEI INTERROGATE THE UNIT POOL
                    # ZJEI:ALL;
                    """
                    JEI:
                        (
                        <ALL>:
                        );
                    """
                    if dataframe[UTYPE][index] == "IPDU":
                        mml_command_activate = "ZJEI:ALL;"
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # JEA ADD UNIT TO THE UNIT POOL:
                    # ZJEA:UTYPE=IPDU,UIDX=3:IPADDR="10.40.119.129",IPADDRSEC="10.41.119.129",IPADDRLOGINT="169.250.0.4":;
                    """
                    JEA:
                    (
                    UTYPE = <IPDU | GISU | ALL>,
                    UIDX = <unit index of the unit>:
                    [IPADDR = <external ip address of the unit>],
                    [IPADDRSEC = <secondary external ip address of the unit>],
                    [IPADDRLOGINT = <internal logical ip address of the unit>]
                    );
                    """
                    if dataframe[UTYPE][index] == "IPDU":
                        mml_command = "ZJEA:"
                        mml_command = Core.formar_mml(mml_command, parametro="UTYPE",valor=dataframe[UIDX][index],separador=",",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UIDX",valor=dataframe[UIDX][index],separador=":",comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPADDR",valor=dataframe[IPADDR][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IPADDRSEC",valor= dataframe[IPADDRSEC][index],separador=",",comillas="\"")
                        mml_command = Core.formar_mml(mml_command, parametro="IPADDRLOGINT",valor=dataframe[IPADDRLOGINT][index],separador=";",comillas="\"")
                        mml.append(mml_command)
                        cont+=1

                print(colored("Cantidad total de GISU's: ", "red"), end="")
                if str(gisu) == "nan":
                    gisu1 = int(input())
                else:
                    gisu1 = gisu
                    print(gisu1)

                # JEA ADD GISU's TO THE UNIT POOL:
                # ZJEA:UTYPE=IPDU,UIDX=3:IPADDR="10.40.119.129",IPADDRSEC="10.41.119.129",IPADDRLOGINT="169.250.0.4":;
                    """
                    JEA:
                    (
                    UTYPE = <IPDU | GISU | ALL>,
                    UIDX = <unit index of the unit>:
                    [IPADDR = <external ip address of the unit>],
                    [IPADDRSEC = <secondary external ip address of the unit>],
                    [IPADDRLOGINT = <internal logical ip address of the unit>]
                    );
                    """
                for gisu in range(gisu1):
                    mml_command = f"ZJEA:UTYPE=GISU,UIDX={gisu}"
                    mml.append(mml_command)
                    cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
