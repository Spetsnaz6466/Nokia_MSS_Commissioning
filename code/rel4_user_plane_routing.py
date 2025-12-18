from core import *

class Rel4_User_Plane_Routing(Core):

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
        hojas =  ['upd_creation', 'user_plane_analysis_final_res', 'user_plane_subanalysis']
        if hoja not in hojas:
            print(colored(f'{hoja} no es parte de {llave}'))
            return 0

        # Cargando datafill con la caracteristica en accion
        dataframe = Core.cargar_datafill_sheet(self, archivo, hoja, accion, df_version)
        # Dataframe Keys()
        #Core.variable_llaves(self, dataframe=dataframe)

        if hoja == "upd_creation":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            JF - User Plane Topology Data Handling
            # JFI INTERROGATE UPD  :   ZJFI:NUPD=UPDMGWALLIPV4:;
            # JFC CREATE UPD       :   ZJFC:NUPD=UPDMGWALLIPV4,UPD=0:BNCC=IPV4:NORM=BOTH,EMERG=BOTH:STOM=DC,TRUNK=N,,,:ACHM=0,,AOIPCLP=UPD,SOCOOR=N,TDINNB=N,TDMB=1,SOMMM=0,T38MS=N,,SIPMGWID=Y,,PPP=0,,SIPDTMF=0,PLBL=0,,,PTTG=N:DCODEC=EFR:::,,,,,:,;
            # JFA ADD MGW TO UPD   :   ZJFA:UPD=0:NMGW=MGVE4MSVE2V00:LDSH=1:RACC=N,RORIG=Y:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01179703","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'UPD_NAME_-NUPD-', 'UPD_ID_-UPD-',
                      'BNC_CHARACTERISTICS_-BNCC-', 'NORMAL_CATEGORY_CALLS_-NORM-',
                      'EMERGENCY_CATEGORY_CALLS_-EMERG-', 'SPEECH_TRANSMISSION_OPTIMISATION_METHOD_-STOM_-',
                      'TRUNK_CAPABILITY_-TRUNK-', 'DEFAULT_CODEC_-DCODEC-', 'MGW_NAME_-NMGW-',  'MGW_ID_-MGW-',
                      'LOAD_SHARING_WEIGHT_-LDSH-',  'OVERLOAD_REDIRECTION_ACCEPTION_-RACC-',  'OVERLOAD_REDIRECTION_ORIGINATION_-RORIG-',
                      'IWF_Capability_-IWFCAP-',  'IWF_STATUS_-IWFSTAT-', 'INCOMING_BEARER_REDIRECTION_ALLOWANCE_-IBRA-',
                      'OUTGOING_BEARER_REDIRECTION_CAPABILITY_-OBRC-', 'CODEC_MODIFICATION_SUPPORT_-CMS-', 'AUDIO_CALL_HANDLING_METHOD_-ACHM-',
                      'IPNWR_-IPNWR-', 'TONE_DETECTION_IN_INCOMING_NB_TERMINATIONS_-TDINNB-',  'CONTROLLING_TONE_DETECTION_IN_MB_TERMINATIONS_-TDMB-',
                      'SDP_OFFER_MEDIA_MODIFICATION_METHOD_-SOMMM-', 'OFFERING_T.38_MEDIA_IN_SETUP_PHASE_-T38MS-',
                      'TANDEM_FREE_3G_OPERATION_-TFO3G-', 'DESTINATION_UPD_-DEST-',  'FAX_PREFERENCE_LIST_-FPL-',
                      'SEND_MGW-ID_IN_SIP-I_INVITE_-SIPMGWID-', 'SEND_OOBTC_INDICATOR_IN_SDP_ON_SIP-I_-OOBTC-',
                      'AOIP_CODEC_LIST_PREFERENCE_-AOIPCLP-', 'PREFERRED_PACKETIZATION_PERIOD_-PPP-', 'CONTROL_OVER_INCOMING_SPEECH_CODEC_LIST_-SOCOOR-',
                      'MID-CALL_CODEC_NEGOTIATION_SUPPORT_-MCCN-', 'CDC_NAME_-NCDC-', 'CDC_PRIORITY_-CDCPR-', 'RESTRICT_INCOMING_T.38_MEDIA_OFFER_-T38REST-',
                      'NEGOTIATING_ENCODING_LAW_FOR_G.711_CODEC_-ENLAWNEG-', 'DTMF_SENDING_METHOD_ON_SIP_-SIPDTMF-', 'PAYLOAD_NUMBER_BLACKLIST_IN_SIP_SDP_-PLBL-',
                      'USER_PLANE_REFERENCE_POINT_FOR_SIP_-UPRSIP-', 'RR_BANDWIDTH_-RR-', '_RS_BANDWIDTH_-RS-', 'RRH_BANDWIDTH_-RRH-',
                      'RSH_BANDWIDTH_-RSH-', 'BACKUP_RSH-RRH_FOR_MGW_-BRSRR-', 'RTCP_BANDWIDTH_CONTROL_PARAMETERS_USAGE_-RTCP-',
                      'MAXIMAL_VALUE_OF_THE_PACKET_TIME_-MAXPTIME-', 'REDUNDANCY_FOR_AMR-AMR-WB_CODEC_-REDUNDANCY-', 'CODEC_OPTIMIZATION_ON_NATIVE_SIP_-CDCOPTSIP-',
                      'PREFER_TRANSCODING_TO_TRANSPARENCY_WITH_G711_-PTTG-', 'PAYLOAD_NUMBER_FOR_NTE_-PTNTE-' ]

            # Asignacion de parametros
            NUPD = llaves[2]
            UPD = llaves[3]
            BNCC = llaves[4]
            NORM = llaves[5]
            EMERG = llaves[6]
            STOM = llaves[7]
            TRUNK = llaves[8]
            DCODEC = llaves[9]
            NMGW = llaves[10]
            MGW = llaves[11]
            LDSH = llaves[12]
            RACC = llaves[13]
            RORIG = llaves[14]
            IWFCAP = llaves[15]
            IWFSTAT = llaves[16]
            IBRA = llaves[17]
            OBRC = llaves[18]
            CMS = llaves[19]
            ACHM = llaves[20]
            IPNWR = llaves[21]
            TDINNB = llaves[22]
            TDMB = llaves[23]
            SOMMM = llaves[24]
            T38MS = llaves[25]
            TFO3G = llaves[26]
            DEST = llaves[27]
            FPL = llaves[28]
            SIPMGWID = llaves[29]
            OOBTC = llaves[30]
            AOIPCLP = llaves[31]
            PPP = llaves[32]
            SOCOOR = llaves[33]
            MCCN = llaves[34]
            NCDC = llaves[35]
            CDCPR = llaves[36]
            T38REST = llaves[37]
            ENLAWNEG = llaves[38]
            SIPDTMF = llaves[39]
            PLBL = llaves[40]
            UPRSIP = llaves[41]
            RR = llaves[42]
            RS = llaves[43]
            RRH = llaves[44]
            RSH = llaves[45]
            BRSRR = llaves[46]
            RTCP = llaves[47]
            MAXPTIME = llaves[48]
            REDUNDANCY = llaves[49]
            CDCOPTSIP = llaves[50]
            PTTG = llaves[51]
            PTNTE = llaves[52]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clase = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():

                    # JFI INTERROGATE UPD
                    # ZJFI:NUPD=UPDMGWALLIPV4:;
                    """
                        JFI: ( NUPD = <UPD name> | UPD = <UPD ID> );
                    """
                    if str(dataframe[NUPD][index]) != clase :
                        clase = str(dataframe[NUPD][index])
                        mml_command_activate = "ZJFI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NUPD",valor=dataframe[NUPD][index],separador=":;", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZJFC
                    # ZJFC:NUPD=UPDMGWALLIPV4,UPD=0:BNCC=IPV4:NORM=BOTH,EMERG=BOTH:STOM=DC,TRUNK=N,,,:ACHM=0,,AOIPCLP=UPD,SOCOOR=N,TDINNB=N,TDMB=1,SOMMM=0,T38MS=N,,SIPMGWID=Y,,PPP=0,,SIPDTMF=0,PLBL=0,,,PTTG=N:DCODEC=EFR:::,,,,,:,;
                    """
                        JFC: (
                        (NUPD = <UPD name>),
                        [UPD = <UPD ID> | <generated> def]:
                        (BNCC = AAL2 | IPV4 | IPV6 | IP):
                        (NORM = PREP|ESTB|BOTH),
                        (EMERG = PREP|ESTB|BOTH):
                        [STOM = CN|DC | <DC> def],
                        [TRUNK = Y|N | <N> def],
                        [IBRA = Y|N <option> | <N> def],
                        [OBRC = Y|N <option> | <N> def],
                        [CMS = 0|1|2|3 <option> | <0> def],
                        [ACHM = 0|1|2 <option> | <0> def],
                        [MCCN = 0|1|2|3 <option> | <0> def],
                        [AOIPCLP = UPD|CHT <option> | <UPD> def],
                        [SOCOOR = Y|N | <N> def],
                        [TDINNB = Y|N <option> | <N> def],
                        [TDMB = 1|2 <option> | <1> def],
                        [SOMMM = 0|1 <option> | <0> def],
                        [T38MS = Y|N <option> | <N> def],
                        [T38REST = Y|N <option> | <N> def],
                        [SIPMGWID = Y|N <option> | <Y> def],
                        [OOBTC = NONE|SIPI|ALL <option> | <SIPI> def],
                        [PPP = 0|1|2|3 | <0> def],
                        [ENLAWNEG = Y|N <option> | <N> def],
                        [SIPDTMF = 0|1|2 <option> <0> def],
                        [PLBL = 0|1|...|7 <option> | <0> def],
                        [CDCOPTSIP = Y|N <option> | <N> def],
                        [PTNTE = 0|96-127 <option> | <0> def],
                        [PTTG = Y|N | <N> def]:
                        [DCODEC= G711 | EFR| FR|UMTSAMR2 | <G711> def]:
                        [IPNWR = <IPNWR> <option> | <current> def]:
                        [UPRSIP = DEFAULT|MBSIPI|MBLTE | <DEFAULT> def]:
                        [RR = <RR bandwidth> | <0> def],
                        [RS = <RS bandwidth> | <0> def],
                        [RRH = <RRH bandwidth> | <3000> def],
                        [RSH = <RSH bandwidth> | <4000> def],
                        [BRSRR = <PRE|CON|NOE | <PRE> def],
                        [RTCP = Y|N <N> def]:
                        [MAXPTIME = 20|40|...|240 | <20> def],
                        [REDUNDANCY = Y|N | <N> def]
                        );
                    """
                    if str(dataframe[UPD][index]) != 'nan' :
                        user_plane = str(dataframe[UPD][index])
                        mml_command = "ZJFC:"
                        mml_command = Core.formar_mml(mml_command, parametro="NUPD",valor=dataframe[NUPD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPD" , valor=dataframe[UPD][index] ,separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BNCC",valor=dataframe[BNCC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NORM",valor=dataframe[NORM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EMERG",valor=dataframe[EMERG][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="STOM",valor=dataframe[STOM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TRUNK",valor=dataframe[TRUNK][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IBRA",valor=dataframe[IBRA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OBRC",valor=dataframe[OBRC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CMS",valor=dataframe[CMS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ACHM",valor=dataframe[ACHM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MCCN",valor=dataframe[MCCN][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="AOIPCLP",valor=dataframe[AOIPCLP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SOCOOR",valor=dataframe[SOCOOR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TDINNB",valor=dataframe[TDINNB][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="TDMB",valor=dataframe[TDMB][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SOMMM",valor=dataframe[SOMMM][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="T38MS",valor=dataframe[T38MS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="T38REST",valor=dataframe[T38REST][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SIPMGWID",valor=dataframe[SIPMGWID][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OOBTC",valor=dataframe[OOBTC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PPP",valor=dataframe[PPP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ENLAWNEG",valor=dataframe[ENLAWNEG][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SIPDTMF",valor=dataframe[SIPDTMF][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PLBL",valor=dataframe[PLBL][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CDCOPTSIP",valor=dataframe[CDCOPTSIP][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PTNTE",valor=dataframe[PTNTE][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PTTG",valor=dataframe[PTTG][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DCODEC",valor=dataframe[DCODEC][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IPNWR",valor=dataframe[IPNWR][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPRSIP",valor=dataframe[UPRSIP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RR",valor=dataframe[RR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RS",valor=dataframe[RS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RRH",valor=dataframe[RRH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RSH",valor=dataframe[RSH][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="BRSRR",valor=dataframe[BRSRR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RTCP",valor=dataframe[RTCP][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MAXPTIME",valor=dataframe[MAXPTIME][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="REDUNDANCY",valor=dataframe[REDUNDANCY][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

                    # JFA ADD MGW TO UPD
                    # ZJFA:UPD=0:NMGW=MGVE4MSVE2V00:LDSH=1:RACC=N,RORIG=Y:;
                    """
                        JFA: ( NUPD = <UPD name> | UPD = <UPD ID> ):
                        ( NMGW = <MGW name> | MGW = <MGW ID> )...:
                        [ LDSH = <Load sharing weight> ]...:
                        [ RACC = <Accepting overload traffic redirection >,
                        RORIG = <Originating overload traffic redirection> ]...;
                    """
                    if str(dataframe[NMGW][index]) != 'nan' :
                        mml_command = "ZJFA:"
                        mml_command = Core.formar_mml(mml_command, parametro="NUPD",valor=dataframe[NUPD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPD",valor=user_plane,separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="NMGW",valor=dataframe[NMGW][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="MGW",valor=dataframe[MGW][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="LDSH",valor=dataframe[LDSH][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RACC",valor=dataframe[RACC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RORIG",valor=dataframe[RORIG][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont

        if hoja == "user_plane_analysis_final_res":

            #-------------------------------# COMANDOS MML #-------------------------------#
            #            JU - User Plane Analysis Handling
            # JUQ INTERROGATE FINAL RESULT  :   ZJUQ:NAME=PUPUPD0:;
            # JUR CREATE FINAL RESULT       :   ZJUR:PUPUPD0,PUPD,CONT:PUPD=0:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01170333","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $', 'NAME_OF_FINAL_RESULT', 'PHASE_OF_RESULT',
                      'RESULT_ID', 'CMNI', 'ICBNC', 'PUPD', 'SAI', 'SBNC', 'SUPD']

            # Asignacion de parametros
            NAME_OF_FINAL_RESULT= llaves[2]
            PHASE_OF_RESULT= llaves[3]
            RESULT_ID= llaves[4]
            CMNI= llaves[5]
            ICBNC= llaves[6]
            PUPD= llaves[7]
            SAI= llaves[8]
            SBNC= llaves[9]
            SUPD= llaves[10]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():


                    # ZJUQ:NAME=PUPUPD0:;
                    """
                        JUQ:([<name of final result> |
                        <phase of final result>] | <all> def);
                    """
                    if str(dataframe[NAME_OF_FINAL_RESULT][index]) != 'nan' :
                        mml_command_activate = "ZJUQ:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=",", comillas="")
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="PHASE",valor=dataframe[PHASE_OF_RESULT][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZJUR:PUPUPD0,PUPD,CONT:PUPD=0:;
                    """
                        JUR:<name of final result>,
                        <result phase>,
                        [<result identifier> | CONT def]:
                        ([CMNI=<CMN indicator>] |
                        [ICBNC=<inter-connecting BNC characteristics>] |
                        [PUPD=<preceding user plane destination>] |
                        [SAI=<succeeding action indicator>] |
                        [SBNC=<succeeding BNC characteristics>] |
                        [SUPD=<succeeding user plane destination>]);
                    """
                    if str(dataframe[NAME_OF_FINAL_RESULT][index]) != 'nan' :
                        mml_command = "ZJUR:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_FINAL_RESULT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[PHASE_OF_RESULT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[RESULT_ID][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="CMNI",valor=dataframe[CMNI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ICBNC",valor=dataframe[ICBNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PUPD",valor=dataframe[PUPD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAI",valor=dataframe[SAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SBNC",valor=dataframe[SBNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUPD",valor=dataframe[SUPD][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1

            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont





        if hoja == "user_plane_subanalysis":
            #-------------------------------# COMANDOS MML #-------------------------------#
            #            JU - User Plane Analysis Handling
            # JUI INTERROGATE SUBANALYSIS :   ZJUI:NAME=PUPSIANA;
            # JUC CREATE SUBANALYSIS      :   ZJUC:PUPSIANA,START,PUPD:PSIGT=TRUNK:RES=PUPUPD0,DEFRES=PUPSTOP:UNKRES=PUPSTOP:;
            # JUM MODIFY SUBANALYSIS      :   ZJUM:PUPSIANA,ADD:VALUE=,RES=PUPUPD0:;
            ##################################################################################################
            print(colored("Documento MML Commands a usar: DN01170333","green"))

            # llaves de la hoja:
            llaves = ['Unnamed: 0', 'ACTION $',
                      'NAME_OF_SUBANALYSIS',
                      'POSITION_OF_SUBANALYSIS',
                      'NAME_OF_SOURCE_SUBANALYSIS',
                      'ANALYSIS_PHASE',
                      'EMERGENCY_CALL_INDICATOR_-EMCI-',
                      'INTER-MSS_HO_INDICATOR_-IMSSHI-',
                      'ORIGINAL_DIALLING_CLASS_-ODC-',
                      'OLCM_USAGE_INDICATOR_-OLCMI-',
                      'PRECEDING_ACTION_INDICATOR_-PAI-',
                      'PRECEDING_BCU-ID_-PBCU-',
                      'PRECEDING_BNC_CHARACTERISTICS_-PBNC-',
                      'PRECEDING_SIGNALLING_TYPE_-PSIGT-',
                      'PRECEDING_UPD_-PUPD-',
                      'PRECEDING_UPDR_-PUPDR-',
                      'SUCCEEDING_ACTION_INDICATOR_-SAI-',
                      'SUCCEEDING_BCU-ID_-SBCU-',
                      'SUCCEEDING_BNC_CHARACTERISTICS_-SBNC-',
                      'SUCCEEDING_SIGNALLING_TYPE_-SSIGT-',
                      'SUCCEEDING_UPD_-SUPD-',
                      'SUCCEEDING_UPDR_-SUPDR-',
                      'USER_PLANE_BEARER_REQUIREMENT_-UPBREQ-',
                      'RESULT_OF_ANALYSIS_-_RES',
                      'RESULT_OF_ANALYSIS_-_ANA',
                      'DEFAULT_RESULT_OF_ANALYSIS_-_DEFRES',
                      'DEFAULT_RESULT_OF_ANALYSIS_-_DEFANA',
                      'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKRES',
                      'RESULT_OF_UNKNOWN_ATTRIBUTE_-_UNKANA',
                      'FORCED_NON_CMN_MODE_INDICATOR_-FORCEDNONCMNMODEINDICATOR-' ]

            # Asignacion de parametros
            NAME_OF_SUBANALYSIS= llaves[2]
            POSITION_OF_SUBANALYSIS= llaves[3]
            NAME_OF_SOURCE_SUBANALYSIS= llaves[4]
            ANALYSIS_PHASE= llaves[5]
            EMCI = llaves[6]
            IMSSHI = llaves[7]
            ODC = llaves[8]
            OLCMI = llaves[9]
            PAI = llaves[10]
            PBCU = llaves[11]
            PBNC = llaves[12]
            PSIGT = llaves[13]
            PUPD = llaves[14]
            PUPDR = llaves[15]
            SAI = llaves[16]
            SBCU = llaves[17]
            SBNC = llaves[18]
            SSIGT = llaves[19]
            SUPD = llaves[20]
            SUPDR = llaves[21]
            UPBREQ = llaves[22]
            RES = llaves[23]
            ANA = llaves[24]
            DEFRES = llaves[25]
            DEFANA = llaves[26]
            UNKRES = llaves[27]
            UNKANA = llaves[28]
            FORCEDNONCMNMODEINDICATOR = llaves[29]

            if accion == "CREATE":
                # Lista para almacenar comandos MML
                mml = []
                mml_activate = []
                clave = ""

                # Contador de comandos
                cont=0

                for index, row in dataframe.iterrows():
                    cont+=1

                    # ZJUI:NAME=PUPSIANA;
                    """
                        JUI:(NAME=<name of subanalysis> |
                        ATTR=<name of attribute> |
                        RES=<final result when attribute is matched> |
                        ANA=<next subanalysis when attribute is matched> |
                        DEFRES=<final result when attribute is not matched> |
                        DEFANA=<next subanalysis when attribute is not matched> |
                        UNKRES=<final result when attribute does not exist> |
                        UNKANA=<next subanalysis when attribute does not exist> |
                        UNFIX=<interrogate unfixed subanalyses> # def |
                        START=<interrogate starting subanalyses> # def ) :
                        [VALUE=<value of attribute> |
                        STATE=(TEST | NORMAL | BOTH) |
                        PHASE=<PHASE of subanalysis> |];
                    """
                    if str(dataframe[NAME_OF_SUBANALYSIS][index]) != clave :
                        clave = str(dataframe[NAME_OF_SUBANALYSIS][index])
                        mml_command_activate = "ZJUI:"
                        mml_command_activate = Core.formar_mml(mml_command_activate, parametro="NAME",valor=dataframe[NAME_OF_SUBANALYSIS][index],separador=";", comillas="")
                        mml_activate.append(mml_command_activate)
                        cont+=1

                    # ZJUC:PUPSIANA,START,PUPD:PSIGT=TRUNK:RES=PUPUPD0,DEFRES=PUPSTOP:UNKRES=PUPSTOP:;
                    """
                        JUC:<name of subanalysis>,
                        (START | CONT def), <analysis phase>:
                        EMCI=<emergency call indicator> |
                        IMSSHI=<inter MSS handover indicator> |
                        ODC=<original dialling class> |
                        OLCMI=<OLCM usage indicator> |
                        PAI=<preceding action indicator> |
                        PBCU=<preceding BCU—ID> |
                        PBNC=<preceding BNC characteristics> |
                        PSIGT=<preceding signalling type> |
                        PUPD=<preceding user plane destination> |
                        PUPDR=<preceding UPDR> |
                        SAI=<succeeding action indicator> |
                        SBCU=<succeeding BCU—ID> |
                        SBNC=<succeeding BNC characteristics> |
                        SSIGT=<succeeding signalling type> |
                        SUPD=<succeeding user plane destination> |
                        SUPDR=<succeeding UPDR> |
                        UPBREQ=<user plane bearer requirement> :
                        (RES=<final result when attribute is matched> |
                        ANA=<next subanalysis when attribute is matched>),
                        (DEFRES=<default result when attribute is not
                        matched> |
                        DEFANA=<next subanalysis when attribute is not
                        matched>):
                        [UNKRES=<final result when attribute does not
                        exist> |
                        UNKANA=<next subanalysis when attribute does not
                        exist>];
                    """
                    if str(dataframe[POSITION_OF_SUBANALYSIS][index]) in ['CONT', 'START', 'COPY' ] :
                        mml_command = "ZJGC:"
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[NAME_OF_SUBANALYSIS][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[POSITION_OF_SUBANALYSIS][index],separador=",", comillas="")
                        cont+=1

                    if str(dataframe[POSITION_OF_SUBANALYSIS][index]) in [ 'PUPD', 'SBNC', 'CMN', 'SUPD', 'SAI', 'ICBNC']  :
                        mml_command = Core.formar_mml(mml_command, parametro="", valor=dataframe[ANALYSIS_PHASE][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="EMCI",valor=dataframe[EMCI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="IMSSHI",valor=dataframe[IMSSHI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ODC",valor=dataframe[ODC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="OLCMI",valor=dataframe[OLCMI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PAI",valor=dataframe[PAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PBCU",valor=dataframe[PBCU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PBNC",valor=dataframe[PBNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PSIGT",valor=dataframe[PSIGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PUPD",valor=dataframe[PUPD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="PUPDR",valor=dataframe[PUPDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SAI",valor=dataframe[SAI][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SBCU",valor=dataframe[SBCU][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SBNC",valor=dataframe[SBNC][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SSIGT",valor=dataframe[SSIGT][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUPD",valor=dataframe[SUPD][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="SUPDR",valor=dataframe[SUPDR][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UPBREQ",valor=dataframe[UPBREQ][index],separador=":", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="RES",valor=dataframe[RES][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="ANA",valor=dataframe[ANA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFRES",valor=dataframe[DEFRES][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="DEFANA",valor=dataframe[DEFANA][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UNKRES",valor=dataframe[UNKRES][index],separador=",", comillas="")
                        mml_command = Core.formar_mml(mml_command, parametro="UNKANA",valor=dataframe[UNKANA][index],separador=";", comillas="")
                        mml.append(mml_command)
                        cont+=1


            # Grabando comandos ...
            Core.grabando(self, mss_dir, llave, hoja, mml, mml_activate )
            print(colored(f"Se han creado {cont} comandos MML", "green"))
            return cont
