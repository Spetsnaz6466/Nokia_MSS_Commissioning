from core import *
from termcolor import colored
from parametros import *

class MSS(Core):

    def __init__(self, customer, tipo_elemento, name):
        super().__init__(customer,tipo_elemento)
        self.name = name

    def imprimir(self):
        print(f"\nMSS Data: {self.name}")

    def crear_directorio_trabajo(self):
        """
        Se crea el directorio de trabajo con nombre del elemento del cliente, advierte en rojo si el directorio existe
        (ex: Telefonica/MSS)
        """
        #os.system("ls -dl */")
        path_ = os.getcwd()
        dir_trabajo = self.customer + "/" + self.elemento
        os.chdir(dir_trabajo) #  print(os.getcwd())
        if not os.path.isdir(self.name):
            print(colored(f'Creando directorio del mss: {self.name}',"green"))
            os.mkdir(self.name)
            os.chdir(self.name)
            dir_trabajo = os.getcwd()
        else:
            print(colored(f'Directorio de mss previamente creado: {self.name}',"yellow"))
            os.chdir(self.name)
            dir_trabajo = os.getcwd()
        os.chdir(path_)
        # print(colored(dir_trabajo,"red"))
        return dir_trabajo

    def crear_directorio_categoria(self,llave):
        """
        Se crea el directorio de trabajo con nombre del elemento del cliente, advierte en rojo si el directorio existe
        (ex: Telefonica/MSS/MSSING20)
        """
        #os.system("ls -dl */")
        path_ = os.getcwd()
        dir_trabajo = self.customer + "/" + self.elemento +  "/" + self.name
        os.chdir(dir_trabajo) #
        # print(os.getcwd())

        if not os.path.isdir(llave):
            print(colored(f'Creando directorio de Categoria: {llave}',"green"))
            os.mkdir(llave)
        else:
            print(colored(f'Directorio de Categoria previamente creado: {llave}',"yellow"))
        os.chdir(path_)

    def crear_comando_mml(self, diccionario, archivo, accion,mss_dir, df_version):
        """
        Esta funcion crea los objetos usando  las categorias y hojas relacionadas
        diccionario : diccionario creado de la hoja Index o definido manualmente líneas abajo
        archivo     : nombre del archivo Excel
        accion      : tipo de trabajo: Create, delete, modify
        mss_dir     : Nombre del directorio: cliente,(mss/mgw), nombre particular del elemento (ex: Telefonica/MSS/MSSING20)
        """
        print(diccionario.keys())
        total = 0
        cont = 1

        #------------------------ CLASES / HOJAS CONFIGURABLES------------------------#
        """ Use esta seccion para para definir clases y hojas con las que deseen trabajar, formato a usar DICCIONARIO """
        """diccionario = {
                       'ANNOUNCEMENTS':  ['announcement_parameters', 'voice_announcement']
        }"""
        #-----------------------------------------------------------------------------#

        for llave in diccionario:

            # Creando directorio por categorias
            # diccionario = {  'ROUTING':    ['subdestinations']   }
            longitud = str(len(diccionario.keys()))
            llave2 = f"{str(cont)}/{longitud}  {llave}"
            #MSS.crear_directorio_categoria(self,llave)
            hojas = diccionario[llave]

            if llave == "ROUTING":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Routing.mss_cloud(self, archivo, llave, hoja, accion, mss_dir,df_version)
                    total = total + suma

            elif llave == "DIGIT_ANALYSES":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Digit_Analyses.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "ANNOUNCEMENTS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Announcement.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "CELLULAR_NETWORK":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Cellular_Network.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "MISCELLANEOUS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Micelaneus.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, gisu, df_version)
                    total = total + suma

            elif llave == "CCBS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = CCBS.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "CHARGING":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Charging.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, chu, df_version)
                    total = total + suma

            elif llave == "LOGICAL_ADDRESS_SUPPORT":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Logical_Address_Support.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "CONNECTIONS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Connections.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "MISCELLANEOUS_PARAMETERS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Miscelaneus_Parameters.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "SIP":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = SIP.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "TCP_IP_DEFINITIONS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    TCP_IP_Definitions.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)

            elif llave == "EOS_AND_FUNCTION_ANALYSES":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Eos_and_Function_Analyses.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "SIGNALLING":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Signalling.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "NW_AND_NE_SPECIFIC_PARAMETERS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = NW_AND_NE_Specific_Parameters.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "IN_SERVICES":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = In_Services.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "SIGNALLING_PARAMETERS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Signalling_Parameters.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "REL4_MGW_AND_CDS_NETWORK":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Rel4_MGW_and_CDS_Network.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "GPRS":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = GPRS.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "DATE_AND_TIME":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Date_and_Time.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "SMSC_ANALYSES":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Smsc_Analyses.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "REL4_USER_PLANE_ROUTING":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    suma = Rel4_User_Plane_Routing.mss_cloud(self, archivo, llave, hoja, accion, mss_dir, df_version)
                    total = total + suma

            elif llave == "MEASUREMENT":
                MSS.enmarcar(self, llave2, "red", "#")
                MSS.crear_directorio_categoria(self,llave)
                for hoja in hojas:
                    pass
                    # Measurement.mss_cloud(self, archivo, llave, hoja, accion, mss_dir)
            cont+=1
        return total
