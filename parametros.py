######################  PARAMETROS CONFIGURABLES  ######################
customer = "Telefonica"    # Nombre del Cliente
elemento_core = "MSS"     # Nombre del elemento de Core [MSS / MGW]
elemento_name = "MSSVE01"     # Nombre del elemento de red
df_version =  ""     # version del datafill a usar, vacio es para nuevo mss o v1.1 para version 1.1
accion = "CREATE"     # Tipo de accion del comando MML
gisu  = 85      # Numero total de GISU's desde cero
chu = 4   # Numero total de CHU's desde cero


#-----------------------------------------------------------#
#######################   CLASES ############################

from code.announcement import *
from code.ccbs import *
from code.cellular_network import *
from code.charging import *
from code.connections import *
from code.data_and_time import *
from code.digit_analyses import *
from code.eos_and_function_analyses import *
from code.gprs import *
from code.in_services import *
from code.logical_address_support import *
from code.measurement import *
from code.miscelaneus_parameters import *
from code.miscelaneus import *
from code.nw_and_ne_specific_parameters import *
from code.rel4_mgw_and_cds_network import *
from code.rel4_user_plane_routing import *
from code.routing import *
from code.signalling_parameters import *
from code.signalling import *
from code.sip import *
from code.smsc_analyses import *
from code.tcp_ip_definitions import *
