import logging
from bs4 import BeautifulSoup as bs
# from bs4.formatter import XMLFormatter
# from collections import namedtuple
import json
import xml.dom.minidom as mini
import openpyxl as xl
from openpyxl.drawing.image import Image
# from openpyxl.worksheet.header_footer import HeaderFooter
# import xlsxwriter as xw
# import pandas as pd
import datetime as dt
from lxml import etree
import re
import math
import numpy as np

import uuid
 
def generateUUID():
    return str(uuid.uuid4())

logger = logging.getLogger("logger")
f_handler = logging.FileHandler('Middleware.log', encoding= "utf-8")
logger.addHandler(f_handler)
logger.setLevel(logging.INFO)



def format_xml(xml, xml_version="1.0", encoding="utf-8"):
    # def format_xml(xml: bs4.BeautifulSoup, xml_declaration: bool = False) -> str:
    '''
    Formats an XML document represented as a Beautifulsoup object by adding line breaks
    and indentation with tabs to each XML element, and removing any extra empty lines.
    Optionally adds an XML declaration before the root element of the document.
    
    :param xml: A Beautifulsoup object formated as string representing an XML document.
    :param xml_declaration: A boolean indicating whether to add an XML declaration before the root element.
    :return: A formatted string representation of the input XML document.
    '''
    logger.info("format_xml() wurde aufgerufen")

    xml_string = str(xml)

    # Parse the XML string
    dom = mini.parseString(xml_string)
    
    # Get the root element of the XML document
    root_element = dom.documentElement
    # Set the XML declaration and encoding
    xml_declaration = '<?xml version="{}" encoding="{}"?>\n'.format(xml_version, encoding)
    
    # Format the XML document to have each tag in a new line and use tabs for indentation
    xml_formatted = xml_declaration + root_element.toprettyxml(indent="\t", newl="\n")
    
    # Remove empty lines from the formatted XML
    xml_formatted = "\n".join([s for s in xml_formatted.strip().splitlines() if s.strip()])
    
    # Return the formatted XML string
    return xml_formatted

 
def remove_empty_tags(bs_object):
    logger.info("remove_empty_tags() wurde aufgerufen")
    has_empty_tags = True
    while has_empty_tags:
        has_empty_tags = False
        for tag in bs_object.find_all():
            if len([t for t in tag.contents if t != "\n"]) == 0:
                tag.decompose()
                has_empty_tags = True
    return bs_object


def log_empty_tags(xml_data):
    logger.info("log_empty_tags() wurde aufgerufen")
    root = etree.fromstring(xml_data)
    for element in root.iter():
        if not element.text and len(element) == 0:
            logger.info(f"Warnung!!! Folgender Tag ist leer: {element.tag} --> Er steht in Zeile: {element.sourceline}")


# def log_empty_tags(bs_object):
#     logger.info("log_empty_tags() wurde aufgerufen")
#     for tag in bs_object.find_all():
#         if len([t for t in tag.contents if t != "\n"]) == 0:
#             logger.info(f"Warnung!!! Folgender Tag ist leer: {tag.name} --> Er steht in Zeile: {tag.sourceline}")

# --------------- Berechnungen -----------------
def convert_dateTime_to_stringList(list):
    return " ".join([str(i) for i in list])

def convert_to_stringList(number_list, num_decimal_places):
    return " ".join([f"{i:.{num_decimal_places}f}" for i in number_list])

def round_up_if_not_zero(number, num_decimal_places):
    multiplier = 10 ** num_decimal_places
    rounded_number = math.ceil(number * multiplier) / multiplier
    return rounded_number

def update_variables_dict(variables_dict, nk_DUT, nk_ref, nkR):
    logger.info("update_variables_dict() wurde aufgerufen")
    variables_dict["referenceValuesK"] = [i + 273.15 for i in variables_dict["referenceValuesC"]]
    variables_dict["refLowerK"] = round(min(variables_dict["referenceValuesK"]), nk_ref)
    variables_dict["refLowerC"] = round(min(variables_dict["referenceValuesC"]), nk_ref)
    variables_dict["refUpperK"] = round(max(variables_dict["referenceValuesK"]), nk_ref)
    variables_dict["refUpperC"] = round(max(variables_dict["referenceValuesC"]), nk_ref)
    variables_dict["measurementValuesK"] = [i + 273.15 for i in variables_dict["measurementValuesC"]]
    variables_dict["measurementDeviation"] = [i - j for i, j in zip(variables_dict["measurementValuesK"], variables_dict["referenceValuesK"])]
    variables_dict["measurementValuesR"] = [i for i in variables_dict["measurementValuesR"]]
        
    if variables_dict["dutIndicatorIDIssuer"] == "customer":
        variables_dict["dutIndicatorIDDe"] = "Inventar Nr."
        variables_dict["dutIndicatorIDEn"] = "Inventory No."
    if variables_dict["dutIndicatorIDIssuer"] == "manufacturer":
        variables_dict["dutIndicatorIDDe"] = "Serien Nr."
        variables_dict["dutIndicatorIDEn"] = "Serial no."
    
    # Hysterese
    einflussH = (max(variables_dict["referenceValuesK"]) - min(variables_dict["referenceValuesK"])) * 0.002
    variables_dict["einflussHystereseValue"] = round(einflussH / np.sqrt(3), nk_ref)
    variables_dict["uncertaintyHysteresisValue"] = round(einflussH, nk_ref)
    
    # Wert für Thermostat ins Englische übersetzen
    if variables_dict["thermostat"] == "Trockenblock":
        variables_dict["thermostatEn"] = "dry block"
    elif variables_dict["thermostat"] == "gerührtes Flüssigkeitsthermostat":
        variables_dict["thermostatEn"] = "stirred liquid bath"
    else:
        logger.info("'thermostat' hat einen ungültigen Wert!")

    # Datumsformat anpassen
    variables_dict["receiptDate"] = dt.datetime.strptime(variables_dict["receiptDate"], "%d.%m.%Y").strftime("%Y-%m-%d")
    variables_dict["beginPerformanceDate"] = dt.datetime.strptime(variables_dict["beginPerformanceDate"], "%d.%m.%Y").strftime("%Y-%m-%d")
    variables_dict["endPerformanceDate"] = dt.datetime.strptime(variables_dict["endPerformanceDate"], "%d.%m.%Y").strftime("%Y-%m-%d")


    logger.info(f"totalSampleTime: {variables_dict['totalSampleTime']}")
    variables_dict["totalSampleTimeMinutes"] = round(float(variables_dict["totalSampleTime"]) / 60)
    variables_dict["dutLength"] = variables_dict["dutLength"] / 1000
    variables_dict["dutOuterDiameter"] = variables_dict["dutOuterDiameter"] / 1000
    variables_dict["immersionDepth"] = variables_dict["immersionDepth"] / 1000
    variables_dict["humidityMin"] = (float(variables_dict["humidity"]) - 10) / 100
    variables_dict["humidityMax"] = (float(variables_dict["humidity"]) + 10) / 100
    variables_dict["humidityMinPercent"] = variables_dict["humidityMin"] * 100
    variables_dict["humidityMaxPercent"] = variables_dict["humidityMax"] * 100
    variables_dict["probeInputValueUnit"] = f"\{variables_dict['probeInputValueUnit']}"

    # Messwerte richtig runden
    variables_dict["referenceValuesK"] = convert_to_stringList(variables_dict["referenceValuesK"], nk_ref)
    variables_dict["referenceValuesC"] = convert_to_stringList(variables_dict["referenceValuesC"], nk_ref)
    variables_dict["measurementValuesK"] = convert_to_stringList(variables_dict["measurementValuesK"], nk_DUT)
    variables_dict["measurementValuesC"] = convert_to_stringList(variables_dict["measurementValuesC"], nk_DUT)
    variables_dict["measurementDeviation"] = convert_to_stringList(variables_dict["measurementDeviation"], nk_ref)
    variables_dict["measurementValuesR"] = convert_to_stringList(variables_dict["measurementValuesR"], nkR)
    variables_dict["referenceDateTime"] = convert_dateTime_to_stringList(variables_dict["referenceDateTime"])
    variables_dict["measurementUncertainty"] = [round_up_if_not_zero(i, nk_ref) for i in variables_dict["measurementUncertainty"]]
    variables_dict["measurementUncertainty"] = convert_dateTime_to_stringList(variables_dict["measurementUncertainty"])
    
    return variables_dict

def update_variables_dict_for_excel(variables_dict):
    logger.info("update_variables_dict_for_excel() wurde aufgerufen")
    variables_dict["customerAdress"] = variables_dict["customerStreet"] + " " + variables_dict["customerStreetNo"] + "   " + variables_dict["customerPostCode"] + " " + variables_dict["customerCity"]
    variables_dict["calibrationDate"] = variables_dict["endPerformanceDate"]
   
    return variables_dict
#------------------------------------- Start der Mainfunkton ------------------------------------------
def main(json_string, messdaten):
    
    variables_dict = {
        "middlewareName": "BAM - Middleware - Temperatur - DKD-R 5-1",
        "version": 4.1,
    }
            
    logger.info("------------------Start------------------")
    logger.info(f"Log vom: {dt.datetime.today().date()} um {dt.datetime.today().time()}")
    # logger.info(f"json_string = {json_string}")
    # logger.info(f"Typ des jason_string: {type(json_string)}")
    # logger.info(f"Messdaten = {messdaten}")
    # logger.info(f"Typ der Messdaten: {type(messdaten)}")

    json_variables = json.loads(json_string)
    variables_dict.update(json_variables)
    measurementData =json.loads(messdaten)
    logger.info(f"measurementData = {measurementData}")

    variables_dict["probeDescriptionContentDE"] = re.split(";", variables_dict["probeDescriptionContentDE"])
    variables_dict["probeDescriptionContentEN"] = re.split(";", variables_dict["probeDescriptionContentEN"])

    logger.info(f"variables_dict: {variables_dict}")

    temp_dict = {}
    for key, value in measurementData.items():
        if key == "referenceDateTime":
            temp_dict[key] = value
        else:
            temp_dict[key] = [float(elem.replace(",", ".")) for elem in value]
    measurementData = temp_dict
         
    # logger.info(f"measurementData = {measurementData}")
    # logger.info(f"Typ der measurementData: {type(measurementData)}")

    # Anzahl der Nachkommastellen für die Berechnungen festlegen
    nkR = 4
    if variables_dict["direktanzeige"] == "Ja":
        logger.info(f"Anzahl der Nachkommastellen (nk) des Prüflings: {[len((str(i).split(sep = '.')[1])) for i in measurementData['measurementValuesC']]}")
        nk_DUT = sorted([len((str(i).split(sep = '.')[1])) for i in measurementData['measurementValuesC']])[-1]
        logger.info(f"Das Max. der NK ist: {nk_DUT}")
        if nk_DUT >= 3:
            nk_ref = 3
        else:
            nk_ref = nk_DUT + 1
    else:
        nk_DUT = 3
        nk_ref = 3
        

    variables_dict.update(measurementData)
    variables_dict = update_variables_dict(variables_dict, nk_DUT, nk_ref, nkR)
    UUID = generateUUID()
    variables_dict["UUID"] = UUID    
    
    for key, value in variables_dict.items():
        logger.info(f"{key} {value}")
           
    norm = variables_dict["norm"]
    # norm = "DKD-R 5-1: 2018-09"
    logger.info(f"Norm: {norm}")
    if norm == "DKD-R 5-1: 2018-09":
        path = "C:\Python\BAM-dcc_DKD-R_5-1_Blanco_V6.2_DEMO.xml"
        # path = 'C:\\Labview_Python\\Middleware_Demonstrator\\Middleware_Demonstrator_v4\\BAM-dcc_DKD-R_5-1_Blanco_V6.xml'
    elif norm == "DKD-R 5-3 2018-09":
        path = "..."
    else:
        logger.info("Norm nicht gefunden!")

    with open(path, 'r', encoding= "utf-8") as f:
        pre_xml = f.read()

    # Schreiben der Variablen in das XML
    pre_xml = pre_xml.format(**variables_dict)

    # Erstellen des XML-Baums
    xml = bs(pre_xml, "xml", from_encoding="utf-8")

    #TODO: Prüfung auf gleiche Anzahl der Elemente in Liste de und en notwendig?  
    for string_de, string_en in zip(variables_dict["probeDescriptionContentDE"], variables_dict["probeDescriptionContentEN"]):
        # logger.info(f"string_de: {string_de}")
        tag_de = xml.new_tag(name = "dcc:content", attrs = {"lang": "de"})
        tag_de.string = string_de.strip()
        xml.find_all(name = "item", attrs = {"id": "itemProbe"})[0].description.append(tag_de)
        # logger.info(f"string_en: {string_en}")
        tag_en = xml.new_tag(name = "dcc:content", attrs = {"lang": "en"})
        tag_en.string = string_en.strip()
        xml.find_all(name = "item", attrs = {"id": "itemProbe"})[0].description.append(tag_en)

    # Löschen von Blöcken anhand der Varibalen 'direktanzeige'
    # logger.info(f"direktanzeige hat den Wert: {variables_dict['direktanzeige']}")
    if variables_dict["direktanzeige"] == "Ja":
        logger.info("Es handelt sich um einen Sensor MIT Direktanzeige")
        xml.find_all(name = "usedMethod", attrs = {"refType": "temperature_conversionProcedure"})[0].decompose()
        xml.find_all(name = "usedMethod", attrs = {"id": "measuringCurrent"})[0].decompose()
        xml.find_all(name = "usedMethod", attrs = {"id": "numberOfSamples"})[0].decompose()
        xml.find_all(name = "measuringEquipment", attrs = {"refType": "temperature_acquisitionUnitForItem"})[0].decompose()
        xml.find_all(name = "quantity", attrs = {"refType": "basic_measuredValue basic_arithmeticMean"})[0].decompose()
        xml.find_all(name = "quantity", attrs = {"refType": "temperature_itemTemperatureConverted temperature_ITS-90"})[0].decompose()
    elif variables_dict["direktanzeige"] == "Nein":
        logger.info("Es handelt sich um einen Sensor OHNE Direktanzeige")
        # logger.info(f"Folgender Block sollte gelöscht werden: {xml.find_all(name = 'item', attrs = {'id':'itemIndicator'})}")
        xml.find_all(name = "item", attrs = {"id": "itemIndicator"})[0].decompose()
        xml.find_all(name = "identification", attrs = {"refType": "temperature_itemProbeChannel"})[0].decompose()        
        xml.find_all(name = "quantity", attrs = {"refId": "itemIndicator", "refType": "basic_measuredValue temperature_ITS-90"})[0].decompose()
    else:
        logger.info("Direktanzeige nicht angegeben!")

    if variables_dict["probeChannel"] == " " or variables_dict["probeChannel"] == "":
        xml.find_all(name = "identification", attrs = {"refType": "temperature_itemProbeChannel"})[0].decompose()
    

    if variables_dict["eAktenNr"] == " " or variables_dict["eAktenNr"] == "":
        for tag in xml.find_all(name = "identification", attrs = {"refType": "basic_orderNumber"}):
            if tag.issuer.text == "calibrationLaboratory":
                tag.decompose()

    if variables_dict["customerNo"] == " " or variables_dict["customerNo"] == "":
        for tag in xml.find_all(name = "identification", attrs = {"refType": "basic_orderNumber"}):
            if tag.issuer.text == "customer":
                tag.decompose()

    if variables_dict["probeInputValue"] == " " or variables_dict["probeInputValue"] == "":
        xml.find_all(name = "usedMethod", attrs = {"id": "inputValue"})[0].decompose()
        xml.find_all(name = "quantity", attrs = {"refType": "temperature_inputValue"})[0].parent.parent.decompose()

    

    # xml = remove_empty_tags(xml)
    formatted_XML = format_xml(xml)
    
    with open(f"{variables_dict['newDocumentName']}.xml", 'w', encoding= "utf-8") as f:
        f.write(formatted_XML)

    # with open(f"C:\\Labview_Python\\Middleware_Demonstrator\\{variables_dict['newDocumentName']}.xml", 'w', encoding= "utf-8") as f:
    #     f.write(formatted_XML)
    
    logger.info(f"Das XML-Dokument {variables_dict['newDocumentName']}.xml wurde erfolgreich erstellt!") 

    with open(f'{variables_dict["newDocumentName"]}.xml', 'rb') as f:
        xml = f.read()
        log_empty_tags(xml)



if __name__ == "__main__":
    main()
    