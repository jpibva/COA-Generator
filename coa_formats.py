"""Formatos y mapeos por defecto para el generador de COAs."""

DEFAULT_MICRO_FORMATS = {
    "Estándar": {
        "tipo": "simple",
        "descripcion": "Formato estándar genérico",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram,tpc"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
        ]
    },
    "Inabata / Korea": {
        "tipo": "simple",
        "descripcion": "Inabata y clientes coreanos",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "Negative", "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
        ]
    },
    "Livemore": {
        "tipo": "simple",
        "descripcion": "Livemore / Berry Blend",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Absence",  "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Absence",  "ingresar": False, "sinonimos": "listeria"},
            {"nombre": "STEC",                          "clave": "STEC",         "defecto": "Absence",  "ingresar": False, "sinonimos": "stec"},
            {"nombre": "Hepatitis A",                   "clave": "HepA",         "defecto": "Absence",  "ingresar": False, "sinonimos": "hepatitis a,hepatitis"},
            {"nombre": "Norovirus GI",                  "clave": "NorovirusGI",  "defecto": "Absence",  "ingresar": False, "sinonimos": "norovirus gi"},
            {"nombre": "Norovirus GII",                 "clave": "NorovirusGII", "defecto": "Absence",  "ingresar": False, "sinonimos": "norovirus gii"},
        ]
    },
    "Trader Joe's": {
        "tipo": "simple",
        "descripcion": "Trader Joe's / Core Fruit",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
            {"nombre": "E. Coli O157",                  "clave": "EcoliO157",    "defecto": "Negative", "ingresar": False, "sinonimos": "e. coli o157,ecoli o157"},
        ]
    },
    "VLM Kit Estándar": {
        "tipo": "simple",
        "descripcion": "VLM James Farm, Lidl, Kit estándar",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
            {"nombre": "Hepatitis A",                   "clave": "HepA",         "defecto": "Negative", "ingresar": False, "sinonimos": "hepatitis a,hepatitis"},
            {"nombre": "Norovirus",                     "clave": "Norovirus",    "defecto": "Negative", "ingresar": False, "sinonimos": "norovirus"},
        ]
    },
    "Sysco": {
        "tipo": "simple",
        "descripcion": "Estándar + Hepatitis A y Norovirus",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
            {"nombre": "Hepatitis A",                   "clave": "HepA",         "defecto": "Negative", "spec": "Negative in 25 g", "ingresar": False, "sinonimos": "hepatitis a,hepatitis"},
            {"nombre": "Norovirus",                     "clave": "Norovirus",    "defecto": "Negative", "spec": "Negative in 25 g", "ingresar": False, "sinonimos": "norovirus"},
        ]
    },
    "Woodland Partners": {
        "tipo": "simple",
        "descripcion": "Woodland Partners convencional y orgánico",
        "parametros": [
            {"nombre": "Total Plate Count",             "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",               "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                       "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                         "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                          "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Staphylococcus aureus",         "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                  "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
        ]
    },
    "Woolworths / Macro": {
        "tipo": "simple",
        "descripcion": "Woolworths y Macro",
        "parametros": [
            {"nombre": "Total Plate Count",                    "clave": "TPC",          "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",                      "clave": "Coliforms",    "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                              "clave": "Ecoli",        "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast",                                "clave": "Yeast",        "defecto": "",         "ingresar": True,  "sinonimos": "yeast"},
            {"nombre": "Mold",                                 "clave": "Mold",         "defecto": "",         "ingresar": True,  "sinonimos": "mold,moulds"},
            {"nombre": "Coagulase-positive staphylococci",     "clave": "Staph",        "defecto": "<10",      "ingresar": False, "sinonimos": "coagulase-positive staphylococci,staphylococcus,coagulase"},
            {"nombre": "Salmonella sp.",                       "clave": "Salmonella",   "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria sp.",                         "clave": "Listeria",     "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
            {"nombre": "Hepatitis A",                          "clave": "HepA",         "defecto": "Negative", "ingresar": False, "sinonimos": "hepatitis a,hepatitis"},
            {"nombre": "Norovirus GI",                         "clave": "NorovirusGI",  "defecto": "Absence",  "ingresar": False, "sinonimos": "norovirus gi"},
            {"nombre": "Norovirus GII",                        "clave": "NorovirusGII", "defecto": "Absence",  "ingresar": False, "sinonimos": "norovirus gii"},
        ]
    },
    "Camerican": {
        "tipo": "camerican",
        "descripcion": "Camerican — tabla por lote con Lot: en encabezado",
        "parametros": [
            {"nombre": "Total Plate Count (T.V.C.)", "clave": "TPC",        "defecto": "",         "ingresar": True,  "sinonimos": "total plate count,total plate,ram,t.v.c."},
            {"nombre": "Total Coliforms",            "clave": "Coliforms",  "defecto": "<10",      "ingresar": False, "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",                    "clave": "Ecoli",      "defecto": "<10",      "ingresar": False, "sinonimos": "e. coli,e.coli"},
            {"nombre": "Yeast and mold",             "clave": "YeastMold",  "defecto": "",         "ingresar": True,  "sinonimos": "yeast and mold,yeast & mold"},
            {"nombre": "Staphylococcus aureus",      "clave": "Staph",      "defecto": "<10",      "ingresar": False, "sinonimos": "staphylococcus,coagulase"},
            {"nombre": "Salmonella",                 "clave": "Salmonella", "defecto": "Negative", "ingresar": False, "sinonimos": "salmonella"},
            {"nombre": "Listeria Monocytogenes",     "clave": "Listeria",   "defecto": "Negative", "ingresar": False, "sinonimos": "listeria"},
        ]
    },
    "VLM Great Value": {
        "tipo": "n_series",
        "descripcion": "VLM Great Value — n1 a n5 por parámetro por lote",
        "parametros": [
            {"nombre": "Total Plate Count", "clave": "TPC",      "defecto": "",    "ingresar": True,  "n_series": True,  "sinonimos": "total plate count,total plate,ram"},
            {"nombre": "Total Coliforms",   "clave": "Coliforms","defecto": "<10", "ingresar": False, "n_series": True,  "sinonimos": "total coliforms,coliforms"},
            {"nombre": "E. coli",           "clave": "Ecoli",    "defecto": "<10", "ingresar": False, "n_series": True,  "sinonimos": "e. coli,e.coli"},
            {"nombre": "Moulds",            "clave": "Mold",     "defecto": "",    "ingresar": True,  "n_series": True,  "sinonimos": "moulds,mold"},
            {"nombre": "Yeasts",            "clave": "Yeast",    "defecto": "",    "ingresar": True,  "n_series": True,  "sinonimos": "yeasts,yeast"},
            {"nombre": "Listeria Monocytogenes", "clave": "Listeria",  "defecto": "None detected", "ingresar": False, "n_series": False, "sinonimos": "listeria"},
            {"nombre": "Salmonella",             "clave": "Salmonella","defecto": "None detected", "ingresar": False, "n_series": False, "sinonimos": "salmonella"},
        ]
    },
}

# Formatos de calidad (tabla DEFECTS LIMIT). El editor de la app guarda los cambios
# en config.json; estos valores solo se usan para formatos que no existan allí.
DEFAULT_QUALITY_FORMATS = {
    "Mixes / Berries": {
        "descripcion": "Mix de frutas y berries en general",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": ""},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Mora": {
        "descripcion": "Mora (Blackberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": ""},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Arándano": {
        "descripcion": "Arándano (Blueberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Russet", "limit": "", "defecto": ""},
            {"nombre": "Dehydration", "limit": "", "defecto": ""},
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / crushed", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Cereza": {
        "descripcion": "Cereza (Cherry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Pits", "limit": "", "defecto": "0.00"},
            {"nombre": "Stem / Stalks", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": ""},
            {"nombre": "Insect damage", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": "0.00"},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.50"},
        ]
    },
    "Frutilla": {
        "descripcion": "Frutilla (Strawberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem / Stalks", "limit": "", "defecto": ""},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": ""},
            {"nombre": "Insect damage", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.50"},
        ]
    },
    "Frambuesa / Crumble": {
        "descripcion": "Frambuesa y crumble (3 columnas: Limit + Results)",
        "columnas": 3,
        "parametros": [
            {"nombre": "Stem", "limit": "1 unit", "defecto": ""},
            {"nombre": "Foreign Vegetable Matter", "limit": "4 units", "defecto": ""},
            {"nombre": "Foreign Matter", "limit": "None", "defecto": "None"},
            {"nombre": "Insect Count", "limit": "2 per box", "defecto": ""},
            {"nombre": "Larvae Count", "limit": "8 per kg", "defecto": ""},
            {"nombre": "Whole and broken fruit", "limit": "<10%", "defecto": ""},
        ]
    },
    "Livemore Mix": {
        "descripcion": "Mixes de Livemore",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem / Stalks", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material ", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "Frambuesa": {
        "descripcion": "Frambuesa (2 columnas)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Arilos": {
        "descripcion": "Arilos (granada)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Mold, Sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal matter from fruits", "limit": "", "defecto": "0.00"},
        ]
    },
    "Palta": {
        "descripcion": "Palta (Avocado)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Pits", "limit": "", "defecto": ""},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured and crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken and small pieces", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal from fruit", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect Count", "limit": "", "defecto": "0.00"},
        ]
    },
    "Banana": {
        "descripcion": "Banana",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Dragon Fruit": {
        "descripcion": "Pitahaya / Dragon Fruit",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Small Pieces", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Mango": {
        "descripcion": "Mango",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Durazno": {
        "descripcion": "Durazno (Peach)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "Piña": {
        "descripcion": "Piña (Pineapple)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": ""},
            {"nombre": "Mechanical, insect, mold, sun damage", "limit": "", "defecto": ""},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Small pieces / Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": ""},
            {"nombre": "Foreign Matter", "limit": "", "defecto": ""},
        ]
    },
    "Uva Inabata": {
        "descripcion": "",
        "columnas": 2,
        "parametros": [
            {"nombre": "Caliber <15", "limit": "", "defecto": "0.00"},
            {"nombre": "Color Variation / Inmaturity", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Mold Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Russet", "limit": "", "defecto": ""},
            {"nombre": "Skin", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect Damage", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal from fruits", "limit": "", "defecto": "0.00"},
            {"nombre": "Broken", "limit": "", "defecto": ""},
            {"nombre": "Dehydration", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
        ]
    },
    "VLM Arándano": {
        "descripcion": "Arándano (Blueberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Mechanical, insect, mold, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Dehydration", "limit": "", "defecto": ""},
            {"nombre": "Russet", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "VLM Cereza": {
        "descripcion": "Cereza (Cherry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Pits", "limit": "", "defecto": ""},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "VLM Frambuesa": {
        "descripcion": "Frambuesa",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Uncolored", "limit": "", "defecto": ""},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Broken and Crumble", "limit": "", "defecto": ""},
            {"nombre": "Damage caused by mold, sun, or insect", "limit": "", "defecto": "0.00"},
        ]
    },
    "VLM Frutilla": {
        "descripcion": "Frutilla (Strawberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem / Stalks", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "VLM Mix": {
        "descripcion": "Mix Great Value",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem /Stalks", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material ", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "VLM Mora": {
        "descripcion": "Mora (Blackberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Mechanical, insect, mold, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Arándano": {
        "descripcion": "Arándano (Blueberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Russet", "limit": "", "defecto": ""},
            {"nombre": "Dehydration", "limit": "", "defecto": ""},
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / crushed", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Arilos": {
        "descripcion": "Arilos (granada)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Mold, Sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal matter from fruits", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Banana": {
        "descripcion": "Banana",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Cereza": {
        "descripcion": "Cereza (Cherry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / crushed", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Dragon Fruit": {
        "descripcion": "Pitahaya / Dragon Fruit",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Small Pieces", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Durazno": {
        "descripcion": "Durazno (Peach)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Frambuesa": {
        "descripcion": "Frambuesa (2 columnas)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Splits / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Frutilla": {
        "descripcion": "Frutilla (Strawberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem / Stalks", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Mango": {
        "descripcion": "Mango",
        "columnas": 2,
        "parametros": [
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect, mold, sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Blocked", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Mix": {
        "descripcion": "Mix de frutas y berries en general",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Mould, sun damage, Blemish", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken And Crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Palta": {
        "descripcion": "Palta (Avocado)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": "0.00"},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Pits", "limit": "", "defecto": ""},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured and crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken and small pieces", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal from fruit", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect Count", "limit": "", "defecto": "0.00"},
        ]
    },
    "WP Piña": {
        "descripcion": "Piña (Pineapple)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Mechanical, insect, mold, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Color variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Small pieces / Splits", "limit": "", "defecto": ""},
            {"nombre": "Vegetable Matter", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Matter", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Arándano": {
        "descripcion": "Arándano (Blueberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Out of Size <12 mm", "limit": "", "defecto": "0.00"},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken Fruit", "limit": "", "defecto": ""},
            {"nombre": "Dehydrate Fruit", "limit": "", "defecto": ""},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Cereza": {
        "descripcion": "Cereza (Cherry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Pits", "limit": "", "defecto": ""},
            {"nombre": "Mould, sun damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Insect damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken / Crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Frambuesa": {
        "descripcion": "Frambuesa (2 columnas)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Uncolored Fruit", "limit": "", "defecto": ""},
            {"nombre": "Decay", "limit": "", "defecto": "0.00"},
            {"nombre": "Broken and Crumble", "limit": "", "defecto": ""},
            {"nombre": "Damage caused by mold, sun, or insect", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Frutilla": {
        "descripcion": "Frutilla (Strawberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetable Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Damage caused by mold, mechanical action,\nor insect", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Mix": {
        "descripcion": "Mix de frutas y berries en general",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Mold, Sun Damage", "limit": "", "defecto": "0.00"},
            {"nombre": "Damage caused by \nmechanical action, or insect", "limit": "", "defecto": "0.00"},
            {"nombre": "Flat fruits", "limit": "", "defecto": ""},
            {"nombre": "Overmature / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Broken and crumble", "limit": "", "defecto": ""},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
        ]
    },
    "WW Mora": {
        "descripcion": "Mora (Blackberry)",
        "columnas": 2,
        "parametros": [
            {"nombre": "Color Variation", "limit": "", "defecto": ""},
            {"nombre": "Overmatured / Crushed", "limit": "", "defecto": ""},
            {"nombre": "Stem", "limit": "", "defecto": "0.00"},
            {"nombre": "Vegetal Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Foreign Material", "limit": "", "defecto": "0.00"},
            {"nombre": "Inmaturity", "limit": "", "defecto": ""},
        ]
    },
}

DEFAULT_CLIENT_MAP = [
    {"keyword": "camerican",   "formato": "Camerican"},
    {"keyword": "livemore",    "formato": "Livemore"},
    {"keyword": "trader joe",  "formato": "Trader Joe's"},
    {"keyword": "inabata",     "formato": "Inabata / Korea"},
    {"keyword": "korea",       "formato": "Inabata / Korea"},
    {"keyword": "woodland",    "formato": "Woodland Partners"},
    {"keyword": "woolworths",  "formato": "Woolworths / Macro"},
    {"keyword": "macro",       "formato": "Woolworths / Macro"},
    {"keyword": "vlm",         "formato": "VLM Kit Estandar"},
    {"keyword": "sysco",       "formato": "Sysco"},
    {"keyword": "great value", "formato": "VLM Great Value"},
]
DEFAULT_BRAND_MAP = [
    {"keyword": "food lion",        "formato": "Woodland Partners"},
    {"keyword": "bowl & basket",    "formato": "Woodland Partners"},
    {"keyword": "bowl and basket",  "formato": "Woodland Partners"},
    {"keyword": "nature's promise", "formato": "Woodland Partners"},
    {"keyword": "natures promise",  "formato": "Woodland Partners"},
    {"keyword": "wholesome pantry", "formato": "Woodland Partners"},
    {"keyword": "shoprite",         "formato": "Woodland Partners"},
    {"keyword": "hannaford",        "formato": "Woodland Partners"},
]
