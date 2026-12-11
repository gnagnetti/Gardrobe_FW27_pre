import {expandScientificNotation} from "./defaultItemPhotos";

export type MacroAnalisiCategory =
  | "TOP"
  | "BOTTOM"
  | "ABITI/TUTE"
  | "OUTERWEAR"
  | "ACCESSORI"
  | "CALZATURE";

export interface MacroCatalogEntry {
  joorStyleId: string;
  styleNumber: string;
  styleName: string;
  colorDigits: string;
  silhouette: string;
  category2: string;
  macroAnalisi: MacroAnalisiCategory;
  sottogruppo: string;
}

export const MACRO_ANALISI_ORDER: MacroAnalisiCategory[] = [
  "TOP",
  "BOTTOM",
  "ABITI/TUTE",
  "OUTERWEAR",
  "ACCESSORI",
  "CALZATURE",
];

// Official merchandising reference ratio from Luisa Spagnoli collection (130 TOP / 83 BOTTOM = 1.5663 -> 1.57)
export const RECOMMENDED_TOP_BOTTOM_SKU_RATIO = 130 / 83;
export const RECOMMENDED_TOP_BOTTOM_RATIO_TARGET = 1.57;

export const CATALOG_BENCHMARK_COUNTS: Record<MacroAnalisiCategory, number> & {
  total: number;
  ratioTopBottom: number;
} = {
  TOP: 130,
  BOTTOM: 83,
  "ABITI/TUTE": 23,
  OUTERWEAR: 16,
  ACCESSORI: 77,
  CALZATURE: 11,
  total: 340,
  ratioTopBottom: 1.57,
};

const RAW_CATALOG_TUPLES: ReadonlyArray<
  readonly [
    string,
    string,
    string,
    string,
    string,
    string,
    MacroAnalisiCategory,
    string,
  ]
> = [
  [
    "22606805",
    "544921",
    "Fenice C",
    "242100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606868",
    "100938",
    "Manos G",
    "243500000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606867",
    "100937",
    "Mano I",
    "20200000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22610670",
    "545033",
    "Idilliaco B",
    "98600020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610671",
    "545033",
    "Idilliaco B",
    "270700000000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610672",
    "545033",
    "Idilliaco B",
    "10100020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610675",
    "545030",
    "Indaco A",
    "99700020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610676",
    "545029",
    "Intatto A",
    "94200020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610677",
    "545029",
    "Intatto A",
    "10100020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610678",
    "545034",
    "Iroise A",
    "21200020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610679",
    "545034",
    "Iroise A",
    "10100020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610680",
    "545031",
    "Istorie A",
    "94900020000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610791",
    "545027",
    "Udita A",
    "10101010002",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610793",
    "545023",
    "Uragano B",
    "98600000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610794",
    "545023",
    "Uragano B",
    "270700000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610795",
    "545024",
    "Uramaky A",
    "99000000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610796",
    "545024",
    "Uramaky A",
    "10100000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610797",
    "545022",
    "Uranio B",
    "10100000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610798",
    "545022",
    "Uranio B",
    "223300000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22616579",
    "545017",
    "Dintorni B",
    "222600000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616580",
    "545017",
    "Dintorni B",
    "10100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616581",
    "545017",
    "Dintorni B",
    "112200000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616582",
    "545016",
    "Dominanza A",
    "94200020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616583",
    "545015",
    "Donori A",
    "94200020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616584",
    "545015",
    "Donori A",
    "10100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616586",
    "545014",
    "Narsete A",
    "200000000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22616587",
    "545013",
    "Neirone B",
    "200010000",
    "Bracelet",
    "Bracelets",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22616590",
    "545011",
    "Ragazzi A",
    "389300000000",
    "Accessory",
    "General Accessories",
    "ACCESSORI",
    "Altri accessori"
  ],
  [
    "22616591",
    "545011",
    "Ragazzi A",
    "379100000000",
    "Accessory",
    "General Accessories",
    "ACCESSORI",
    "Altri accessori"
  ],
  [
    "22616592",
    "545011",
    "Ragazzi A",
    "379600000000",
    "Accessory",
    "General Accessories",
    "ACCESSORI",
    "Altri accessori"
  ],
  [
    "22618271",
    "100976",
    "Macaria A",
    "243500000000",
    "Polo Shirt",
    "Polos",
    "TOP",
    "Polo"
  ],
  [
    "22618272",
    "544995",
    "Overt A",
    "97800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606780",
    "100934",
    "Caicco",
    "118111000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606781",
    "100934",
    "Caicco",
    "243704000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606782",
    "100941",
    "Calistro",
    "111011000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606783",
    "100941",
    "Calistro",
    "38003100000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606784",
    "100972",
    "Campora",
    "374300000000",
    "Waistcoat",
    "Vests",
    "TOP",
    "Gilet"
  ],
  [
    "22606785",
    "100972",
    "Campora",
    "372800000000",
    "Waistcoat",
    "Vests",
    "TOP",
    "Gilet"
  ],
  [
    "22606786",
    "100929",
    "Candy",
    "10102010000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606787",
    "100939",
    "Cantus",
    "112400000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606788",
    "100939",
    "Cantus",
    "20200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606789",
    "100963",
    "Catone",
    "10100000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606790",
    "100957",
    "Cioco",
    "373100000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606791",
    "100977",
    "Cips A",
    "194800000000",
    "Polo Shirt",
    "Polos",
    "TOP",
    "Polo"
  ],
  [
    "22606792",
    "100977",
    "Cips A",
    "241900000000",
    "Polo Shirt",
    "Polos",
    "TOP",
    "Polo"
  ],
  [
    "22606793",
    "100970",
    "Cleo",
    "120300000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606794",
    "100970",
    "Cleo",
    "92700000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606795",
    "100890",
    "Completo",
    "237000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606796",
    "100890",
    "Completo",
    "10100000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606797",
    "100890",
    "Completo",
    "20200000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606798",
    "100899",
    "Conifere",
    "125402000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606799",
    "100899",
    "Conifere",
    "81202020000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606800",
    "100899",
    "Conifere",
    "95202020000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606801",
    "100923",
    "Criseide",
    "10100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606802",
    "100932",
    "Cuban",
    "175000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606803",
    "100932",
    "Cuban",
    "53200000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606804",
    "544921",
    "Fenice C",
    "97100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606806",
    "544712",
    "Ferretto",
    "81300000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606807",
    "544775",
    "Fiesta",
    "359000000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606808",
    "544775",
    "Fiesta",
    "361700000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606809",
    "544755",
    "Filante",
    "271900000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606810",
    "544868",
    "Filenia",
    "25500000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606811",
    "544868",
    "Filenia",
    "10100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606812",
    "544763",
    "Fiorile",
    "11300000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606813",
    "544852",
    "Flipper",
    "360500000000",
    "Pant Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne-pantalone"
  ],
  [
    "22606814",
    "544873",
    "Flor",
    "362900000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606815",
    "544873",
    "Flor",
    "371700000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606816",
    "544913",
    "Fluttuosa",
    "10100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606817",
    "544913",
    "Fluttuosa",
    "98600000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606818",
    "544826",
    "Francy",
    "480800000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606819",
    "544826",
    "Francy",
    "480000000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606820",
    "544792",
    "Gabras",
    "124810000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606821",
    "544788",
    "Galanda",
    "129100000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606822",
    "544788",
    "Galanda",
    "93000000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606823",
    "544759",
    "Genuino",
    "128113000000",
    "Jumpsuit",
    "Jumpsuits",
    "ABITI/TUTE",
    "Tute"
  ],
  [
    "22606824",
    "544759",
    "Genuino",
    "29102910000",
    "Jumpsuit",
    "Jumpsuits",
    "ABITI/TUTE",
    "Tute"
  ],
  [
    "22606825",
    "544835",
    "Gerano",
    "10100000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606826",
    "544927",
    "Gilan",
    "128100000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606827",
    "544751",
    "Gilda",
    "33600000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606828",
    "544697",
    "Gill",
    "128113000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606829",
    "544754",
    "Gimma",
    "479600000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606830",
    "544793",
    "Grasias",
    "127500000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606831",
    "544727",
    "Grazie",
    "81300000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606832",
    "544787",
    "Grias",
    "479700000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606833",
    "544787",
    "Grias",
    "480500000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606834",
    "544918",
    "Lainate",
    "373500000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606835",
    "544918",
    "Lainate",
    "375600000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606836",
    "544897",
    "Latteria B",
    "111000000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606837",
    "544897",
    "Latteria B",
    "60900000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606838",
    "544897",
    "Latteria B",
    "99400000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606839",
    "544897",
    "Latteria B",
    "10100000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606840",
    "544897",
    "Latteria B",
    "20200000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606842",
    "544851",
    "Lava",
    "20100000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606843",
    "544851",
    "Lava",
    "68600000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606844",
    "544851",
    "Lava",
    "98100000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606845",
    "544851",
    "Lava",
    "39000000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606846",
    "544820",
    "Lazzo",
    "20100000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606847",
    "544875",
    "Legale C",
    "111000000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606849",
    "544875",
    "Legale C",
    "20200000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606850",
    "544827",
    "Liparis",
    "480800000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606851",
    "544827",
    "Liparis",
    "480000000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606852",
    "544919",
    "Lora",
    "479600000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606853",
    "544782",
    "Luminosita",
    "359000000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606854",
    "544782",
    "Luminosita",
    "361700000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606855",
    "544779",
    "Lussuosa",
    "271900000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22606856",
    "544837",
    "Macadia",
    "111700000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606857",
    "544837",
    "Macadia",
    "10100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606858",
    "100958",
    "Maenza",
    "95109700000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606859",
    "100875",
    "Maggese",
    "151515000000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22606860",
    "100875",
    "Maggese",
    "111712000000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22606861",
    "100875",
    "Maggese",
    "31903340000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22606862",
    "100874",
    "Magneto",
    "111800000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606863",
    "100874",
    "Magneto",
    "120500000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606864",
    "100874",
    "Magneto",
    "20200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606865",
    "100933",
    "Mainas",
    "10102020000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606866",
    "100953",
    "Manilla",
    "370400000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606869",
    "100938",
    "Manos G",
    "97000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606870",
    "100938",
    "Manos G",
    "225000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606871",
    "100938",
    "Manos G",
    "178200000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606872",
    "544695",
    "Mantiglia",
    "10100000000",
    "Pant Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne-pantalone"
  ],
  [
    "22606873",
    "544920",
    "Marsciano",
    "111800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606874",
    "544920",
    "Marsciano",
    "120500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606875",
    "544920",
    "Marsciano",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606876",
    "100873",
    "Matida",
    "244200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606877",
    "100873",
    "Matida",
    "231000000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606878",
    "100930",
    "Medelin",
    "244200000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606879",
    "100930",
    "Medelin",
    "20200000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606880",
    "100868",
    "Mediterraneo",
    "127012000000",
    "Cardigan",
    "Cardigans",
    "TOP",
    "Maglieria"
  ],
  [
    "22606881",
    "100868",
    "Mediterraneo",
    "231014000000",
    "Cardigan",
    "Cardigans",
    "TOP",
    "Maglieria"
  ],
  [
    "22606882",
    "100903",
    "Mesy",
    "20200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606883",
    "100903",
    "Mesy",
    "31900000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606884",
    "100962",
    "Micara",
    "95809470000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606885",
    "100962",
    "Micara",
    "20202020000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606886",
    "100962",
    "Micara",
    "51405130000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606887",
    "544830",
    "Minuccio C",
    "231000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606888",
    "544830",
    "Minuccio C",
    "85500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606889",
    "544830",
    "Minuccio C",
    "111700000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606890",
    "544830",
    "Minuccio C",
    "97000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606891",
    "544830",
    "Minuccio C",
    "20200000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22606892",
    "100966",
    "Miram",
    "151500000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606893",
    "100966",
    "Miram",
    "111800000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606894",
    "100966",
    "Miram",
    "120500000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606895",
    "100877",
    "Misano",
    "127002000000",
    "Polo Shirt",
    "Polos",
    "TOP",
    "Polo"
  ],
  [
    "22606896",
    "100877",
    "Misano",
    "85502010000",
    "Polo Shirt",
    "Polos",
    "TOP",
    "Polo"
  ],
  [
    "22606897",
    "100883",
    "Modano",
    "151515000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606898",
    "100883",
    "Modano",
    "111712000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606899",
    "100883",
    "Modano",
    "31903340000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606900",
    "100936",
    "Mossa H",
    "231000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606902",
    "100936",
    "Mossa H",
    "220800000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22606903",
    "100896",
    "Murale",
    "127013000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606904",
    "100896",
    "Murale",
    "60806100000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606905",
    "100896",
    "Murale",
    "220824000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606906",
    "100947",
    "Murlo",
    "111800000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606907",
    "100947",
    "Murlo",
    "85500000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606908",
    "100947",
    "Murlo",
    "178200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606909",
    "100948",
    "Murolo",
    "111800000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606910",
    "100948",
    "Murolo",
    "85500000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606911",
    "100948",
    "Murolo",
    "178200000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606912",
    "100916",
    "Zaganella",
    "10123170000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606913",
    "100916",
    "Zaganella",
    "10108520000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22606914",
    "100975",
    "Zagora",
    "10123170000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606915",
    "100975",
    "Zagora",
    "10108520000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22606916",
    "100913",
    "Zefira",
    "231700000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22606917",
    "100927",
    "Zuma",
    "82335900000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22606918",
    "100927",
    "Zuma",
    "111711000000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22610652",
    "544964",
    "Danaio",
    "10100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610653",
    "544966",
    "Dancing A",
    "226700000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610654",
    "544966",
    "Dancing A",
    "153000000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610655",
    "544962",
    "Diga",
    "91100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610656",
    "544979",
    "Disamara",
    "100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610657",
    "544958",
    "Disguido",
    "200000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610658",
    "544965",
    "Dolci",
    "10100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610659",
    "544863",
    "Druten",
    "98200020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22610660",
    "544990",
    "Fare",
    "358100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22610661",
    "544938",
    "Fedro",
    "479600000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22610662",
    "544825",
    "Ferrar",
    "270200000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22610663",
    "544825",
    "Ferrar",
    "10100000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22610664",
    "544902",
    "Finaly",
    "175300000000",
    "Skirt",
    "Skirts",
    "BOTTOM",
    "Gonne"
  ],
  [
    "22610665",
    "544708",
    "Genere",
    "372400000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22610666",
    "544879",
    "Giral",
    "10100000000",
    "Dress",
    "Dresses",
    "ABITI/TUTE",
    "Abiti"
  ],
  [
    "22610667",
    "545036",
    "Ialofane A",
    "122700000000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610668",
    "545036",
    "Ialofane A",
    "99300020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610669",
    "545036",
    "Ialofane A",
    "10100020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610673",
    "545035",
    "Iglesias D",
    "10100020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610674",
    "545035",
    "Iglesias D",
    "100020000",
    "Bag",
    "Evening Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610681",
    "544871",
    "Leones",
    "20200000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610682",
    "544778",
    "Lesli",
    "372400000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610683",
    "544767",
    "Lida",
    "141200000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610684",
    "544767",
    "Lida",
    "124500000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610685",
    "544824",
    "Lisy",
    "10101010000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610686",
    "544824",
    "Lisy",
    "24202420000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610687",
    "544821",
    "Livella",
    "11300000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610688",
    "544874",
    "Lizana",
    "20200000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610689",
    "545000",
    "Locride",
    "480500000000",
    "Blouse Shirt",
    "Shirts",
    "TOP",
    "Camicie"
  ],
  [
    "22610690",
    "544939",
    "Longa",
    "25500000000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22610691",
    "544939",
    "Longa",
    "10100000000",
    "Top",
    "Tops",
    "TOP",
    "T-shirt / Top"
  ],
  [
    "22610692",
    "544914",
    "Ls1928rc",
    "227400000000",
    "Bag",
    "Bags",
    "ACCESSORI",
    "Borse"
  ],
  [
    "22610693",
    "544973",
    "Nantong",
    "100020000",
    "Earring",
    "Earrings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610694",
    "544977",
    "Nebbione",
    "100820002",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610695",
    "544974",
    "Nefelo",
    "100820002",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610696",
    "544972",
    "Negoziati",
    "100020000",
    "Earring",
    "Earrings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610698",
    "544981",
    "Nemalite",
    "10100010002",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610699",
    "544955",
    "Nemeas",
    "200000000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610700",
    "544982",
    "Neritina",
    "100020000",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610701",
    "544886",
    "Nesle",
    "200000000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610702",
    "544947",
    "Nete",
    "200010000",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610703",
    "544929",
    "Nicander",
    "200000000",
    "Ring",
    "Rings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610705",
    "544970",
    "Nikodemus",
    "100020000",
    "Earring",
    "Earrings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610707",
    "544893",
    "Nilopolis",
    "200000000",
    "Bracelet",
    "Bracelets",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610708",
    "544969",
    "Nimista",
    "100020000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610710",
    "544971",
    "Niteroi",
    "100020000",
    "Bracelet",
    "Bracelets",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610712",
    "544949",
    "Nittibio",
    "200010000",
    "Earring",
    "Earrings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610713",
    "544956",
    "Nomentana",
    "200000000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610714",
    "544976",
    "Nominabile",
    "100020000",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610715",
    "544948",
    "Nominor",
    "200010000",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610716",
    "544952",
    "Nonano",
    "200000000",
    "Bracelet",
    "Bracelets",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610717",
    "544890",
    "Novellara",
    "200000000",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610718",
    "544950",
    "Nuragus",
    "200000000",
    "Earring",
    "Earrings",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610719",
    "544978",
    "Nuzialita",
    "101010002",
    "Necklace",
    "Necklaces",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22610720",
    "544783",
    "Obaldia",
    "129300000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610721",
    "544790",
    "Obelia",
    "120500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610722",
    "544743",
    "Oberland",
    "129200000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610723",
    "544743",
    "Oberland",
    "25500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610724",
    "544960",
    "Occulto D",
    "127700000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610725",
    "544784",
    "Oceanias",
    "119000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610726",
    "544784",
    "Oceanias",
    "121800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610727",
    "544828",
    "Ocristal",
    "336700000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610728",
    "544702",
    "Odasi",
    "81300000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610729",
    "544812",
    "Oidio",
    "128100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610730",
    "544812",
    "Oidio",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610731",
    "544941",
    "Oletta",
    "360500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610732",
    "544771",
    "Olivaio",
    "221800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610733",
    "544771",
    "Olivaio",
    "95100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610734",
    "545009",
    "Olivais",
    "120200000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610735",
    "544991",
    "Olliero",
    "232100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610736",
    "544991",
    "Olliero",
    "68200000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610737",
    "544933",
    "Olympo",
    "118000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610738",
    "544709",
    "Omasi",
    "81300000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610739",
    "544932",
    "Omnia",
    "271900000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610740",
    "544900",
    "Ones",
    "173500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610741",
    "544811",
    "Oper",
    "362900000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610742",
    "544811",
    "Oper",
    "371700000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610743",
    "544922",
    "Opinare",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610747",
    "544791",
    "Orologeria",
    "142000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610748",
    "544898",
    "Oside",
    "108400000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610749",
    "545008",
    "Osidio",
    "123600000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610750",
    "544853",
    "Oso",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610751",
    "544768",
    "Ospitale",
    "128600000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610752",
    "544931",
    "Osteria",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610753",
    "544911",
    "Ostiolo A",
    "98600000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610754",
    "544901",
    "Ovvero",
    "122800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610755",
    "544878",
    "Oxalis",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610756",
    "544795",
    "Oxar",
    "365500000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22610757",
    "544989",
    "Ramanzina",
    "360200000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610758",
    "544989",
    "Ramanzina",
    "360300000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610759",
    "544989",
    "Ramanzina",
    "360400000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610760",
    "544985",
    "Raro",
    "476400000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610761",
    "544985",
    "Raro",
    "478900000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610762",
    "544985",
    "Raro",
    "481900000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610763",
    "544985",
    "Raro",
    "477000000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610764",
    "544984",
    "Renaiola",
    "480800000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610765",
    "544984",
    "Renaiola",
    "480000000000",
    "Foulard",
    "Scarves",
    "ACCESSORI",
    "Foulard"
  ],
  [
    "22610766",
    "544987",
    "Rivolo A",
    "366500000000",
    "Mantle",
    "Capes",
    "ACCESSORI",
    "Mantelle"
  ],
  [
    "22610767",
    "544808",
    "Saette",
    "92300000000",
    "Trench",
    "Trench Coats",
    "OUTERWEAR",
    "Trench"
  ],
  [
    "22610768",
    "544713",
    "Saggista",
    "360500000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610769",
    "544701",
    "Salita",
    "125312000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610770",
    "544707",
    "Salpare",
    "362900000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610771",
    "544707",
    "Salpare",
    "371700000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610772",
    "544940",
    "Salve B",
    "127700000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610773",
    "544749",
    "Sambar",
    "10100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610774",
    "544749",
    "Sambar",
    "242100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610775",
    "544735",
    "Samona",
    "271900000000",
    "Trench",
    "Trench Coats",
    "OUTERWEAR",
    "Trench"
  ],
  [
    "22610776",
    "544683",
    "Sanremo",
    "129722000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610777",
    "544832",
    "Sanset",
    "97100000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610778",
    "544832",
    "Sanset",
    "10100000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610779",
    "544884",
    "Saros",
    "222100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610780",
    "544959",
    "Scandicci",
    "98600000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610781",
    "544714",
    "Scandire",
    "270200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610782",
    "544714",
    "Scandire",
    "10100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610783",
    "544710",
    "Scatola",
    "81300000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610784",
    "544711",
    "Scianto",
    "81300000000",
    "Waistcoat",
    "Vests",
    "TOP",
    "Gilet"
  ],
  [
    "22610785",
    "544703",
    "Scisso",
    "336700000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610786",
    "544728",
    "Straus",
    "243000000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610787",
    "544728",
    "Straus",
    "273300000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610788",
    "544855",
    "Uberta",
    "98700000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610789",
    "544855",
    "Uberta",
    "10100000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610790",
    "544855",
    "Uberta",
    "273600000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610792",
    "545021",
    "Ullano C",
    "4900000000",
    "Shoes",
    "General Shoes",
    "CALZATURE",
    "Calzature"
  ],
  [
    "22610799",
    "545010",
    "Xginevra A",
    "10100020000",
    "Sunglasses",
    "Sunglasses",
    "ACCESSORI",
    "Occhiali"
  ],
  [
    "22610800",
    "545010",
    "Xginevra A",
    "6400020000",
    "Sunglasses",
    "Sunglasses",
    "ACCESSORI",
    "Occhiali"
  ],
  [
    "22610983",
    "544867",
    "Secret",
    "110100000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610984",
    "544867",
    "Secret",
    "123300000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22610985",
    "544758",
    "Sefora",
    "20202020000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610986",
    "544842",
    "Sensibile",
    "114009000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610987",
    "544684",
    "Serenata",
    "129200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610988",
    "544684",
    "Serenata",
    "25500000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610989",
    "544823",
    "Sesana",
    "122800000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610990",
    "544734",
    "Silvy",
    "272627000000",
    "Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti"
  ],
  [
    "22610991",
    "544734",
    "Silvy",
    "82108210000",
    "Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti"
  ],
  [
    "22610992",
    "544734",
    "Silvy",
    "223222000000",
    "Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti"
  ],
  [
    "22610993",
    "544725",
    "Simons",
    "94209420000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610994",
    "544764",
    "Sindora",
    "119000000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610995",
    "544764",
    "Sindora",
    "121800000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610996",
    "544757",
    "Sirente",
    "365500000000",
    "Waistcoat",
    "Vests",
    "TOP",
    "Gilet"
  ],
  [
    "22610997",
    "544686",
    "Sogno",
    "173500000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610998",
    "544833",
    "Sorrentina",
    "179400000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22610999",
    "544685",
    "Spada",
    "10100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611000",
    "544844",
    "Specifica",
    "89700000000",
    "Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti"
  ],
  [
    "22611001",
    "544844",
    "Specifica",
    "94400000000",
    "Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti"
  ],
  [
    "22611002",
    "544773",
    "Spiritoso",
    "118000000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611003",
    "544682",
    "Sprint",
    "128100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611004",
    "544682",
    "Sprint",
    "10100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611005",
    "544746",
    "Stanghetta",
    "358100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611006",
    "544745",
    "Stasera",
    "232100000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611007",
    "544745",
    "Stasera",
    "68200000000",
    "Jacket",
    "Jackets",
    "TOP",
    "Giacche"
  ],
  [
    "22611008",
    "544836",
    "Stefan",
    "20200000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22611009",
    "544836",
    "Stefan",
    "167200000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22611010",
    "544836",
    "Stefan",
    "192800000000",
    "Pea Coat",
    "Overcoats/Coats",
    "OUTERWEAR",
    "Cappotti corti"
  ],
  [
    "22616574",
    "545019",
    "Danielina B",
    "92000020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616575",
    "545019",
    "Danielina B",
    "10100020000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616576",
    "545018",
    "Dantesco C",
    "270600000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616577",
    "545020",
    "Dedicata A",
    "10100020001",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616578",
    "544967",
    "Deliaco",
    "200000000",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22616585",
    "100936",
    "Mossa H",
    "244200000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22616588",
    "545012",
    "Nipplo A",
    "10100010002",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22616589",
    "545012",
    "Nipplo A",
    "38300010002",
    "Brooch",
    "Other Jewelry",
    "ACCESSORI",
    "Gioielli"
  ],
  [
    "22616593",
    "545037",
    "Xlady A",
    "373900000000",
    "Sunglasses",
    "Sunglasses",
    "ACCESSORI",
    "Occhiali"
  ],
  [
    "22606779",
    "544912",
    "Archimede B",
    "96400000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22622214",
    "545038",
    "Orani",
    "120600000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22622216",
    "545038",
    "Orani",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22626933",
    "544980",
    "Decollete",
    "100680002",
    "Belt",
    "Belts",
    "ACCESSORI",
    "Cinture"
  ],
  [
    "22632027",
    "100936",
    "Mossa H",
    "97000000000",
    "Pullover",
    "Pullovers",
    "TOP",
    "Maglieria"
  ],
  [
    "22632028",
    "544960",
    "Occulto D",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632029",
    "545038",
    "Orani",
    "96800000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632645",
    "545065",
    "Oneide",
    "271900000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632646",
    "544994",
    "Orago",
    "120600000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632647",
    "544994",
    "Orago",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632648",
    "545066",
    "Osten F",
    "97000000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ],
  [
    "22632649",
    "545066",
    "Osten F",
    "10100000000",
    "Trousers",
    "Pants",
    "BOTTOM",
    "Pantaloni"
  ]
];

export const MACRO_ANALISI_CATALOG: MacroCatalogEntry[] = RAW_CATALOG_TUPLES.map(
  ([
    joorStyleId,
    styleNumber,
    styleName,
    colorDigits,
    silhouette,
    category2,
    macroAnalisi,
    sottogruppo,
  ]) => ({
    joorStyleId,
    styleNumber,
    styleName,
    colorDigits,
    silhouette,
    category2,
    macroAnalisi,
    sottogruppo,
  }),
);

function onlyDigits(raw: string): string {
  return expandScientificNotation(raw.trim()).replace(/\D/g, "").replace(/^0+/, "");
}

function normalizeStyleNameVariants(name: string): string[] {
  const clean = name.trim().toLowerCase().replace(/\s+/g, " ");
  if (!clean) return [];
  const out = new Set<string>([clean]);
  const noVariant = clean.replace(/\s+[a-z0-9]{1,2}$/, "").trim();
  if (noVariant.length >= 3) out.add(noVariant);
  const firstWord = noVariant.split(/[\s\-_/]+/)[0] ?? "";
  if (firstWord.length >= 4) out.add(firstWord);
  return [...out];
}

const BY_SKU = new Map<string, MacroCatalogEntry>();
const BY_STYLE = new Map<string, MacroCatalogEntry>();
const BY_JOOR_ID = new Map<string, MacroCatalogEntry>();
const BY_NAME = new Map<string, MacroCatalogEntry>();

for (const entry of MACRO_ANALISI_CATALOG) {
  if (entry.joorStyleId && !BY_JOOR_ID.has(entry.joorStyleId)) {
    BY_JOOR_ID.set(entry.joorStyleId, entry);
  }
  if (entry.styleNumber && entry.colorDigits) {
    const skuKey = `${entry.styleNumber}|${entry.colorDigits}`;
    if (!BY_SKU.has(skuKey)) BY_SKU.set(skuKey, entry);
  }
  if (entry.styleNumber && !BY_STYLE.has(entry.styleNumber)) {
    BY_STYLE.set(entry.styleNumber, entry);
  }
  for (const variant of normalizeStyleNameVariants(entry.styleName)) {
    if (!BY_NAME.has(variant)) BY_NAME.set(variant, entry);
  }
}

export function normalizeMacroAnalisiValue(raw: string): string {
  const u = raw.trim().toUpperCase().replace(/\s+/g, " ");
  if (!u || u === "—" || u === "-") return "";
  if (u === "TOP" || u === "TOPS" || u === "MAGLIERIA") return "TOP";
  if (
    u === "BOTTOM" ||
    u === "BOTTOMS" ||
    u === "PANTALONI/GONNE" ||
    u === "PANTALONI" ||
    u === "GONNE"
  ) {
    return "BOTTOM";
  }
  if (
    u === "ABITI/TUTE" ||
    u === "ABITI/CERIMONIA" ||
    u === "ABITI" ||
    u === "CERIMONIA" ||
    u === "TUTE" ||
    u === "DRESSES"
  ) {
    return "ABITI/TUTE";
  }
  if (u === "OUTERWEAR" || u === "CAPISPALLA" || u === "COATS") {
    return "OUTERWEAR";
  }
  if (
    u === "ACCESSORI" ||
    u === "ACCESSORI/TAGLIA UNICA" ||
    u === "TAGLIA UNICA" ||
    u === "ACCESSORIES"
  ) {
    return "ACCESSORI";
  }
  if (u === "CALZATURE" || u === "FOOTWEAR" || u === "SHOES") {
    return "CALZATURE";
  }
  return u;
}

function inferFromKeywords(textRaw: string, isAccessory?: boolean): {
  macroAnalisi: MacroAnalisiCategory | "";
  sottogruppo: string;
} {
  const text = textRaw.trim().toLowerCase();
  if (text) {
    if (/\b(calzatur|scarpa|scarpe|shoe|shoes|boot|stivale|sandal|sneaker|pump|mocassin)/.test(text)) {
      return {macroAnalisi: "CALZATURE", sottogruppo: "Calzature"};
    }
    if (/\b(borsa|borse|bag|bags|handbag)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Borse"};
    }
    if (/\b(cintura|cinture|belt|belts)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Cinture"};
    }
    if (/\b(collan|braccial|orecchin|anell|spilla|gioiell|jewel|necklace|bracelet|earring|brooch|ring)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Gioielli"};
    }
    if (/\b(foulard|sciarpa|scarf|scarves|shawl|stola)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Foulard"};
    }
    if (/\b(mantell|cape|poncho)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Mantelle"};
    }
    if (/\b(occhial|sunglass|eyewear)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Occhiali"};
    }
    if (/\b(cappello|hat|guant|glove|portafogl|wallet|accessor)/.test(text)) {
      return {macroAnalisi: "ACCESSORI", sottogruppo: "Altri accessori"};
    }
    if (/\b(gonna[-\s]?pantalone|culotte)/.test(text)) {
      return {macroAnalisi: "BOTTOM", sottogruppo: "Gonne-pantalone"};
    }
    if (/\b(gonna|gonne|skirt|skirts)/.test(text)) {
      return {macroAnalisi: "BOTTOM", sottogruppo: "Gonne"};
    }
    if (/\b(pantalone|pantaloni|trouser|trousers|pant|pants|jeans|denim|shorts|bermuda)/.test(text)) {
      return {macroAnalisi: "BOTTOM", sottogruppo: "Pantaloni"};
    }
    if (/\b(tuta|tute|jumpsuit|jumpsuits|romper)/.test(text)) {
      return {macroAnalisi: "ABITI/TUTE", sottogruppo: "Tute"};
    }
    if (/\b(abito|abiti|dress|dresses|gown|caftan|kaftan)/.test(text)) {
      return {macroAnalisi: "ABITI/TUTE", sottogruppo: "Abiti"};
    }
    if (/\b(trench)/.test(text)) {
      return {macroAnalisi: "OUTERWEAR", sottogruppo: "Trench"};
    }
    if (/\b(capispall|cappott|overcoat|coat|coats|outerwear|parka|piumin|caban|soprabit|peacoat|montone|shearling)/.test(text)) {
      return {macroAnalisi: "OUTERWEAR", sottogruppo: "Cappotti"};
    }
    if (/\b(giacc|blazer|jacket|jackets|tailleur|bolero|spolverin)/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "Giacche"};
    }
    if (/\b(gilet|vest|vests|waistcoat)/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "Gilet"};
    }
    if (/\b(camicia|camicie|blusa|bluse|shirt|shirts|blouse|blouses)/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "Camicie"};
    }
    if (/\b(polo)/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "Polo"};
    }
    if (/\b(?:t[-\s]?shirt|top|tops|tee|canotta|canotte|body)\b/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "T-shirt / Top"};
    }
    if (/\b(magli|knit|pullover|pullovers|cardigan|sweater|sweaters|dolcevit|twin|cashmere|felpa)/.test(text)) {
      return {macroAnalisi: "TOP", sottogruppo: "Maglieria"};
    }
  }
  if (isAccessory) {
    return {macroAnalisi: "ACCESSORI", sottogruppo: "Altri accessori"};
  }
  return {macroAnalisi: "", sottogruppo: ""};
}

export function resolveMacroAnalisi(params: {
  explicitMacro?: string;
  explicitSub?: string;
  joorStyleId?: string;
  styleNumber?: string;
  rawStyleNumber?: string;
  colorDigits?: string;
  altColorCode?: string;
  key?: string;
  styleName?: string;
  specifica?: string;
  category?: string;
  subcategory?: string;
  isAccessory?: boolean;
}): {
  macroAnalisi: string;
  sottogruppo: string;
  catalogMatched: boolean;
} {
  const explicitMacro = normalizeMacroAnalisiValue(params.explicitMacro ?? "");
  const explicitSub = (params.explicitSub ?? "").trim();

  let matched: MacroCatalogEntry | undefined;

  if (params.joorStyleId) {
    matched = BY_JOOR_ID.get(params.joorStyleId.trim());
  }

  const stDigits =
    onlyDigits(params.styleNumber ?? "") ||
    onlyDigits(params.rawStyleNumber ?? "") ||
    onlyDigits((params.key ?? "").split("|")[0] ?? "");

  if (!matched && stDigits) {
    const colorCandidates = [
      onlyDigits(params.colorDigits ?? ""),
      onlyDigits(params.altColorCode ?? ""),
      onlyDigits((params.key ?? "").split("|")[1] ?? ""),
    ].filter(Boolean);

    for (const c of colorCandidates) {
      matched = BY_SKU.get(`${stDigits}|${c}`);
      if (matched) break;
      if (c.length <= 4) {
        matched = BY_SKU.get(`${stDigits}|${c}00000000`);
        if (matched) break;
      }
    }
  }

  if (!matched && stDigits) {
    matched = BY_STYLE.get(stDigits);
  }

  if (!matched && params.styleName) {
    for (const variant of normalizeStyleNameVariants(params.styleName)) {
      matched = BY_NAME.get(variant);
      if (matched) break;
    }
  }

  if (explicitMacro) {
    return {
      macroAnalisi: explicitMacro,
      sottogruppo: explicitSub || matched?.sottogruppo || "",
      catalogMatched: Boolean(matched),
    };
  }

  if (matched) {
    return {
      macroAnalisi: matched.macroAnalisi,
      sottogruppo: explicitSub || matched.sottogruppo,
      catalogMatched: true,
    };
  }

  const structuredText = [params.specifica, params.subcategory, params.category]
    .filter((v) => v && v !== "—")
    .join(" ");
  const kwStructured = inferFromKeywords(structuredText, params.isAccessory);
  const kw = kwStructured.macroAnalisi
    ? kwStructured
    : inferFromKeywords(params.styleName ?? "", params.isAccessory);

  return {
    macroAnalisi: kw.macroAnalisi,
    sottogruppo: explicitSub || kw.sottogruppo,
    catalogMatched: false,
  };
}

const LUISA_COLOR_CODE_EXACT: Readonly<Record<string, string>> = {
  "0001": "Nickel",
  "0002": "Oro",
  "0018": "Oro Satinato",
  "0049": "Oro Bronzato",
  "0064": "Pasta Tartarugata",
  "0101": "Nero",
  "0113": "Oro Vecchio",
  "0201": "Bianco",
  "0202": "Panna",
  "0212": "Champagne",
  "0242": "Panna",
  "0255": "Margarina",
  "0291": "Platino",
  "0310": "Rosa",
  "0319": "Rosa",
  "0334": "Rosa",
  "0336": "Cipria",
  "0380": "Rosa",
  "0390": "Rosa",
  "0513": "Verde",
  "0514": "Verde",
  "0532": "Verde",
  "0608": "Celeste",
  "0609": "Celeste",
  "0610": "Celeste",
  "0682": "Celeste Polvere",
  "0686": "Celeste",
  "0812": "Grigio Melange",
  "0813": "Grigio Melange",
  "0821": "Grigio Melange",
  "0823": "Grigio Melange",
  "0852": "Grigio Melange",
  "0855": "Grigio Melange",
  "0897": "Grigio Melange",
  "0911": "Marrone",
  "0920": "Cioccolato",
  "0923": "Cioccolato",
  "0927": "Marrone",
  "0930": "Bronzo",
  "0942": "Marrone",
  "0944": "Marrone",
  "0947": "Cacao",
  "0949": "Cioccolato",
  "0951": "Gianduia",
  "0952": "Tabacco",
  "0958": "Marrone",
  "0964": "Caffè",
  "0968": "Marrone",
  "0970": "Marrone",
  "0971": "Fondente",
  "0978": "Marrone",
  "0981": "Marrone",
  "0982": "Marrone",
  "0986": "Cioccolato",
  "0987": "Marrone",
  "0990": "Marrone",
  "0993": "Marrone",
  "0994": "Marrone",
  "0997": "Marrone",
  "1084": "Grigio",
  "1101": "Beige",
  "1109": "Beige",
  "1110": "Beige",
  "1117": "Marmotta",
  "1118": "Beige",
  "1122": "Tortora",
  "1124": "Beige",
  "1140": "Beige",
  "1155": "Beige",
  "1180": "Cappuccino",
  "1190": "Beige",
  "1202": "Blu Medio",
  "1203": "Blu",
  "1205": "Blu",
  "1206": "Blu",
  "1218": "Blu",
  "1227": "Blu",
  "1228": "Blu Chiaro",
  "1233": "Blu",
  "1236": "Blu",
  "1244": "Blu",
  "1245": "Blu Inchiostro",
  "1248": "Blu Navy",
  "1253": "Blu",
  "1254": "Blu",
  "1270": "Blu",
  "1275": "Blu Notte",
  "1277": "Blu",
  "1281": "Blu",
  "1286": "Blu Denim",
  "1288": "Blu",
  "1291": "Blu",
  "1292": "Blu",
  "1293": "Blu Dark",
  "1297": "Blu Medio",
  "1412": "Avio",
  "1420": "Avio",
  "1515": "Arancio",
  "1530": "Caramello",
  "1672": "Rosso",
  "1735": "Muschio",
  "1750": "Verde Militare",
  "1753": "Verde Oliva",
  "1782": "Verde Militare",
  "1794": "Verde Oliva",
  "1928": "Senape",
  "1948": "Senape",
  "2208": "Tabacco",
  "2218": "Caramello",
  "2221": "Tabacco",
  "2226": "Cuoio",
  "2232": "Tabacco",
  "2233": "Tabacco",
  "2235": "Tabacco",
  "2250": "Tabacco",
  "2267": "Caffè",
  "2274": "Cacao",
  "2310": "Cammello",
  "2317": "Cammello",
  "2321": "Cammello",
  "2370": "Cammello",
  "2419": "Susina",
  "2421": "Prugna",
  "2430": "Bordeaux",
  "2435": "Bordeaux",
  "2442": "Bordeaux",
  "2702": "Fango",
  "2706": "Fango",
  "2707": "Fango",
  "2719": "Fango",
  "2726": "Fango",
  "2733": "Fango",
  "2736": "Stone",
  "3367": "Var Galles Neropanna",
  "3581": "Var Beige Oro",
  "3590": "Var Bordeaux Noce",
  "3602": "Var Blu Grigio",
  "3603": "Var Celeste Verde",
  "3604": "Var Giallo Pesca",
  "3605": "Var Verde Oliva",
  "3617": "Var Marrone",
  "3629": "Var Marrone Nero",
  "3655": "Var Beige Marrone",
  "3665": "Var Toni Beige",
  "3704": "Var Blu Panna",
  "3717": "Var Nero Panna",
  "3724": "Var Nero Panna",
  "3728": "Var Ruggine",
  "3731": "Var Grigio",
  "3735": "Var Bianco Marrone",
  "3739": "Tortuga",
  "3743": "Var Grigio Scuro",
  "3756": "Var Celeste Cammello",
  "3791": "Marrone Celeste",
  "3796": "Marrone",
  "3893": "Geometrico",
  "4764": "Var Bordeaux Panna",
  "4770": "Var Toni Rosa",
  "4789": "Var Marrone Arancio",
  "4796": "Var Fondo Nero",
  "4797": "Var Fondo Blu",
  "4800": "Var Fondo Nero",
  "4805": "Var Fondo Marrone",
  "4808": "Var Fondo Celeste",
  "4819": "Var Toni Celeste",
};

const LUISA_COLOR_PREFIX_FAMILIES: Readonly<Record<string, string>> = {
  "00": "Oro",
  "02": "Panna",
  "03": "Rosa",
  "05": "Verde",
  "06": "Celeste",
  "08": "Grigio Melange",
  "09": "Marrone",
  "10": "Grigio",
  "11": "Beige",
  "12": "Blu",
  "14": "Avio",
  "15": "Arancio",
  "16": "Rosso",
  "17": "Verde",
  "19": "Senape",
  "22": "Tabacco",
  "23": "Cammello",
  "24": "Bordeaux",
  "27": "Fango",
  "33": "Fantasia",
  "35": "Fantasia",
  "36": "Fantasia",
  "37": "Fantasia",
  "38": "Geometrico",
  "47": "Fantasia",
  "48": "Fantasia",
};

function resolveSingleFourDigitColorCode(
  rawToken: string,
  dynamicCodeMap?: Map<string, string>,
): string | null {
  const digits = rawToken.replace(/\D/g, "");
  if (!digits) return null;
  const padded = digits.length <= 4 ? digits.padStart(4, "0") : digits.slice(0, 4);
  const noZero = digits.replace(/^0+/, "");
  if (dynamicCodeMap) {
    const dyn =
      dynamicCodeMap.get(padded) ??
      dynamicCodeMap.get(digits) ??
      (noZero ? dynamicCodeMap.get(noZero) : undefined);
    if (dyn) return dyn;
  }
  if (LUISA_COLOR_CODE_EXACT[padded]) {
    return LUISA_COLOR_CODE_EXACT[padded];
  }
  const prefix = padded.slice(0, 2);
  if (LUISA_COLOR_PREFIX_FAMILIES[prefix]) {
    return LUISA_COLOR_PREFIX_FAMILIES[prefix];
  }
  return null;
}

export function resolveLuisaColorCode(
  rawColor: string,
  dynamicCodeMap?: Map<string, string>,
): string {
  const trimmed = rawColor.trim();
  if (!trimmed) return trimmed;
  // Already contains descriptive words (not strictly numeric / slash-separated codes)
  if (!/^\d{1,12}(?:\s*[/\s_-]+\s*\d{1,12})*$/.test(trimmed)) {
    return trimmed;
  }
  const fullDigits = trimmed.replace(/\D/g, "").replace(/^0+/, "");
  if (dynamicCodeMap) {
    const directDyn =
      dynamicCodeMap.get(trimmed) ??
      (fullDigits ? dynamicCodeMap.get(fullDigits) : undefined);
    if (directDyn) return directDyn;
  }
  const parts = trimmed.split(/[/\s_-]+/).filter(Boolean);
  const resolvedParts: string[] = [];
  for (const part of parts) {
    const label = resolveSingleFourDigitColorCode(part, dynamicCodeMap);
    if (label && !resolvedParts.includes(label)) {
      resolvedParts.push(label);
    }
  }
  if (resolvedParts.length > 0) {
    return resolvedParts.join(" ");
  }
  return trimmed;
}

