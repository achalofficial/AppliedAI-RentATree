"""
health_factors.py
─────────────────
Research data on mango tree health factors used in the Excel report's
"Mango Health Research" sheet.

Each tuple:
  (index, factor_name, what_to_look_for, healthy_appearance,
   unhealthy_signs, investment_risk_level)

Sources: UF/IFAS, Penn State PlantVillage, Frontiers in Microbiology,
         Tamil Nadu Agricultural University, CABI.
"""

HEALTH_FACTORS: list[tuple] = [
    (
        1,
        "Leaf Color & Tone",
        "Overall color uniformity of mature canopy foliage",
        "Deep, uniform glossy green on mature leaves; new flush is reddish-copper (normal)",
        "Yellowing (chlorosis), pale washed-out green (micronutrient deficiency), "
        "mosaic patterns (viral), brown scorched edges (fertilizer burn/salt)",
        "HIGH",
    ),
    (
        2,
        "Leaf Texture & Surface",
        "Smoothness, spots, coatings and distortions on individual leaves",
        "Smooth, firm, turgid leaves with a waxy sheen; veins clearly visible but not distorted",
        "White/grey powdery coating (powdery mildew), dark irregular spots (anthracnose), "
        "bronze stippling with webbing (spider mites), pimple-like galls (gall midge), "
        "curling/cupping (aphid/leafhopper)",
        "HIGH",
    ),
    (
        3,
        "Canopy Density & Light Penetration",
        "Volume, fullness and structure of leaf canopy from side and above",
        "Balanced dome; dense enough for vigor but not overcrowded; "
        "3–4 well-spaced scaffold branches; terminal shoots visible at perimeter",
        "Sparse/thin canopy (stress/disease), excessively thick interior (light starvation), "
        "one-sided canopy (root damage/storm), dead inner branches (borer/dieback)",
        "HIGH",
    ),
    (
        4,
        "Anthracnose (Colletotrichum gloeosporioides)",
        "Dark lesion patterns on leaves, shoots, flowers, and fruit",
        "Leaves and fruit surfaces free of dark, irregular spots or sunken lesions",
        "Black irregular necrotic patches on leaf margins/tips; sunken dark lesions on young fruit; "
        "blossom blight (brown-black panicle blight); premature fruit drop; post-harvest black rot",
        "CRITICAL",
    ),
    (
        5,
        "Powdery Mildew (Oidium mangiferae)",
        "White powdery coating on young tissues, especially during flowering",
        "Flowers, young leaves, and young shoots clean and clear",
        "White-grey powdery growth on panicles/young leaves; infected flowers turn brown and drop "
        "before fruit set; dark underside lesions; defoliation of tips in severe cases",
        "CRITICAL",
    ),
    (
        6,
        "Sooty Mold & Honeydew Deposits",
        "Black shiny velvety coating on leaf surfaces, branches, and fruit",
        "Leaf surfaces clean, green, and glossy with no black film",
        "Black sooty coating (blocks photosynthesis); sticky honeydew deposits; confirms sap-sucking "
        "insects active above; unmarketable fruit",
        "MEDIUM-HIGH",
    ),
    (
        7,
        "Mango Hopper / Leafhopper Damage",
        "Stippling, browning of flower panicles, honeydew residue",
        "Flower panicles are green to cream-colored; no browning or shriveling",
        "Brown dried-out florets on panicles; nymphs/adults visible on tender shoots; "
        "sooty mold on leaves (secondary honeydew symptom); yellowing and loss of vigor",
        "HIGH",
    ),
    (
        8,
        "Mealybug & Scale Insect Infestation",
        "Fluffy white waxy masses on shoots/leaves/bark; crusty encrustations on branches",
        "Stems, leaf undersides, and branch crotches clean with no insect colonies",
        "Cottony masses on shoots (mealybugs); grey/brown crusty encrustations on bark (scale); "
        "yellowing and leaf drop; sooty mold cascade; stunted new growth",
        "MEDIUM-HIGH",
    ),
    (
        9,
        "Trunk & Bark Condition",
        "Surface integrity of main trunk and primary scaffold branches",
        "Bark intact, firm, relatively smooth (age-appropriate); no active cracking, oozing, "
        "or hollow areas; trunk base solid and well-anchored",
        "Circular exit holes (stem borer); gummy yellow-brown exudate (dieback disease/bacterial canker); "
        "deep longitudinal cracks; detached/peeling bark with hollow cavities; white fungal fans under loose bark",
        "HIGH",
    ),
    (
        10,
        "Branch Structure & Scaffold Integrity",
        "Number, spacing, angle, and condition of primary and secondary branches",
        "3–4 well-spaced scaffold branches; branches radiate outward/upward at balanced angles; "
        "no major dead limbs",
        "Dead branches (stag-heading); progressive browning from tips (dieback); "
        "crossing/rubbing branches; very few terminal fruiting positions; "
        "heavily pruned unhealed stumps; girdling at crotches",
        "HIGH",
    ),
    (
        11,
        "Dieback Disease (Lasiodiplodia theobromae)",
        "Progressive tip-to-base browning and dying of branches",
        "New shoots green, flexible, actively growing; no browning of branch tips",
        "Branch tips dry out progressively from tip downward; leaves turn brown and remain attached; "
        "gummy exudate from bark; dark discoloration in cut wood",
        "HIGH",
    ),
    (
        12,
        "Flower Panicle Development (Seasonal)",
        "Presence, color, density, and condition of flowering structures",
        "Large branched panicles at terminals; flowers cream/white/pale yellow and abundant; "
        "30–80% hermaphrodite flowers for fruit set",
        "Short sparse panicles; white powdery coating (powdery mildew); browning/drying before "
        "full bloom (hopper/anthracnose); panicles absent in flowering season (stress)",
        "CRITICAL",
    ),
    (
        13,
        "Fruit Development Stage (Seasonal)",
        "Presence and condition of developing fruit on the tree",
        "Firm, uniformly shaped fruit with clean smooth skin; fruit distributed across canopy "
        "perimeter; color appropriate to variety and maturity stage",
        "Black sunken spots on skin (anthracnose); discoloration from stem end (stem end rot); "
        "misshapen/scarred fruit (insect damage); premature fruit drop; fruit with exit/entry holes (borer/fruit fly)",
        "CRITICAL",
    ),
    (
        14,
        "Overall Tree Vigor & Growth Activity",
        "Signs of active current-season growth across the tree",
        "Visible new flush growth at multiple terminals; multiple flushes per year; "
        "trunk/scaffold well-developed; tree appears full and actively growing",
        "No new growth in growing season (dormancy stress/root problems); very few growth tips; "
        "disproportionately large trunk vs thin canopy; mossy growth on bark (high humidity, disease risk)",
        "HIGH",
    ),
    (
        15,
        "Soil & Environment (Contextual)",
        "Ground conditions, drainage signs, competition from weeds/vines",
        "Mulched or clean well-drained soil; no competing vegetation wrapping trunk; "
        "moderate moisture retention visible",
        "Heavy vine wrapping on trunk (bark damage/competition); waterlogged or cracked/parched soil; "
        "encroaching undergrowth preventing air circulation; extreme slope causing root wash",
        "MEDIUM",
    ),
]
