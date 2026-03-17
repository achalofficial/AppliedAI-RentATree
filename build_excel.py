import json
import openpyxl
from openpyxl.styles import (
    Font, Fill, PatternFill, Alignment, Border, Side,
    GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

# ── 1. LOAD TREE API DATA ────────────────────────────────────────────────────
with open("trees_data.json") as f:
    api_trees = json.load(f)

api_map = {t["treeCode"]: t for t in api_trees}

# ── 2. ALL HEALTH ANALYSIS RESULTS ──────────────────────────────────────────
batch1 = [
  {"tree_code":"TREEMGAL0182","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Medium-sized mango tree with a multi-stem trunk and moderately dense canopy showing mixed green foliage with some older yellowing leaves on the ground. A developing mango fruit is visible hanging on the left branch, indicating active fruiting; bark appears intact with minor roughness but no obvious cracking or oozing."},
  {"tree_code":"TREEMGAL0178","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.4,"investment_rating":"MEDIUM","observations":"Tree displays a somewhat open and sparse canopy with pale to light-green foliage, suggesting moderate stress or nutrient deficiency; multiple upright branches are visible but the canopy coverage is uneven. No fruit or flowers are visible, and heavy leaf litter on the ground indicates recent shedding."},
  {"tree_code":"TREEMGAL0177","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Large mature mango tree photographed from beneath, showing a broad spreading canopy with deep green leaves and visible flower panicles emerging, indicating active flowering stage. Trunk and major branches appear structurally solid with no visible signs of disease or significant pest damage."},
  {"tree_code":"TREEMGAL0176","leaf_color_score":7,"canopy_density_score":8,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":8,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Tree shows a dense, well-filled canopy with predominantly healthy green foliage and multiple visible flower panicles indicating strong fruiting potential; some leaves show slight yellowing at margins but overall leaf coverage is abundant. The lower branch structure is wide-spreading with good canopy spread though the trunk base is partially obscured."},
  {"tree_code":"TREEMGAL0175","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.1,"investment_rating":"MEDIUM","observations":"Tree presents a somewhat sparse and unevenly distributed canopy with mixed green and yellowing foliage, suggesting moderate stress; the trunk appears to have vines or creepers wrapping around the lower section which could impact long-term bark health. No flowers or fruit are visible, and overall canopy density is below average for a healthy mango tree."},
  {"tree_code":"TREEMGAL0174","leaf_color_score":8,"canopy_density_score":8,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":8,"overall_vigor_score":8,"flowers_or_fruit_visible":False,"overall_health_score":7.9,"investment_rating":"HIGH","observations":"Healthy and vigorous mango tree with a dense, full canopy displaying deep glossy green leaves indicating excellent nutritional status; the multi-branching structure is well spread and balanced with good canopy coverage. No visible disease or pest damage, and the trunk bark appears intact with normal texture; new growth shoots are visible at the base of the tree."},
  {"tree_code":"TREEMGAL0172","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Tree has a multi-stemmed base with twisted trunk structure and a reasonably dense canopy with mixed dark and lighter green leaves; several drooping lower branches with hanging leaves are visible which is typical for mango but canopy balance is moderate. No flowers or fruit visible, and the trunk base shows some roughness but no obvious cracking or disease signs."},
  {"tree_code":"TREEMGAL0169","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.6,"investment_rating":"MEDIUM","observations":"Tree is photographed from below showing a relatively open canopy with some bare branch sections and a spread of green foliage concentrated mainly in the upper portions; overall canopy is moderately sparse with visible sky gaps suggesting some defoliation or pruning impact. No flowers or fruit are visible and the surrounding ground area is dominated by dry grass and leaf litter."},
  {"tree_code":"TREEMGAL0167","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Well-structured mango tree with a clear multi-stem base and reasonably full canopy showing healthy green leaves; flower panicles are clearly visible at the canopy apex, indicating the tree is in active flowering. Trunk bark appears firm and intact with no visible cracking or oozing, and no significant pest or disease damage is evident."},
  {"tree_code":"TREEMGAL0166","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Tree shows a moderately dense canopy with green foliage and multiple visible flower panicles indicating good fruiting activity; however, there is a notable cluster of dry/dead hanging material near the trunk junction which may indicate a nest, gall, or dead wood attachment that warrants closer inspection. Bark appears slightly weathered with some textural roughness but no obvious oozing."},
  {"tree_code":"TREEMGAL0165","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.4,"investment_rating":"MEDIUM","observations":"Tree has a somewhat open and spreading canopy with moderate green leaf coverage and a few visible flower panicles suggesting early flowering; the canopy is uneven with some bare branch sections visible, and the multi-branching structure is somewhat irregular. The trunk shows age-related roughness but no critical damage, and no obvious pest infestation is visible."},
  {"tree_code":"TREEMGAL0164","leaf_color_score":8,"canopy_density_score":8,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":8,"overall_vigor_score":9,"flowers_or_fruit_visible":True,"overall_health_score":8.0,"investment_rating":"HIGH","observations":"Highly vigorous tree with an abundant and dense canopy of bright to deep green leaves and multiple developing mango fruits clearly visible throughout the canopy; the tree also shows active new growth flushes at the base, indicating strong overall vigor. Branch structure is well-spread and multi-layered with excellent fruit set, making this one of the strongest trees in the batch."},
  {"tree_code":"TREEMGAL0163","leaf_color_score":7,"canopy_density_score":8,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Tree displays a full and well-distributed canopy with mostly healthy green foliage and visible flower panicles at multiple points, though some leaves show yellowing patches and there are areas of concern with what appear to be powdery or discolored panicles that may indicate early powdery mildew on the flowers. Overall structure and trunk condition are sound, but the floral health should be monitored."},
  {"tree_code":"TREEMGAL0162","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Tree features a clear single trunk with well-spaced branching scaffold but a somewhat sparse and open canopy with patchy green leaf coverage; several bare branch sections are visible in the upper canopy suggesting recent defoliation or seasonal leaf drop. No flowers or fruit are visible, and bark is intact with normal weathering patterns and no active disease signs."},
  {"tree_code":"TREEMGAL0161","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.9,"investment_rating":"MEDIUM","observations":"Tree shows a notably open and sparse canopy with limited leaf coverage, several large bare branch sections, and a visibly yellowing leaf indicating possible nutrient stress or early decline; the trunk has a distinctive curved and weathered appearance with some surface texture that warrants monitoring. No flowers or fruit are present, and the overall vigor appears below average for a productive mango tree."},
]

batch2 = [
  {"tree_code":"TREEMGAL0132","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Tree shows fresh bright-green new growth on lower branches with a multi-stemmed trunk structure and firm bark. Heavy leaf litter on the ground indicates seasonal shedding; canopy is moderately dense but not fully uniform."},
  {"tree_code":"TREEMGAL0127","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":8,"flowers_or_fruit_visible":True,"overall_health_score":7.3,"investment_rating":"MEDIUM","observations":"Tree is in active flowering with abundant panicles visible throughout the canopy, indicating strong reproductive vigor. Leaves are mostly green with some lighter new growth; trunk is intact with no major defects."},
  {"tree_code":"TREEMGAL0124","leaf_color_score":6,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Heavy flowering is present throughout the canopy with multiple panicle clusters at varying stages; some leaves show yellow-green coloration indicating possible nutrient stress or new flush. Overall canopy spread is good with reasonable branch distribution."},
  {"tree_code":"TREEMGAL0122","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Tree has a full multi-trunk structure with a dense upper canopy and good green leaf coverage; some inner branches are bare but outer foliage is healthy. Trunk shows slight roughness and irregular surface texture but no obvious wounds or oozing."},
  {"tree_code":"TREEMGAL0121","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":8,"branch_structure_score":8,"overall_vigor_score":8,"flowers_or_fruit_visible":True,"overall_health_score":7.7,"investment_rating":"HIGH","observations":"Well-formed tree with a single clean trunk, well-spaced ascending branch scaffold, and a balanced full canopy; flowering panicles are visible in the mid-canopy indicating good productivity. Leaves are uniformly green and the tree displays strong overall structure."},
  {"tree_code":"TREEMGAL0119","leaf_color_score":8,"canopy_density_score":7,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.4,"investment_rating":"MEDIUM","observations":"Leaves are deep, glossy green and healthy-looking with no visible disease or pest spots; a flowering panicle is visible in the upper right of the canopy confirming active productivity. Some lower yellowing leaves near ground level likely represent natural senescence."},
  {"tree_code":"TREEMGAL0118","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.4,"investment_rating":"MEDIUM","observations":"Tree has a spreading multi-branched structure but the canopy appears thin and uneven with significant bare branch sections visible; a small mango fruit is visible confirming active fruiting. Dry bare soil underneath and pale leaf color suggest some moisture stress."},
  {"tree_code":"TREEMGAL0117","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":5,"pest_damage_score":6,"trunk_bark_score":4,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.1,"investment_rating":"LOW","observations":"Trunk base shows significant hollowing, rot, and structural damage at the crown union, representing a serious health concern. Canopy is sparse with limited foliage and the surrounding ground cover is entirely dry and stressed."},
  {"tree_code":"TREEMGAL0116","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Multiple small developing mango fruits are visible hanging from branches, confirming active fruiting; one dried/browning leaf is noted but the majority of foliage is healthy green. Trunk bark is intact and the branch scaffold is reasonably open and balanced."},
  {"tree_code":"TREEMGAL0115","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Tree has a sturdy multi-trunk base with a full, moderately dense canopy and predominantly healthy green leaves; a few yellowing older leaves are visible on one branch, likely natural turnover. Bark is intact and the tree presents good overall structural balance."},
  {"tree_code":"TREEMGAL0114","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.1,"investment_rating":"MEDIUM","observations":"Tree has a sparse canopy with significant areas of bare branches visible; trunk shows a twisted multi-stem form with vines wrapping around the main stems, which may indicate neglect or competition stress. Leaf foliage is moderate green but the overall density is below average."},
  {"tree_code":"TREEMGAL0113","leaf_color_score":7,"canopy_density_score":5,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.1,"investment_rating":"MEDIUM","observations":"Canopy is visibly sparse with large portions of bare branches and minimal leaf coverage on most limbs; a few small flowering panicles are present on one branch indicating some reproductive activity. Trunk base is not clearly visible but the tree's overall structure shows age-related dieback."},
  {"tree_code":"TREEMGAL0112","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.6,"investment_rating":"MEDIUM","observations":"Tree shows active growth with dense foliage including fresh lower-canopy shoots; some leaves display brown spotting or discoloration consistent with minor fungal or anthracnose activity. Small flowering panicles are visible in the lower branches indicating the tree is in a productive phase."},
  {"tree_code":"TREEMGAL0110","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.3,"investment_rating":"MEDIUM","observations":"Tree presents a broad, horizontally spreading canopy structure with generally healthy green foliage and no obvious disease lesions or pest damage; heavy dried leaf litter underneath suggests the tree recently underwent a significant leaf-flush cycle. Trunk is partially visible but appears structurally sound."},
  {"tree_code":"TREEMGAL0108","leaf_color_score":6,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Tree is in active flowering with abundant panicles visible across multiple branches; foliage shows a mix of mature dark green and lighter yellow-green leaves, with some leaves showing yellowing that may indicate mild nutrient deficiency or stress. Trunk has some irregular bark texture but no major structural concerns."},
]

batch3 = [
  {"tree_code":"TREEMGAL0106","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Tree shows moderate green foliage with acceptable density, viewed from within the canopy revealing a multi-stemmed spreading structure. Some bare branches visible and ground litter is heavy, but no overt disease or pest damage signs."},
  {"tree_code":"TREEMGAL0105","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Moderately healthy tree with reasonable green foliage and a well-defined multi-stem trunk structure; new leaf growth visible at lower branches indicating active vigor. Canopy is somewhat sparse and open with visible sky gaps, but no significant disease or pest damage observed."},
  {"tree_code":"TREEMGAL0104","leaf_color_score":4,"canopy_density_score":2,"disease_signs_score":5,"pest_damage_score":6,"trunk_bark_score":6,"branch_structure_score":3,"overall_vigor_score":3,"flowers_or_fruit_visible":False,"overall_health_score":4.1,"investment_rating":"LOW","observations":"This appears to be a very young sapling or recently transplanted tree with virtually no canopy development — only a thin bare stem visible under a larger neighboring tree's canopy. The tag is hung on a thin wire suggesting minimal established structure, and heavy leaf litter on the bare red soil indicates a stressed low-vigor state."},
  {"tree_code":"TREEMGAL0103","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Solid mature tree with a strong thick trunk, good green canopy density and well-spread branching; leaves appear healthy green with no visible disease spots or discoloration. The tree presents a stable mid-range health profile with no alarming signs of pest or disease pressure."},
  {"tree_code":"TREEMGAL0102","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":6.0,"investment_rating":"MEDIUM","observations":"Tree shows active flowering at the canopy top, but the lower foliage is sparse and the ground is blanketed with heavy dead leaf fall suggesting the tree is in a late-season or stressed state. The trunk bark appears intact but the overall canopy coverage is thin with many bare inner branches."},
  {"tree_code":"TREEMGAL0100","leaf_color_score":8,"canopy_density_score":8,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":8,"overall_vigor_score":8,"flowers_or_fruit_visible":False,"overall_health_score":7.9,"investment_rating":"HIGH","observations":"One of the healthier trees in this batch, displaying dense deep green foliage with good canopy spread and well-structured branching. No visible signs of disease, pest damage or bark issues; a young sucker/offset plant is visible at the base indicating vigorous root system activity."},
  {"tree_code":"TREEMGAL0098","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Well-structured tree with a sturdy multi-branch framework and good mid-green foliage coverage throughout the canopy. No obvious disease or pest signs are present; the bark appears intact with minor surface aging typical for a mature mango."},
  {"tree_code":"TREEMGAL0097","leaf_color_score":5,"canopy_density_score":6,"disease_signs_score":5,"pest_damage_score":6,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.6,"investment_rating":"MEDIUM","observations":"Tree is in full flower with numerous panicles, but significant yellowing and browning of leaves is clearly visible alongside the blossoms, indicating possible nutrient deficiency, anthracnose, or powdery mildew stress coinciding with the flowering period. The canopy has moderate density but leaf health is notably compromised with yellow-brown discoloration on multiple leaves."},
  {"tree_code":"TREEMGAL0096","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":6,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.6,"investment_rating":"MEDIUM","observations":"Tree is actively flowering with visible panicles but the canopy is sparse with many bare crossing branches and only moderate leaf coverage; some wilted or dried leaf tips are visible. The overall structure is irregular and somewhat overcrowded near the base, reducing airflow and potentially promoting disease."},
  {"tree_code":"TREEMGAL0094","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":5,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.6,"investment_rating":"MEDIUM","observations":"The trunk shows visible roughness, knobby growths and potential pruning scars that lower the bark score; the canopy is relatively sparse with many bare exposed branches. Leaf color is acceptable mid-green on remaining foliage but overall canopy fill and structural balance are below average for a productive mango."},
  {"tree_code":"TREEMGAL0091","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.3,"investment_rating":"MEDIUM","observations":"Tree is in active flowering with multiple panicles spread across the canopy, but several leaves display a yellowish cast indicating possible nutrient stress or early disease. The trunk and primary branches appear structurally sound, though the canopy density is moderate with visible sky gaps."},
  {"tree_code":"TREEMGAL0089","leaf_color_score":6,"canopy_density_score":7,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.4,"investment_rating":"MEDIUM","observations":"Actively flowering tree with a reasonably full canopy, though mixed yellow-green and pale leaf coloration throughout suggests some nutritional stress. The multi-stem structure appears stable and the bark is intact; the flowering panicles are abundant but some appear brownish suggesting partial panicle dieback."},
  {"tree_code":"TREEMGAL0088","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.9,"investment_rating":"MEDIUM","observations":"Flowering tree with sparse canopy density and numerous bare exposed branches creating an open, somewhat skeletal appearance; some browned flower panicles and mild reddish-brown leaf discoloration are visible. The trunk bark shows some roughening and minor cracking but no severe damage."},
  {"tree_code":"TREEMGAL0087","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Well-developed tree with abundant flowering panicles and a reasonably full canopy of dark green healthy leaves; minor trunk bark roughness noted at the base but no severe cracking or oozing. Overall this is one of the better-performing flowering trees in the batch with good vigor and flower load."},
  {"tree_code":"TREEMGAL0086","leaf_color_score":7,"canopy_density_score":8,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Healthy compact tree with a dense dark green canopy and multiple active flowering panicles distributed throughout; the branch structure is well-balanced and the trunk bark appears intact. This tree shows strong overall presentation and is among the top performers in this batch."},
]

batch4 = [
  {"tree_code":"TREEMGAL0085","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Tree displays moderate green foliage with visible flowering panicles indicating active reproductive stage. Canopy is somewhat open with a multi-branch structure; fallen leaves around base suggest seasonal shedding but overall condition is good."},
  {"tree_code":"TREEMGAL0083","leaf_color_score":6,"canopy_density_score":7,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.6,"investment_rating":"MEDIUM","observations":"Heavy flowering throughout the canopy with abundant panicles, though some browning on flower clusters suggests possible powdery mildew or heat stress. Several leaves show yellowing and a few drooping branches lower the canopy uniformity score."},
  {"tree_code":"TREEMGAL0082","leaf_color_score":5,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.6,"investment_rating":"MEDIUM","observations":"Canopy appears noticeably sparse with many exposed bare branches and a heavy accumulation of dry brown fallen leaves beneath, indicating significant leaf drop. Leaf color is a dull, pale green with some browning tips; minimal flowering visible at branch tips."},
  {"tree_code":"TREEMGAL0080","leaf_color_score":7,"canopy_density_score":8,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":8,"flowers_or_fruit_visible":True,"overall_health_score":7.4,"investment_rating":"MEDIUM","observations":"Well-developed tree with a broad, full canopy and dense foliage showing good green color. Abundant flowering panicles distributed across the canopy indicate strong reproductive vigor; trunk is upright and solid with no visible structural concerns."},
  {"tree_code":"TREEMGAL0079","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Tree shows active flowering with numerous panicles and reasonably dense green foliage, though the trunk base is partially obscured by surrounding undergrowth and low shoots. Overall canopy appears slightly uneven with some thinner sections on one side."},
  {"tree_code":"TREEMGAL0078","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.9,"investment_rating":"MEDIUM","observations":"Tree presents a heavily spreading low canopy with branches drooping close to or touching the ground, obscuring the trunk base entirely. Foliage is green but sparse; sparse minor flowering visible; the sprawling unmanaged growth pattern reduces structural integrity."},
  {"tree_code":"TREEMGAL0077","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Compact, well-rounded tree with a good canopy spread and noticeable flowering panicles throughout. Leaves show healthy green color, the trunk appears firm with bark in reasonable condition, and the multi-branch structure is balanced overall."},
  {"tree_code":"TREEMGAL0076","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.3,"investment_rating":"MEDIUM","observations":"Tree has an open canopy with visible sky gaps and some browning on flower panicles that may indicate disease pressure or heat stress. Active new shoot growth from the base and lower trunk is vigorous; overall foliage color is a mixed light-to-medium green."},
  {"tree_code":"TREEMGAL0075","leaf_color_score":8,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":8,"flowers_or_fruit_visible":True,"overall_health_score":7.4,"investment_rating":"MEDIUM","observations":"Healthy-looking tree with lush, bright to deep green foliage and well-distributed flowering panicles across the canopy. Branching structure is reasonably balanced and the canopy spread appears vigorous with no obvious signs of severe disease or pest damage."},
  {"tree_code":"TREEMGAL0074","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.3,"investment_rating":"MEDIUM","observations":"Multi-stemmed tree with a moderately open canopy showing medium-green foliage; some minor yellowing visible on scattered leaves. Flowers are sparsely present; the trunk base has multiple stems growing close together which may cause crowding stress over time."},
  {"tree_code":"TREEMGAL0071","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Tree with good-sized, bright green leaves and active flowering panicles; the trunk and main stems appear smooth and intact. Canopy spread is moderate but somewhat uneven with sparser coverage on one side; surrounding undergrowth is encroaching near the base."},
  {"tree_code":"TREEMGAL0070","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Well-shaped tree with a broad spreading canopy and good dark green foliage coverage. Flowering panicles are visible across the upper canopy; trunk and main branches appear structurally sound with bark in good condition."},
  {"tree_code":"TREEMGAL0068","leaf_color_score":8,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Leaves are a vibrant deep green with good size and gloss visible in close-up sections of the canopy. The trunk shows some knotted gnarling near the base with dense growth obstruction, and the canopy is somewhat sparse in the mid-section despite vigorous leaf growth at the periphery."},
  {"tree_code":"TREEMGAL0067","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.7,"investment_rating":"MEDIUM","observations":"Tree exhibits a noticeably sparse and open canopy with many large bare branches visible and light foliage cover. Leaf color is medium green but leaves are few in number; no flowers or fruit detected; the skeletal branch structure suggests either heavy pruning or significant dieback."},
  {"tree_code":"TREEMGAL0066","leaf_color_score":8,"canopy_density_score":8,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":8,"flowers_or_fruit_visible":False,"overall_health_score":7.7,"investment_rating":"HIGH","observations":"Impressively dense, full canopy with rich deep green foliage covering the entire frame; leaves appear large, healthy, and lustrous with no visible disease spots or pest damage. The canopy is so dense the trunk is barely visible, indicating vigorous overall growth and excellent leaf retention."},
  {"tree_code":"TREEMGAL0064","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Tree shows a moderately dense canopy with healthy medium-to-dark green foliage and a reasonable spread. Minor flowering panicles are visible throughout; some lower branches appear leggy and unevenly spaced, but the trunk and main limb structure are intact and firm."},
]

batch5 = [
  {"tree_code":"TREEMGAL0063","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.3,"investment_rating":"MEDIUM","observations":"Mixed canopy with both mature dark-green foliage and lighter young flush growth; visible dried/reddish floral remnants at branch tips suggest post-flowering stage. Canopy is moderately dense but somewhat uneven with patchy gaps; bark appears intact."},
  {"tree_code":"TREEMGAL0062","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.1,"investment_rating":"MEDIUM","observations":"Image captured from beneath the canopy revealing a multi-stemmed structure with solid, well-formed bark and branches; the ground is heavily blanketed with shed brown leaves indicating recent leaf-drop and canopy thinning. Active green foliage is present on upper branches but density appears reduced from this angle."},
  {"tree_code":"TREEMGAL0061","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.7,"investment_rating":"MEDIUM","observations":"Tree shows significant bare branching in the upper and middle canopy with sparse foliage distribution; new bright-green leaf flush is emerging at several branch tips suggesting recovery, but overall canopy coverage is currently low. Bark is pale and slightly rough with no obvious severe damage."},
  {"tree_code":"TREEMGAL0059","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":False,"overall_health_score":7.0,"investment_rating":"MEDIUM","observations":"Well-structured mango tree with a moderately dense canopy of healthy mid-to-deep green foliage; trunk is solid and multi-branched with generally intact bark showing normal age-related texture. Heavy shed leaf litter at base is consistent with seasonal leaf turnover rather than disease stress."},
  {"tree_code":"TREEMGAL0058","leaf_color_score":6,"canopy_density_score":6,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.1,"investment_rating":"MEDIUM","observations":"Tree has a moderately open canopy with mixed foliage density; some reddish-brown leaf tips and scattered dried flower remnants visible in the upper canopy suggest recent post-flowering stress or minor disease pressure. Trunk bark shows minor roughness and light surface cracking consistent with a maturing tree."},
  {"tree_code":"TREEMGAL0057","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Reasonably healthy tree with a broad spread of deep-green mature leaves and small developing fruit visible at branch tips; canopy coverage is good with minor gaps. Trunk bark shows some scarring and an asymmetric low branch, but overall structure supports productive output."},
  {"tree_code":"TREEMGAL0056","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.7,"investment_rating":"MEDIUM","observations":"Tree exhibits a largely bare upper canopy with many leafless, grey-toned branches and limited active foliage concentrated toward the lower and peripheral zones; a vigorous young sucker or low-branch rosette of bright-green new growth is present at the base. The overall canopy structure appears thinned and in need of recovery."},
  {"tree_code":"TREEMGAL0055","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Tree shows a mix of deep-green mature leaves and lighter new growth; dried flower panicles are visible in the upper canopy indicating recent bloom. Foliage is reasonably dense and no significant pest damage or disease spotting is visible on the accessible leaves."},
  {"tree_code":"TREEMGAL0054","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":6.9,"investment_rating":"MEDIUM","observations":"Tree displays a well-filled canopy with predominantly bright to mid-green healthy leaves and visible dried floral panicles in the upper canopy suggesting productive flowering season. Branch architecture is broad and well-distributed; trunk bark appears slightly lichen-covered but structurally sound."},
  {"tree_code":"TREEMGAL0053","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":8,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.3,"investment_rating":"MEDIUM","observations":"One of the healthier trees in the batch with clean mid-to-deep green foliage, a developing mango fruit visibly hanging from a branch, and a solid well-formed multi-stemmed trunk with intact bark. Branch structure is well spread and canopy density is good with no visible disease spots or pest marks."},
  {"tree_code":"TREEMGAL0052","leaf_color_score":7,"canopy_density_score":7,"disease_signs_score":7,"pest_damage_score":8,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":7,"flowers_or_fruit_visible":True,"overall_health_score":7.1,"investment_rating":"MEDIUM","observations":"Active and productive tree with visible small developing fruits and flowering panicle remnants in the mid-canopy; leaves are a healthy dark green with good gloss and the branch framework is spread and well-anchored. Bark on visible trunks is intact and no significant pest or disease damage is apparent."},
  {"tree_code":"TREEMGAL0051","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":6,"branch_structure_score":6,"overall_vigor_score":6,"flowers_or_fruit_visible":True,"overall_health_score":6.4,"investment_rating":"MEDIUM","observations":"Tree has moderately dense green foliage with visible flower panicles indicating it is in or near flowering stage; the trunk is multi-stemmed with some darkening at branch junctions and rough bark texture. The canopy is somewhat open on the upper side but the lower branches carry adequate leaf coverage."},
  {"tree_code":"TREEMGAL0050","leaf_color_score":6,"canopy_density_score":5,"disease_signs_score":6,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":5,"overall_vigor_score":5,"flowers_or_fruit_visible":False,"overall_health_score":5.9,"investment_rating":"MEDIUM","observations":"Image captures a wide-angle view of the tree from below showing a very open, sparse canopy with many bare branches and limited leaf coverage; the thick trunk and primary branches appear structurally sound with intact dark bark. The significant leaf thinning and skeletal branch exposure suggest the tree is in mid-transition between leaf cycles or under mild stress."},
  {"tree_code":"TREEMGAL0047","leaf_color_score":7,"canopy_density_score":6,"disease_signs_score":7,"pest_damage_score":7,"trunk_bark_score":7,"branch_structure_score":7,"overall_vigor_score":6,"flowers_or_fruit_visible":False,"overall_health_score":6.7,"investment_rating":"MEDIUM","observations":"Well-formed tree with a single dominant upright trunk and a symmetrical multi-branch spread; foliage is mid-green with some lighter new growth and minor yellowing on isolated leaves. Trunk bark is firm and intact with minor dark spotting, and the overall branch architecture is clean and balanced."},
  {"tree_code":"TREEMGAL0046","leaf_color_score":5,"canopy_density_score":6,"disease_signs_score":5,"pest_damage_score":6,"trunk_bark_score":7,"branch_structure_score":6,"overall_vigor_score":5,"flowers_or_fruit_visible":True,"overall_health_score":5.7,"investment_rating":"MEDIUM","observations":"Tree has a broad, taller canopy but exhibits significant mixed foliage quality with yellowish-brown and pale green leaves scattered throughout, suggesting possible nutrient deficiency, anthracnose, or post-flowering stress; dried reddish flower panicles are visible throughout the crown. Trunk and main scaffold are structurally sound but the leaf condition warrants monitoring."},
]

all_results = batch1 + batch2 + batch3 + batch4 + batch5
# Index by tree code
health_map = {r["tree_code"]: r for r in all_results}

# ── 3. HEALTH GRADE HELPER ───────────────────────────────────────────────────
def health_grade(score):
    if score >= 8.0: return "Excellent"
    if score >= 7.0: return "Good"
    if score >= 5.5: return "Fair"
    return "Poor"

# ── 4. COLOR PALETTE ─────────────────────────────────────────────────────────
CLR = {
    "header_dark":   "1F3864",   # dark navy
    "header_mid":    "2E75B6",   # blue
    "header_light":  "D6E4F0",   # pale blue
    "HIGH_bg":       "C6EFCE",   # green
    "HIGH_fg":       "276221",
    "MEDIUM_bg":     "FFEB9C",   # yellow
    "MEDIUM_fg":     "9C6500",
    "LOW_bg":        "FFC7CE",   # red
    "LOW_fg":        "9C0006",
    "alt_row":       "F2F7FB",   # alternating row
    "white":         "FFFFFF",
    "score_best":    "00B050",
    "score_good":    "70AD47",
    "score_fair":    "FFC000",
    "score_poor":    "FF0000",
    "research_hdr":  "7030A0",   # purple
    "research_alt":  "F4ECFB",
}

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def bold_font(size=10, color="000000", italic=False):
    return Font(bold=True, size=size, color=color, italic=italic)

def thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def score_color(v):
    if v >= 8: return CLR["score_best"]
    if v >= 7: return CLR["score_good"]
    if v >= 5.5: return CLR["score_fair"]
    return CLR["score_poor"]

# ── 5. CREATE WORKBOOK ────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 – TREE HEALTH ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "Tree Health Analysis"

# Title row
ws1.merge_cells("A1:P1")
ws1["A1"] = "RENTATREE – MANGO TREE HEALTH ANALYSIS REPORT"
ws1["A1"].font = Font(bold=True, size=14, color="FFFFFF")
ws1["A1"].fill = fill(CLR["header_dark"])
ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws1.row_dimensions[1].height = 30

# Sub-title
ws1.merge_cells("A2:P2")
ws1["A2"] = "All Alphonso Mango Trees | Rent A Tree Farm, Dindigul, Tamil Nadu | Visual Health Assessment via AI Image Analysis"
ws1["A2"].font = Font(italic=True, size=9, color="FFFFFF")
ws1["A2"].fill = fill(CLR["header_mid"])
ws1["A2"].alignment = Alignment(horizontal="center")
ws1.row_dimensions[2].height = 18

# Column headers (row 3)
headers = [
    "Tree Code", "Tree Name", "Class.", "Price\n(INR)", "Ship\n(INR)", "Total\nCost",
    "Leaf\nColor\n(1-10)", "Canopy\nDensity\n(1-10)", "Disease\nSigns\n(1-10)",
    "Pest\nDamage\n(1-10)", "Trunk/\nBark\n(1-10)", "Branch\nStructure\n(1-10)",
    "Overall\nVigor\n(1-10)", "Flowers/\nFruit",
    "Health\nScore", "Investment\nRating"
]
col_widths = [18, 22, 10, 10, 8, 10, 9, 9, 9, 9, 9, 9, 9, 9, 10, 14]

for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws1.cell(row=3, column=ci, value=h)
    cell.font = Font(bold=True, size=9, color="FFFFFF")
    cell.fill = fill(CLR["header_mid"])
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws1.column_dimensions[get_column_letter(ci)].width = w
ws1.row_dimensions[3].height = 40

# Observations header in col 17
ws1.column_dimensions["Q"].width = 60
obs_cell = ws1.cell(row=3, column=17, value="Observations")
obs_cell.font = Font(bold=True, size=9, color="FFFFFF")
obs_cell.fill = fill(CLR["header_mid"])
obs_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
obs_cell.border = thin_border()

# Data rows
for ri, tree in enumerate(api_trees):
    code = tree["treeCode"]
    h = health_map.get(code)
    if not h:
        continue
    row = ri + 4
    bg = CLR["alt_row"] if ri % 2 == 1 else CLR["white"]

    actual = tree["priceGroup"]["actualPrice"]
    ship   = tree["priceGroup"]["shippingCost"]
    total  = actual + ship
    grade  = health_grade(h["overall_health_score"])
    rating = h["investment_rating"]

    values = [
        code,
        tree["name"],
        tree["classification"],
        actual,
        ship,
        total,
        h["leaf_color_score"],
        h["canopy_density_score"],
        h["disease_signs_score"],
        h["pest_damage_score"],
        h["trunk_bark_score"],
        h["branch_structure_score"],
        h["overall_vigor_score"],
        "Yes" if h["flowers_or_fruit_visible"] else "No",
        h["overall_health_score"],
        rating,
    ]

    for ci, val in enumerate(values, 1):
        cell = ws1.cell(row=row, column=ci, value=val)
        cell.border = thin_border()
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(size=9)
        cell.fill = fill(bg)

        # Score colour-coding (cols 7-13 and 15)
        if ci in (7, 8, 9, 10, 11, 12, 13) and isinstance(val, (int, float)):
            cell.fill = PatternFill("solid", fgColor=score_color(val))
        if ci == 15:
            cell.fill = PatternFill("solid", fgColor=score_color(val))
            cell.font = Font(bold=True, size=9)

        # Rating badge
        if ci == 16:
            r_bg = CLR["HIGH_bg"] if rating == "HIGH" else (CLR["LOW_bg"] if rating == "LOW" else CLR["MEDIUM_bg"])
            r_fg = CLR["HIGH_fg"] if rating == "HIGH" else (CLR["LOW_fg"] if rating == "LOW" else CLR["MEDIUM_fg"])
            cell.fill = PatternFill("solid", fgColor=r_bg)
            cell.font = Font(bold=True, size=9, color=r_fg)

    # Observations col 17
    obs = ws1.cell(row=row, column=17, value=h["observations"])
    obs.font = Font(size=8, italic=True)
    obs.alignment = Alignment(wrap_text=True, vertical="top")
    obs.border = thin_border()
    obs.fill = fill(bg)
    ws1.row_dimensions[row].height = 52

# Freeze panes
ws1.freeze_panes = "A4"

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 – TOP INVESTMENT RECOMMENDATIONS
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Top Investment Picks")

ws2.merge_cells("A1:L1")
ws2["A1"] = "TOP INVESTMENT RECOMMENDATIONS – RANKED BY HEALTH SCORE"
ws2["A1"].font = Font(bold=True, size=13, color="FFFFFF")
ws2["A1"].fill = fill("276221")
ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 28

ws2.merge_cells("A2:L2")
ws2["A2"] = "Trees sorted by Overall Health Score (descending) · Investment Rating = HIGH means score ≥ 7.5"
ws2["A2"].font = Font(italic=True, size=9, color="FFFFFF")
ws2["A2"].fill = fill("375623")
ws2["A2"].alignment = Alignment(horizontal="center")
ws2.row_dimensions[2].height = 16

rec_headers = ["Rank", "Tree Code", "Tree Name", "Class.", "Total Cost\n(INR)",
               "Health\nScore", "Health\nGrade", "Investment\nRating",
               "Flowers/\nFruit", "Leaf\nColor", "Canopy\nDensity",
               "Key Observations"]
rec_widths  = [6, 18, 22, 10, 13, 10, 12, 14, 10, 10, 12, 60]

for ci, (h, w) in enumerate(zip(rec_headers, rec_widths), 1):
    cell = ws2.cell(row=3, column=ci, value=h)
    cell.font = Font(bold=True, size=9, color="FFFFFF")
    cell.fill = fill("375623")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws2.column_dimensions[get_column_letter(ci)].width = w
ws2.row_dimensions[3].height = 40

sorted_results = sorted(all_results, key=lambda x: x["overall_health_score"], reverse=True)

for ri, h in enumerate(sorted_results):
    row = ri + 4
    code = h["tree_code"]
    tree = api_map.get(code, {})
    bg = CLR["alt_row"] if ri % 2 == 1 else CLR["white"]
    actual = tree.get("priceGroup", {}).get("actualPrice", 0)
    ship   = tree.get("priceGroup", {}).get("shippingCost", 0)
    total  = actual + ship
    rating = h["investment_rating"]
    grade  = health_grade(h["overall_health_score"])

    row_vals = [
        ri + 1,
        code,
        tree.get("name", ""),
        tree.get("classification", ""),
        total,
        h["overall_health_score"],
        grade,
        rating,
        "Yes" if h["flowers_or_fruit_visible"] else "No",
        h["leaf_color_score"],
        h["canopy_density_score"],
        h["observations"],
    ]

    for ci, val in enumerate(row_vals, 1):
        cell = ws2.cell(row=row, column=ci, value=val)
        cell.border = thin_border()
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = Font(size=9)
        cell.fill = fill(bg)

        if ci == 6:  # health score
            cell.fill = PatternFill("solid", fgColor=score_color(val))
            cell.font = Font(bold=True, size=10)
        if ci == 8:  # rating
            r_bg = CLR["HIGH_bg"] if rating == "HIGH" else (CLR["LOW_bg"] if rating == "LOW" else CLR["MEDIUM_bg"])
            r_fg = CLR["HIGH_fg"] if rating == "HIGH" else (CLR["LOW_fg"] if rating == "LOW" else CLR["MEDIUM_fg"])
            cell.fill = PatternFill("solid", fgColor=r_bg)
            cell.font = Font(bold=True, size=9, color=r_fg)
        if ci == 12:
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            cell.font = Font(size=8, italic=True)

    # Rank 1 highlight
    if ri == 0:
        for ci in range(1, 12):
            ws2.cell(row=row, column=ci).fill = fill("C6EFCE")
            ws2.cell(row=row, column=ci).font = Font(bold=True, size=9, color="276221")

    ws2.row_dimensions[row].height = 52

ws2.freeze_panes = "A4"

# Best tree summary box
best = sorted_results[0]
best_tree = api_map.get(best["tree_code"], {})
summary_row = len(sorted_results) + 6
ws2.merge_cells(f"A{summary_row}:L{summary_row}")
ws2[f"A{summary_row}"] = "BEST INVESTMENT PICK"
ws2[f"A{summary_row}"].font = Font(bold=True, size=12, color="FFFFFF")
ws2[f"A{summary_row}"].fill = fill("1F3864")
ws2[f"A{summary_row}"].alignment = Alignment(horizontal="center")
ws2.row_dimensions[summary_row].height = 22

details = [
    ("Tree Code",         best["tree_code"]),
    ("Tree Name",         best_tree.get("name", "")),
    ("Classification",    best_tree.get("classification", "")),
    ("Total Cost (INR)",  best_tree.get("priceGroup", {}).get("actualPrice", 0) + best_tree.get("priceGroup", {}).get("shippingCost", 0)),
    ("Overall Health",    f"{best['overall_health_score']}/10 – {health_grade(best['overall_health_score'])}"),
    ("Flowers/Fruit",     "Yes" if best["flowers_or_fruit_visible"] else "No"),
    ("Why Best?",         best["observations"]),
]
for i, (label, val) in enumerate(details):
    r = summary_row + 1 + i
    lc = ws2.cell(row=r, column=1, value=label)
    lc.font = Font(bold=True, size=9)
    lc.fill = fill(CLR["header_light"])
    lc.border = thin_border()
    ws2.merge_cells(f"B{r}:L{r}")
    vc = ws2.cell(row=r, column=2, value=val)
    vc.font = Font(size=9)
    vc.fill = fill(CLR["white"])
    vc.border = thin_border()
    vc.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.row_dimensions[r].height = 40 if label == "Why Best?" else 18

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 – MANGO HEALTH RESEARCH
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Mango Health Research")

ws3.merge_cells("A1:F1")
ws3["A1"] = "MANGO TREE HEALTH RESEARCH – VISUAL ASSESSMENT FACTORS"
ws3["A1"].font = Font(bold=True, size=13, color="FFFFFF")
ws3["A1"].fill = fill(CLR["research_hdr"])
ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

ws3.merge_cells("A2:F2")
ws3["A2"] = "Compiled from agricultural research: UF/IFAS, Penn State PlantVillage, Frontiers in Microbiology, TNAU, CABI"
ws3["A2"].font = Font(italic=True, size=9, color="FFFFFF")
ws3["A2"].fill = fill("5B2482")
ws3["A2"].alignment = Alignment(horizontal="center")
ws3.row_dimensions[2].height = 16

res_headers = ["#", "Health Factor", "What to Look For", "Healthy Appearance",
               "Unhealthy Signs", "Investment Risk Level"]
res_widths   = [4, 26, 40, 38, 45, 18]
for ci, (h, w) in enumerate(zip(res_headers, res_widths), 1):
    cell = ws3.cell(row=3, column=ci, value=h)
    cell.font = Font(bold=True, size=9, color="FFFFFF")
    cell.fill = fill(CLR["research_hdr"])
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws3.column_dimensions[get_column_letter(ci)].width = w
ws3.row_dimensions[3].height = 30

research_factors = [
    (1,  "Leaf Color & Tone",
     "Overall color uniformity of mature canopy foliage",
     "Deep, uniform glossy green on mature leaves; new flush is reddish-copper (normal)",
     "Yellowing (chlorosis), pale washed-out green (micronutrient deficiency), mosaic patterns (viral), brown scorched edges (fertilizer burn/salt)",
     "HIGH"),
    (2,  "Leaf Texture & Surface",
     "Smoothness, spots, coatings and distortions on leaves",
     "Smooth, firm, turgid leaves with a waxy sheen; veins clearly visible but not distorted",
     "White/grey powdery coating (powdery mildew), dark irregular spots (anthracnose), bronze stippling with webbing (spider mites), pimple-like galls (gall midge), curling/cupping (aphid/leafhopper)",
     "HIGH"),
    (3,  "Canopy Density & Light Penetration",
     "Volume, fullness and structure of leaf canopy from side and above",
     "Balanced dome; dense enough for vigor but not overcrowded; 3–4 well-spaced scaffold branches; terminal shoots visible at perimeter",
     "Sparse/thin canopy (stress/disease), excessively thick interior (light starvation), one-sided canopy (root damage/storm), dead inner branches (borer/dieback)",
     "HIGH"),
    (4,  "Anthracnose (Colletotrichum gloeosporioides)",
     "Dark lesion patterns on leaves, shoots, flowers, and fruit",
     "Leaves and fruit surfaces free of dark, irregular spots or sunken lesions",
     "Black irregular necrotic patches on leaf margins/tips; sunken dark lesions on young fruit; blossom blight (brown-black panicle blight); premature fruit drop; post-harvest black rot",
     "CRITICAL"),
    (5,  "Powdery Mildew (Oidium mangiferae)",
     "White powdery coating on young tissues, especially during flowering",
     "Flowers, young leaves, and young shoots clean and clear",
     "White-grey powdery growth on panicles/young leaves; infected flowers turn brown and drop before fruit set; dark underside lesions; defoliation of tips in severe cases",
     "CRITICAL"),
    (6,  "Sooty Mold & Honeydew Deposits",
     "Black shiny velvety coating on leaf surfaces, branches, and fruit",
     "Leaf surfaces clean, green, and glossy with no black film",
     "Black sooty coating (blocks photosynthesis); sticky honeydew deposits; confirms sap-sucking insects active above; unmarketable fruit",
     "MEDIUM-HIGH"),
    (7,  "Mango Hopper / Leafhopper Damage",
     "Stippling, browning of flower panicles, honeydew residue",
     "Flower panicles are green to cream-colored; no browning or shriveling",
     "Brown dried-out florets on panicles; nymphs/adults visible on tender shoots; sooty mold on leaves (secondary honeydew symptom); yellowing and loss of vigor",
     "HIGH"),
    (8,  "Mealybug & Scale Insect Infestation",
     "Fluffy white waxy masses on shoots/leaves/bark; crusty encrustations on branches",
     "Stems, leaf undersides, and branch crotches clean with no insect colonies",
     "Cottony masses on shoots (mealybugs); grey/brown crusty encrustations on bark (scale); yellowing and leaf drop; sooty mold cascade; stunted new growth",
     "MEDIUM-HIGH"),
    (9,  "Trunk & Bark Condition",
     "Surface integrity of main trunk and primary scaffold branches",
     "Bark intact, firm, relatively smooth (appropriate for age); no active cracking, oozing, or hollow areas; trunk base solid and well-anchored",
     "Circular exit holes (stem borer); gummy yellow-brown exudate (dieback disease/bacterial canker); deep longitudinal cracks; detached/peeling bark with hollow cavities; white fungal fans under loose bark",
     "HIGH"),
    (10, "Branch Structure & Scaffold Integrity",
     "Number, spacing, angle, and condition of primary and secondary branches",
     "3–4 well-spaced scaffold branches; branches radiate outward/upward at balanced angles; no major dead limbs",
     "Dead branches (stag-heading); progressive browning from tips (dieback); crossing/rubbing branches; very few terminal fruiting positions; heavily pruned unhaled stumps; girdling at crotches",
     "HIGH"),
    (11, "Dieback Disease (Lasiodiplodia theobromae)",
     "Progressive tip-to-base browning and dying of branches",
     "New shoots green, flexible, actively growing; no browning of branch tips",
     "Branch tips dry out progressively from tip downward; leaves turn brown and remain attached; gummy exudate from bark; dark discoloration in cut wood",
     "HIGH"),
    (12, "Flower Panicle Development (Seasonal)",
     "Presence, color, density, and condition of flowering structures",
     "Large branched panicles at terminals; flowers cream/white/pale yellow and abundant; 30–80% hermaphrodite flowers for fruit set",
     "Short sparse panicles; white powdery coating (powdery mildew); browning/drying before full bloom (hopper/anthracnose); panicles absent in flowering season (stress)",
     "CRITICAL"),
    (13, "Fruit Development Stage (Seasonal)",
     "Presence and condition of developing fruit on the tree",
     "Firm, uniformly shaped fruit with clean smooth skin; fruit distributed across canopy perimeter; color appropriate to variety and maturity stage",
     "Black sunken spots on skin (anthracnose); discoloration from stem end (stem end rot); misshapen/scarred fruit (insect damage); premature fruit drop; fruit with exit/entry holes (borer/fruit fly)",
     "CRITICAL"),
    (14, "Overall Tree Vigor & Growth Activity",
     "Signs of active current-season growth across the tree",
     "Visible new flush growth at multiple terminals; multiple flushes per year; trunk/scaffold well-developed; tree appears full and actively growing",
     "No new growth in growing season (dormancy stress/root problems); very few growth tips; disproportionately large trunk vs thin canopy; mossy growth on bark (high humidity, disease risk)",
     "HIGH"),
    (15, "Soil & Environment (Contextual)",
     "Ground conditions, drainage signs, competition from weeds/vines",
     "Mulched or clean well-drained soil; no competing vegetation wrapping trunk; moderate moisture retention visible",
     "Heavy vine wrapping on trunk (bark damage/competition); waterlogged or cracked/parched soil; encroaching undergrowth preventing air circulation; extreme slope causing root wash",
     "MEDIUM"),
]

for ri, row_data in enumerate(research_factors):
    row_num = ri + 4
    bg = CLR["research_alt"] if ri % 2 == 1 else CLR["white"]
    risk = row_data[5]
    risk_bg = (CLR["LOW_bg"]    if risk == "CRITICAL"    else
               CLR["MEDIUM_bg"] if risk in ("HIGH", "MEDIUM-HIGH") else
               CLR["HIGH_bg"])
    risk_fg = (CLR["LOW_fg"]    if risk == "CRITICAL"    else
               CLR["MEDIUM_fg"] if risk in ("HIGH", "MEDIUM-HIGH") else
               CLR["HIGH_fg"])

    for ci, val in enumerate(row_data, 1):
        cell = ws3.cell(row=row_num, column=ci, value=val)
        cell.border = thin_border()
        cell.alignment = Alignment(wrap_text=True, vertical="top",
                                   horizontal="center" if ci in (1, 6) else "left")
        cell.font = Font(size=9)
        cell.fill = fill(bg)

        if ci == 2:
            cell.font = Font(bold=True, size=9)
        if ci == 6:
            cell.fill = PatternFill("solid", fgColor=risk_bg)
            cell.font = Font(bold=True, size=9, color=risk_fg)

    ws3.row_dimensions[row_num].height = 70

ws3.freeze_panes = "A4"

# ── 6. SAVE ────────────────────────────────────────────────────────────────────
out = "RentATree_Mango_Health_Analysis.xlsx"
wb.save(out)
print(f"Excel file saved: {out}")

# Quick summary stats
print(f"\nTotal trees analysed: {len(all_results)}")
high  = [r for r in all_results if r["investment_rating"] == "HIGH"]
low   = [r for r in all_results if r["investment_rating"] == "LOW"]
print(f"HIGH investment trees: {len(high)}")
print(f"LOW investment trees:  {len(low)}")
print(f"MEDIUM investment trees: {len(all_results)-len(high)-len(low)}")
print(f"\nTop 5 trees by health score:")
for r in sorted_results[:5]:
    t = api_map.get(r["tree_code"], {})
    total = t.get("priceGroup",{}).get("actualPrice",0) + t.get("priceGroup",{}).get("shippingCost",0)
    print(f"  {r['tree_code']}  score={r['overall_health_score']}  rating={r['investment_rating']}  class={t.get('classification','')}  cost=₹{total}")
