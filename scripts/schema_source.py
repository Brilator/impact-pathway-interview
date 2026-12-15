# Single source of the schema: fields, descriptions, labels, types and value lists.
# Edit this file, then run `python3 scripts/build_refs.py` to regenerate
# references/schema.json, references/schema.md, the field table in README.md
# and assets/impact_pathway_template.xlsx.
SAM = "service_activity_metadata"
R, RU, O = "required", "required if used", "optional"
VERSION = "0.11"
TOP = "file (top level)"

# (block, field, requirement, description, allowed values)
FIELDS = [
    (TOP, 'schema_version', R, 'Version of the schema rules the file follows. Set automatically by the template conversion and by migrate.py; files without it are treated as 0.9.', 'fixed value, currently "0.11"'),
    (SAM, 'title', R, 'Name of the service or activity. This is also used as the title of the impact pathway.', 'free text'),
    (SAM, 'category', R, 'Broad category of the service or activity. A field of its own, chosen first in the entry form; the form then offers only the type values of this category.', 'list of: training, training_material, data_service, software_service, support_and_consulting, community_engagement, coordination_and_policy, other'),
    (SAM, 'type', R, 'Specific type of service or activity within the selected category. Each type has a predefined rhythm (one_off, recurring, or continuous), specified in the value list.', 'see value list, e.g. single_training_course, regular_training_course, repository, working_group'),
    (SAM, 'description', R, 'Short description of what the service or activity provides or does.', 'free text, 1 to 3 sentences'),
    (SAM, 'target_audience', R, 'Who uses the service or takes part in the activity.', 'free text'),
    (SAM, 'id', R, 'Unique identifier of the entry.', 'short text without spaces'),
    (SAM, 'language', R, 'Language the entry is written in.', 'language code, e.g. en, de'),
    (SAM, 'license', O, 'Reuse licence of the entry (not of the service or activity itself).', 'free text, with URL if available, e.g. CC0 1.0 https://creativecommons.org/publicdomain/zero/1.0/deed.de'),
    ('assessment_context', 'infrastructure', O, 'Infrastructure or initiative the service or activity belongs to.', 'free text, e.g. de.NBI, ELIXIR, NFDI consortium'),
    ('assessment_context', 'domain', O, 'Research field in which the service or activity is used.', 'free text'),
    ('assessment_context', 'purpose', O, 'The reason(s) for developing the impact pathway. If several purposes are listed, the first is the main purpose.', 'list of: obtain_funding, legitimize_value, improve_operations, increase_visibility'),
    ('assessment_context', 'timing', O, 'Whether the impact is considered: anticipated before implementation (ex_ante), monitored as it develops (ongoing), or assessed after it has occurred (ex_post).', 'ex_ante, ongoing, ex_post'),
    ('assessment_context', 'key_actors', O, 'Who provides the service or carries out the activity, e.g. teams or roles.', 'list of free text'),
    ('assessment_context', 'stakeholders', O, 'Groups that have an interest in, or may be affected by, the impact of the service or activity.', 'list of: funders, management, scientific_community, national_authorities, regional_authorities, initiators, hosts, public'),
    ('inputs', 'description', R, 'Resources used to provide the service or carry out the activity. Create one entry per resource and include at least one resource.', 'free text'),
    ('inputs', 'kind', R, 'Kind of resource. Partnership here means resources contributed by partners (staff, data, money), not the service type partnership.', 'list of: funding, staff, infrastructure, expertise, partnership, other'),
    ('inputs', 'id', R, 'Identifier of the input.', 'short text, no spaces (e.g. IN-1)'),
    ('inputs', 'contributes_to', O, 'Activity or activities that use this input.', 'list of activity IDs'),
    ('activities', 'description', R, 'What is done to provide the service or carry out the activity; the bridge between inputs and outputs; at least one entry.', 'free text'),
    ('activities', 'indicators', O, 'Indicators of the scale and nature of the activity.', 'list of indicator objects'),
    ('activities', 'evidence', O, 'Evidence that shows the activity took place and at what scale.', 'list of evidence objects'),
    ('activities', 'id', R, 'Identifier of the activity that inputs can refer to.', 'short text, no spaces (e.g. ACT-1)'),
    ('activities', 'contributes_to', O, 'Outputs this activity produces.', 'list of output IDs'),
    ('outputs', 'description', R, 'What the activity/activities directly produce/s; at least one entry.', 'free text'),
    ('outputs', 'output_kinds', R, 'List of one or more kinds of output: does the output change people, create digital artifacts or build relationships? Several kinds can apply to one output.', 'list of at least one: people, artifacts, relationships'),
    ('outputs', 'indicators', O, 'Indicators that measure the output.', 'list of indicator objects'),
    ('outputs', 'evidence', O, 'Evidence that shows the output.', 'list of evidence objects'),
    ('outputs', 'id', R, 'Identifier of the output that activities can refer to.', 'short text, no spaces (e.g. OUT-1)'),
    ('outputs', 'contributes_to', O, 'Outcomes to which this output contributes.', 'list of outcome IDs'),
    ('outcomes', 'description', R, 'What changes for users or partners because of the outputs; at least one entry.', 'free text'),
    ('outcomes', 'change_in', O, 'Where the change shows.', 'list of: knowledge, behavior, practice, policy, collaboration'),
    ('outcomes', 'impact_area', O, 'Which of the nine ELIXIR impact areas (https://doi.org/10.7490/f1000research.1119614.1) the outcome belongs to. Low priority.', 'list of: research_efficiency, bioinformatics_resource_uptake, scientific_legacy, infrastructure_sustainability, relationship_capital, policy_influence, human_capital, public_awareness, equal_opportunity'),
    ('outcomes', 'indicators', O, 'Indicators that measure the outcome.', 'list of indicator objects'),
    ('outcomes', 'evidence', O, 'Evidence that shows the outcome.', 'list of evidence objects'),
    ('outcomes', 'id', R, 'Identifier of the outcome that impacts can refer to.', 'short text, no spaces (e.g. OC-1)'),
    ('outcomes', 'contributes_to', O, 'Impacts this outcome contributes to.', 'list of impact IDs'),
    ('impacts', 'description', R, 'Long-term effect on community, research field or society; at least one entry.', 'free text'),
    ('impacts', 'impact_area', O, 'Which of the nine ELIXIR impact areas (https://doi.org/10.7490/f1000research.1119614.1) the impact belongs to. Low priority.', 'list of: research_efficiency, bioinformatics_resource_uptake, scientific_legacy, infrastructure_sustainability, relationship_capital, policy_influence, human_capital, public_awareness, equal_opportunity'),
    ('impacts', 'timeframe', O, 'When the effect is expected: short = under 1 year, mid = 1 to 3 years, long = over 3 years.', 'short, mid, long'),
    ('impacts', 'indicators', O, 'Indicators that measure the impact.', 'list of indicator objects'),
    ('impacts', 'evidence', O, 'Evidence that shows the impact.', 'list of evidence objects'),
    ('impacts', 'id', R, 'Identifier of the impact.', 'short text, no spaces (e.g. IM-1)'),
    ('indicator (shared)', 'id', RU, 'A unique ID for this indicator in this path. Evidence uses this ID in `indicator_ref` to show which indicator it relates to.', 'short text, no spaces (e.g. OUT-1_ind-1)'),
    ('indicator (shared)', 'name', RU, 'Name of the indicator: exactly one value with one unit. Required in every indicator that is listed.', 'free text'),
    ('indicator (shared)', 'type', RU, 'Whether the indicator is a number or a qualitative statement. Required in every indicator that is listed.', 'quantitative, qualitative'),
    ('indicator (shared)', 'unit', O, 'Unit used to express a quantitative indicator.', 'free text'),
    ('indicator (shared)', 'limitations', O, 'Limitations of the indicator itself, such as what it does not capture or how difficult it is to attribute a change to the service or activity.', 'free text'),
    ('indicator (shared)', 'catalog_ref', O, 'Reference to an existing indicator catalogue.', 'free text or link'),
    ('evidence (shared)', 'indicator_ref', O, 'The indicator or indicators this evidence supplies data for, based on their ID. Only indicators of the same entry. Evidence without indicator_ref is independent and not linked to a specific indicator (e.g. on an entry without indicators).', 'list of indicator IDs'),
    ('evidence (shared)', 'description', RU, 'What the evidence is and what it shows.', 'free text'),
    ('evidence (shared)', 'type', O, 'Kind of evidence. Category that best describes the evidence.', 'list of: narrative, case_study, list_of_examples, testimonial, statistics, survey_result, document'),
    ('evidence (shared)', 'link', O, 'Link to where the evidence can be accessed.', 'link'),
    ('evidence (shared)', 'data_source', O, 'Source from which the evidence data comes.', 'free text'),
    ('evidence (shared)', 'collection_method', O, 'How the data is collected.', 'list of: existing_data, text_mining, survey, interview, case_study, logs, other'),
    ('evidence (shared)', 'availability', O, 'Whether the data already exists or still has to be collected.', 'list of: exists, to_collect'),
    ('evidence (shared)', 'limitations', O, 'Limitations or possible biases in the evidence data, such as self-reporting or a low response rate.', 'free text'),
    ('evidence (shared)', 'effort', O, 'Effort needed to collect the data.', 'list of: low, medium, high'),
]
assert len(FIELDS) == 58

# Parked for discussion during the hackathon week (Q15); not part of the schema, content unchanged.
PARKED = [
    ("reasoning", "assumptions", R, "Conditions that must hold for the chain to work.", "list of free text"),
    ("reasoning", "confidence.level", R, "How solid the chain is overall (C3).", "high, medium, low"),
    ("reasoning", "confidence.rationale", R, "Reason for the confidence level.", "free text, 1 to 2 sentences"),
    ("reasoning", "enabling_factors", O, "Circumstances that helped the effect.", "list of free text"),
    ("reasoning", "confounding_factors", O, "Other influences that could explain the same effect.", "list of free text"),
    ("reasoning", "barriers", O, "Obstacles that slow the effect.", "list of free text"),
    ("reasoning", "claim_type", O, "Whether the effect is claimed as a contribution or as the sole cause.", "contribution, attribution"),
    ("reasoning", "counterfactual_method", O, "How it was checked whether the effect would have happened without the service or activity.", "comparison_group, before_after_trend, expert_judgement, none"),
]
N_ALL = len(FIELDS)
N_REQ = sum(1 for f in FIELDS if f[2] == R)
N_RU = sum(1 for f in FIELDS if f[2] == RU)
N_OPT = N_ALL - N_REQ - N_RU

# category -> list of (type, fixed rhythm)  (Q10, Q11 decided)
TYPES = [
    ("training", [("single_training_course", "one_off"), ("regular_training_course", "recurring"), ("online_course", "continuous")]),
    ("training_material", [("training_materials", "continuous"), ("teaching_material", "continuous"), ("self_learning_material", "continuous"), ("didactic_material", "continuous")]),
    ("data_service", [("repository", "continuous"), ("database", "continuous"), ("data_curation", "continuous")]),
    ("software_service", [("software_tool", "continuous"), ("web_service", "continuous"), ("workflow_platform", "continuous"), ("compute_infrastructure", "continuous")]),
    ("support_and_consulting", [("helpdesk", "continuous"), ("rdm_consulting", "continuous")]),
    ("community_engagement", [("working_group", "recurring"), ("community_event", "one_off"), ("network", "continuous"), ("partnership", "continuous")]),
    ("coordination_and_policy", [("coordination", "continuous"), ("policy_engagement", "continuous"), ("project", "one_off")]),
    ("other", [("other", "not fixed")]),
]
# One-line description per type, shown in the template (sheet Lists), schema.json and the skill.
TYPE_DESC = {
    "single_training_course": "A course held once, e.g. a workshop or a one-off summer school.",
    "regular_training_course": "A course repeated on a schedule, e.g. every semester or twice a year.",
    "online_course": "A structured course delivered online for self-paced learning, with modules and enrolment or support (an activity, not material).",
    "training_materials": "A general category for mixed teaching materials or materials that do not fit into any of the more specific categories.",
    "teaching_material": "Material trainers use to run a course: e.g. slides with speaker notes, scripts, worksheets, exercises.",
    "didactic_material": "Concepts for teaching rather than content: learning objectives, lesson plans, modular course frameworks.",
    "self_learning_material": "Material learners work through alone, without a course around it: tutorials, screencasts, guides.",
    "repository": "A service that stores and publishes research data, usually with persistent identifiers.",
    "database": "A curated collection of data that users query or browse, e.g. a knowledge base or reference database.",
    "data_curation": "Checking, cleaning, annotating or enriching data, as a service or recurring task.",
    "software_tool": "Software users install or run themselves, e.g. a library, desktop tool or command-line tool.",
    "web_service": "Software offered online for users to work with, e.g. a portal, web application or API.",
    "workflow_platform": "A platform for building and running analysis workflows, e.g. Galaxy or a workflow system.",
    "compute_infrastructure": "Computing or storage capacity offered to users, e.g. a cluster or cloud.",
    "helpdesk": "Answering user questions and support requests, e.g. by ticket, chat or email.",
    "rdm_consulting": "Advice on research data management for projects or groups, e.g. help with data management plans.",
    "working_group": "A group that meets regularly to work on a shared topic, e.g. a standards group.",
    "community_event": "An event held once for a community, e.g. a conference, hackathon or meetup.",
    "network": "An open, lasting network of many people or institutions that exchange and cooperate without a formal agreement between all members.",
    "partnership": "A formal, lasting cooperation between a few named institutions or initiatives, usually based on an agreement. Not the same as the input kind partnership.",
    "coordination": "Organising and steering work across groups or institutions, e.g. a coordination office.",
    "policy_engagement": "Developing, adopting or influencing policies, e.g. a research data policy.",
    "project": "A time-limited project with its own goals, funding and end date.",
    "other": "Anything that fits none of the types above; describe it in the description field.",
}
assert set(TYPE_DESC) == {t for _, l in TYPES for t, _ in l}
# One-line description per value of the other lists, shown as hints when the skill offers a choice.
VALUE_DESC = {
 "category": {"training": "Courses and other teaching events", "training_material": "Material for teaching or self-study",
   "data_service": "Services that store, curate or provide data", "software_service": "Software, web services, platforms and compute",
   "support_and_consulting": "Helpdesks and advice on research data management", "community_engagement": "Groups, events, networks and partnerships of a community",
   "coordination_and_policy": "Coordination, projects and work on policies", "other": "Fits none of the categories above"},
 "input_kind": {"funding": "Money, e.g. a grant or budget", "staff": "Working time of people", "infrastructure": "Servers, rooms, software, equipment",
   "expertise": "Know-how that people bring in", "partnership": "Resources contributed by partners (staff, data, money)", "other": "Any other resource"},
 "output_kinds": {"people": "People trained, informed or supported", "artifacts": "Things produced: data, software, documents, materials",
   "relationships": "Contacts, collaborations, networks formed"},
 "change_in": {"knowledge": "People know or understand something new", "behavior": "People act differently in a single situation",
   "practice": "People work differently on a regular basis", "policy": "Rules, guidelines or standards change", "collaboration": "People or institutions work together (more)"},
 "impact_area": {"research_efficiency": "Research becomes faster or cheaper", "bioinformatics_resource_uptake": "Bioinformatics resources are used more",
   "scientific_legacy": "Data and results stay available and reusable", "infrastructure_sustainability": "Infrastructures last and are better integrated",
   "relationship_capital": "Stronger networks and trust between people and institutions", "policy_influence": "Policies and funder requirements are shaped",
   "human_capital": "People gain skills and careers", "public_awareness": "The public knows more about the topic", "equal_opportunity": "Fairer access and participation"},
 "timeframe": {"short": "Expected within 1 year", "mid": "Expected in 1 to 3 years", "long": "Expected after more than 3 years"},
 "purpose": {"obtain_funding": "Support a funding application", "legitimize_value": "Show funders or management the value",
   "improve_operations": "Improve how the service or activity is run", "increase_visibility": "Make the service or activity better known"},
 "timing": {"ex_ante": "Before the service or activity starts (planning)", "ongoing": "While it is running", "ex_post": "After it has ended or a phase is complete"},
 "stakeholders": {"funders": "Those who pay for it", "management": "Leadership of the institution or infrastructure", "scientific_community": "Researchers in the field",
   "national_authorities": "Ministries and national agencies", "regional_authorities": "State or regional government", "initiators": "Those who started the service or activity",
   "hosts": "The institution that runs or houses it", "public": "The general public"},
 "indicator_type": {"quantitative": "A number (count, share, amount)", "qualitative": "A description, statement or example"},
 "collection_method": {"existing_data": "Data that is already there (records, lists, databases)", "text_mining": "Searching texts, e.g. publications for citations",
   "survey": "Questionnaire", "interview": "Talking to people", "case_study": "In-depth look at single cases", "logs": "Automatic logs or usage statistics", "other": "Any other method"},
 "availability": {"exists": "The data is already collected", "to_collect": "The data still has to be collected"},
 "effort": {"low": "A few hours", "medium": "A few days", "high": "Weeks or ongoing work"},
 "evidence_type": {"narrative": "A written account", "case_study": "An in-depth description of single cases", "list_of_examples": "A list of concrete examples",
   "testimonial": "Statements or quotes of people", "statistics": "Numbers from records or logs", "survey_result": "Results of a survey", "document": "A document such as a report, policy or minutes"},
}
TYPE_ROWS = [(c, ", ".join(f"{ty} ({rh})" for ty, rh in lst)) for c, lst in TYPES]

CHANGES = [
    "<b>Version 0.11 (draft).</b> Indicators and evidence are linked: evidence can name the indicator(s) it supplies data for in <b>indicator_ref</b> (optional; only indicator ids of the same entry). In the template, indicator rows in Indicator details get an id column and evidence rows an indicator_ref column. Indicators get a required <b>id</b>. <b>data_source, collection_method, availability, effort</b> move from the indicator to the evidence; <b>limitations</b> is on both (weaknesses of the indicator, and of the data). An indicator has id, name, type, unit, limitations, catalog_ref.",
    "Type <b>selflearning_material</b> renamed to <b>self_learning_material</b>; sharper descriptions for <b>partnership</b> (type), <b>network</b> and <b>inputs.kind</b> partnership.",
    "Every <b>type</b> value has a one-line description (sheet Lists in the template, schema.json, the skill), so similar types such as the four material types can be told apart.",
    "<b>Version 0.10.</b> New required top-level field <b>schema_version</b>; files without it follow the 0.9 rules and can be lifted with migrate.py. Breaking changes since 0.9: ids required on every pathway entry (inputs.id new) and training_materials moved from category training to training_material.",
    "Category <b>community_engagement</b> gains the type <b>partnership</b> (continuous).",
    "<b>id</b> is now required on every entry of inputs (new field), activities, outputs, outcomes and impacts, so that every <b>contributes_to</b> link has a target. In the row template the ids are generated by the conversion.",
    "New category <b>training_material</b> with four types: <b>training_materials</b> (moved from training), <b>teaching_material</b>, <b>self_learning_material</b> and <b>didactic_material</b> (all continuous).",
    "<b>impacts.timeframe</b> is a fixed list: short (under 1 year), mid (1 to 3 years), long (over 3 years); free text is no longer allowed.",
    "First level has two blocks: <b>service_activity_metadata</b> (former meta and service) and <b>assessment_context</b> (former context and assessment). The name covers both classic services such as databases or web portals and practical activities such as training courses.",
    "meta.title and service.name merged into <b>title</b>.",
    "New field <b>category</b>; <b>type</b> and activity_mode merged into <b>type</b>, whose values combine kind and rhythm (e.g. regular_training_course).",
    "The whole chain is required: at least one <b>input</b> (with description and kind), activity, <b>output</b> (with description and output_kinds), outcome and impact.",
    "The tiers core, rec and ext were dropped. Every field is now required, required if used, or optional; former extended fields are optional.",
    "<b>indicator.type</b> is required whenever an indicator is listed, like indicator.name.",
    "<b>stakeholders</b> holds only the group; the interest is covered by purpose.",
    "Removed: status, version, references, related_pathways, origin, initiative_level, problem, solution, duration_or_frequency, beneficiaries, impact_story, contributed_by, impacts.sdg, impacts.contributes_to, indicator.category.",
    "New in v0.6: the <b>reasoning block is parked</b>. It is taken out of the schema with its content unchanged and will be discussed during the hackathon week (Q15). Hypothesis C3 has no field for now.",
    "New in v0.6: <b>category</b> is a field of its own and is chosen first in the form; <b>type</b> must belong to it (Q10).",
    "New in v0.6: every <b>type</b> value has a <b>fixed rhythm</b>, one_off, recurring or continuous, set in the value list (Q11).",
    "New in v0.6: <b>impact_area</b> on outcomes and impacts stays optional and is marked low priority (Q5).",
    "New in v0.7: <b>outcomes.timeframe</b>, <b>impacts.level</b> and <b>indicator.target</b> removed as not needed. Only impacts keep a timeframe.",
    "New in v0.8: <b>indicators and evidence are optional</b> on activities, outputs, outcomes and impacts (Q14 revised, Q16); <b>activities.evidence</b> added. Inputs have neither. indicator.name and indicator.type are required whenever an indicator is listed.",
    "New in v0.9: <b>inputs.contributes_to</b> and <b>activities.contributes_to</b> added, so every stage links to the next by contributes_to and the ids of the next stage.",
    "Decided in v0.9: <b>purpose</b> is a list; the first entry is the main purpose (Q12).",
    "Renamed in v0.9: <b>output_kind</b> is now <b>output_kinds</b>, a list of at least one kind.",
]

OPEN_Q = [
    ("Q6", "Extra fields per type of service or activity (e.g. duration and format for a course)?", "now · later, after more examples · no"),
]

PARKED_Q = [
    ("Q15", "Does the schema need a reasoning block at all?", "yes · only assumptions · no"),
    ("Q3", "If yes: one block for the whole chain, or attached to the transitions?", "one block · per transition · both: overall value plus the two critical transitions"),
    ("Q2", "If yes: should confidence.level get a value “not assessed” so that nobody has to guess?", "yes · no"),
    ("Q4", "If yes: one field external_factors instead of enabling and confounding factors?", "one field · two fields · none"),
]

DECIDED_Q = [
    ("Q1", "Which tier becomes the base version?", "No longer needed: the tiers were dropped in favour of required and optional."),
    ("Q5", "On which level should impact_area appear?", "On outcomes and impacts, optional, low priority."),
    ("Q7", "Short form for indicators in the entry form?", "No short form."),
    ("Q8", "Language of the allowed values in the form", "English only."),
    ("Q9", "Format of the final schema", "JSON Schema directly, without LinkML."),
    ("Q10", "Is category entered or derived from type?", "A field of its own, chosen first in the form; type must belong to it."),
    ("Q11", "Does every type value get a fixed rhythm?", "Yes, as a fixed mapping in the value list."),
    ("Q12", "May purpose hold several values?", "Yes, a list; the first entry is the main purpose."),
    ("Q13", "How optional fields appear in the form", "All optional fields are shown in the same way, no collapsible section."),
    ("Q14", "Must every stage of the chain have at least one indicator?", "No (revised): activities, outputs, outcomes and impacts may have indicators, all optional; inputs have none."),
    ("Q16", "Is evidence required?", "No: activities, outputs, outcomes and impacts may have evidence, all optional."),
    ("Q17", "Values of impacts.timeframe", "Fixed list without free text: short = under 1 year, mid = 1 to 3 years, long = over 3 years."),
]

EX = [
    (SAM + ".title", "Course on RDM basics", "Research data repository", "Group on metadata standards"),
    (SAM + ".category", "training", "data_service", "community_engagement"),
    (SAM + ".type", "regular_training_course (recurring)", "repository (continuous)", "working_group (recurring)"),
    (SAM + ".description", "One-day course on data management plans, FAIR principles, metadata and repositories", "Archive that stores datasets with DOIs and rich metadata", "Group develops a shared metadata standard"),
    (SAM + ".target_audience", "Early-career researchers in the life sciences", "Researchers who publish and reuse data", "Data managers from several consortia"),
    (SAM + ".id", "training-rdm-basics", "repository-fair-research-data", "community-metadata-standards"),
    (SAM + ".language", "de", "de", "de"),
    (SAM + ".license", "CC-BY-4.0", "CC-BY-4.0", "CC-BY-4.0"),
    ("assessment_context.infrastructure", "regional RDM initiative", "national data infrastructure", "several NFDI consortia"),
    ("assessment_context.domain", "life sciences", "life sciences", "life sciences"),
    ("assessment_context.purpose", "improve_operations", "legitimize_value", "increase_visibility"),
    ("inputs.description", "Trainer time, two person-days per run", "Servers and storage", "Coordination time"),
    ("inputs.kind", "staff", "infrastructure", "staff"),
    ("activities.description", "Run the course twice a year, maintain the materials", "Operate the repository, support depositors", "Facilitate the group, organise monthly meetings"),
    ("activities.indicators", "Course runs per year, teaching hours", "Availability, support requests per month", "Meetings per year, active members"),
    ("activities.evidence", "Course calendar, course page in TeSS", "Monitoring report, extract from the ticket system", "Meeting minutes, member list"),
    ("outputs.description", "People trained; materials and plan template published openly", "Datasets deposited with a DOI", "Shared consensus; draft standard"),
    ("outputs.output_kinds", "people, artifacts", "artifacts", "relationships, artifacts"),
    ("outputs.indicators", "Participants per run, material downloads", "Number of datasets with a DOI, storage volume", "Participants per meeting, status of the draft"),
    ("outputs.evidence", "Attendance lists, feedback forms", "Repository database, monitoring", "Minutes, draft versions"),
    ("outcomes.description", "Participants write data management plans for their projects", "Researchers download and reuse the datasets", "Institutions adopt the standard"),
    ("outcomes.change_in", "practice", "practice", "practice"),
    ("outcomes.impact_area", "human_capital", "bioinformatics_resource_uptake", "relationship_capital"),
    ("outcomes.indicators", "Share of participants with a plan after 6 months", "Users who download, references to DOIs", "Number of adopting institutions"),
    ("outcomes.evidence", "Follow-up survey, example plans", "Download logs, citation tracking", "Survey, implementation reports"),
    ("impacts.description", "Data in participants’ groups better documented and easier to reuse", "Time saved because data does not have to be generated again", "Consortia exchange data more easily"),
    ("impacts.impact_area", "research_efficiency", "research_efficiency", "relationship_capital"),
    ("impacts.timeframe", "long", "long", "long"),
    ("impacts.indicators", "Reuse requests", "Estimated person-days saved per reused dataset", "Joint projects"),
    ("impacts.evidence", "Repository audit, case studies", "Case studies, user survey", "Project reports, interviews"),
    ("indicator.id", "ind-1", "ind-1", "ind-1"),
    ("indicator.name (outcome)", "Participants with a data management plan", "Users who download", "Adopting institutions"),
    ("indicator.type", "quantitative", "quantitative", "quantitative"),
    ("indicator.unit", "percent", "persons per year", "count"),
    ("evidence.type", "survey_result", "statistics", "document"),
    ("evidence.description", "Follow-up survey after 6 months, three example plans", "Logs and citations over 12 months", "Implementation reports of the institutions"),
    ("evidence.indicator_ref", "[ind-1]", "[ind-1]", "[ind-1]"),
    ("evidence.data_source", "follow-up survey", "download logs", "survey of members"),
    ("evidence.collection_method", "survey", "logs", "survey"),
]

EX_PARKED = [
    ("reasoning.assumptions", "Participants have a project where a plan is useful", "Datasets are clearly described and findable", "Institutions have capacity to implement the standard"),
    ("reasoning.confidence.level", "medium", "medium", "low"),
    ("reasoning.confidence.rationale", "The survey shows behaviour, not whether the course caused it", "Usage is measurable, time saved only estimated", "Adoption is hard to attribute to the group"),
]


def yaml_text():
    groups, order = {}, []
    for b, f, r, d, v in FIELDS:
        if b not in groups:
            groups[b] = []; order.append(b)
        groups[b].append((f, r, d, v))
    pathway = ["inputs", "activities", "outputs", "outcomes", "impacts"]
    out = [f"# Impact Pathway: schema working state (draft v{VERSION}, not final)",
           f"# {N_ALL} fields: {N_REQ} required, {N_RU} required if used, {N_OPT} optional.",
           "# The final schema will be implemented as JSON Schema; this YAML is a readable overview.",
           "#",
           "# Each field: \"requirement | allowed values or type | description\"",
           "# Requirement: required, required if used (when the parent part exists), optional.",
           "# Allowed values are English only. (C1), (C2) mark the fields tied to the working hypotheses.",
           "# The reasoning block (C3) is parked for discussion at the hackathon and is not part of this draft.",
           ""]

    def line(f, r, d, v, ind):
        return f'{" " * ind}{f}: "{r} | {v} | {d}"'

    out.append(f'schema_version: "required | fixed value \\"{VERSION}\\" | Version of the schema rules the file follows; files without it are treated as 0.9."')
    out.append("")
    out.append(f"{SAM}:")
    for x in groups[SAM]:
        if x[0] == "id":
            out.append("  # About this entry (describes the record, not the service or activity itself)")
        out.append(line(*x, 2))
    out.append("")
    out.append("assessment_context:")
    out += [line(*x, 2) for x in groups["assessment_context"]]
    out.append("")
    out.append("pathway:")
    for p in pathway:
        out.append(f"  {p}:                         # list, required, at least one entry")
        for x in groups[p]:
            l = line(*x, 4)
            out.append(l)
        out.append("")
    for b, k in (("indicator (shared)", "indicator"), ("evidence (shared)", "evidence")):
        out.append(f"{k}:                        # shared object")
        out += [line(*x, 2) for x in groups[b]]
        out.append("")
    out += ["# Value list for type, grouped by category, with the fixed rhythm of each type (Q10, Q11).",
            "# type must belong to the chosen category; the rhythm is not entered.",
            "type_values:"]
    for c, lst in TYPES:
        out.append(f"  {c}:")
        out += [f"    {ty}: {rh.replace(' ', '_')}    # {TYPE_DESC[ty]}" for ty, rh in lst]
    out += ["",
            "# impact_area vocabulary (ELIXIR impact areas):",
            "#   research_efficiency | bioinformatics_resource_uptake | scientific_legacy |",
            "#   infrastructure_sustainability | relationship_capital | policy_influence |",
            "#   human_capital | public_awareness | equal_opportunity",
            "#",
            "# PARKED, not part of the schema: reasoning block, to be discussed during the week (" + ", ".join(q[0] for q in PARKED_Q) + ").",
            "# Content kept unchanged for that discussion:"]
    for b, f, r, d, v in PARKED:
        out.append(f'#   reasoning.{f}: "{r} | {v} | {d}"')
    out += ["#", "# Open questions that may still change this file: " + ", ".join(q[0] for q in OPEN_Q) + "."]
    return "\n".join(out) + "\n"



# Display labels for user interfaces (e.g. the Impact Pathway Editor).
# Default: field name with spaces and a capital first letter; overrides by (block, field) or by field.
LABEL_OVERRIDES = {
    'id': 'ID',
    'schema_version': 'Schema Version',
    'indicator_ref': 'Data for Indicators',
    'catalog_ref': 'Catalogue Reference',
    ('indicator (shared)', 'limitations'): 'Limitations of the Indicator',
    ('evidence (shared)', 'limitations'): 'Limitations of the Evidence',
    'key_actors': 'Key Actors',
    'target_audience': 'Target Audience',
    'output_kinds': 'Output Kinds',
    'impact_area': 'Impact Area',
    'data_source': 'Data Source',
    'collection_method': 'Collection Method',
}
def field_label(block, field):
    return LABEL_OVERRIDES.get((block, field)) or LABEL_OVERRIDES.get(field) or field.replace('_', ' ').capitalize()
