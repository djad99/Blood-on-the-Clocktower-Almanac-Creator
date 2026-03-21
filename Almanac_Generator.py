import json

import docx
from docx.shared import Inches, RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.enum.section import WD_SECTION

from docx.oxml.shared import OxmlElement
from docx.oxml.ns import qn

WNS_COLS_NUM = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num"

file_name = ""

characters = []
jinx_list = []

script_file = ""
master_almanac_filename = "almanac.json"
master_almanac = json.load(open(master_almanac_filename, "r"))
sao_order_filename = "SAO.json"
sao_order = json.load(open(sao_order_filename, "r"))
jinxes_filename = "jinx.json"
jinxes = json.load(open(jinxes_filename, "r"))

def init_characters():
    global master_almanac

    for i in master_almanac["characters"]:
        characters.append(i)


# Copied and pasted from https://github.com/python-openxml/python-docx/issues/105#issuecomment-442786431
def add_horizontal_line(paragraph):
    p = paragraph._p  # p is the <w:p> XML element
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    pPr.insert_element_before(pBdr,
                              'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
                              'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
                              'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
                              'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
                              'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
                              'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr',
                              'w:pPrChange'
                              )
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'auto')
    pBdr.append(bottom)


def add_characters(doc, is_script_almanac):

    # Cover page is needed if it's in TOMD order
    if is_script_almanac:
        title = "Townsfolk"
        image_path = "Images/Extra_Images/Generic_townsfolk.png"
        cover_page(doc, title, image_path)
    # This creates 2 columns -- seems api support is not coming outside of this
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    section._sectPr.xpath("./w:cols")[0].set(WNS_COLS_NUM, "2")

    first_character = True
    count = 0
    is_even = True
    cached_type = "Townsfolk"
    for character in characters:
        character_information = master_almanac["characters"][character]
        character_color = RGBColor(0x06, 0x63, 0xB9)
        if character_information[8]["alignment"] == "Evil":
            character_color = RGBColor(0x9B, 0x00, 0x00)
        elif character_information[10]["type"] == "Traveller":
            character_color = RGBColor(0x9B, 0x00, 0x9B)
        elif character_information[10]["type"] == "Fabled":
            character_color = RGBColor(0xEA, 0xBC, 0x00)
        elif character_information[10]["type"] == "Loric":
            character_color = RGBColor(0x34, 0x55, 0x00)

        # If creating a script almanac, the character type changes, and there's an uneven amount of characters
        # in a section, make a column break
        if character_information[10]["type"] != cached_type and is_script_almanac:
            if not is_even:
                dummy_paragraph = doc.add_paragraph()
                dummy_paragraph_run = dummy_paragraph.add_run()
                dummy_paragraph_run.add_break(WD_BREAK.COLUMN)
                is_even = True
            # Cover page is needed if it's in TOMD order
            title = ""
            image_path = "Images/Extra_Images/Generic_"
            if (character_information[10]["type"] == "Outsider"):
                title = "Outsiders"
                image_path += "outsider"
            elif (character_information[10]["type"] == "Minion"):
                title = "Minions"
                image_path += "minion"
            elif (character_information[10]["type"] == "Demon"):
                title = "Demons"
                image_path += "demon"
            elif (character_information[10]["type"] == "Traveller"):
                title = "Travellers"
                image_path += "traveller"
            elif (character_information[10]["type"] == "Fabled"):
                title = "Fabled"
                image_path += "fabled"
            elif (character_information[10]["type"] == "Loric"):
                title = "Loric"
                image_path += "loric"
            image_path += ".png"
            cover_page(doc, title, image_path)

            # This creates 2 columns -- seems api support is not coming outside of this
            section = doc.add_section(WD_SECTION.NEW_PAGE)
            section.top_margin = Inches(0.5)
            section.bottom_margin = Inches(0.5)
            section.left_margin = Inches(0.5)
            section.right_margin = Inches(0.5)
            section._sectPr.xpath("./w:cols")[0].set(WNS_COLS_NUM, "2")

            first_character = True
        elif not first_character:
            dummy_paragraph = doc.add_paragraph()
            dummy_paragraph_run = dummy_paragraph.add_run()
            dummy_paragraph_run.add_break(WD_BREAK.COLUMN)

        image_file_path = "Images/Official Characters/"

        # Add a centered picture with height of 1 inch
        if not first_character:
            picture_run = doc.paragraphs[-1].add_run()
            picture_run.add_picture(image_file_path+character_information[9]["image_file_name"], height=Inches(1))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            first_character = False
            doc.add_picture(image_file_path+character_information[9]["image_file_name"], height=Inches(1))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

        character_name = doc.add_paragraph()
        character_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
        character_name_runner = character_name.add_run(character_information[0]["name"])
        character_name_runner.bold = True
        character_name_runner.font.size = Pt(22)
        character_name_runner.font.name = "Dumbledor 1"
        character_name_runner.font.color.rgb = character_color
        character_name.line_spacing_rule = WD_LINE_SPACING.SINGLE

        character_ability_runner = character_name.add_run("\n"+character_information[1]["ability"])
        character_ability_runner.font.size = Pt(9)
        character_ability_runner.font.name = "Franklin Gothic Book"
        character_ability_runner.font.color.rgb = character_color

        add_horizontal_line(character_name)

        character_quote = doc.add_paragraph()
        character_quote.paragraph_format.line_spacing = 1
        character_quote.alignment = WD_ALIGN_PARAGRAPH.CENTER
        character_quote_runner = character_quote.add_run('"' + character_information[2]["quote"] + '"')
        character_quote_runner.italic = True
        character_quote_runner.font.size = Pt(9)
        character_quote_runner.font.name = "Trade Gothic LT Std"
        character_quote_runner.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

        character_summary = doc.add_paragraph()
        character_summary.paragraph_format.line_spacing = 1
        character_summary_runner = character_summary.add_run(character_information[3]["summary"])
        character_summary_runner.font.size = Pt(9)
        character_summary_runner.font.name = "Franklin Gothic Book"

        bullets = character_information[4]["bullets"]

        for bullet in bullets:
            item = doc.add_paragraph()
            item.paragraph_format.line_spacing = 1
            item.style = doc.styles['List Bullet 2']
            item_runner = item.add_run(bullet)
            item_runner.font.size = Pt(9)
            item_runner.font.name = "Franklin Gothic Book"

        examples_header = doc.add_paragraph()
        examples_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        examples_head_run = examples_header.add_run("EXAMPLES")
        examples_head_run.font.size = Pt(12)
        examples_head_run.bold = True
        examples_head_run.font.name = "Dumbledor 1"
        examples_head_run.font.color.rgb = character_color

        examples = character_information[5]["examples"]

        for example in examples:
            item = doc.add_paragraph()
            item.paragraph_format.line_spacing = 1
            item_runner = item.add_run(example)
            item_runner.font.size = Pt(9)
            item_runner.font.name = "Franklin Gothic Book"

        how_to_run_header = doc.add_paragraph()
        how_to_run_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        how_to_run_head_run = how_to_run_header.add_run("HOW TO RUN")
        how_to_run_head_run.font.size = Pt(12)
        how_to_run_head_run.bold = True
        how_to_run_head_run.font.name = "Dumbledor 1"
        how_to_run_head_run.font.color.rgb = character_color

        how_to_run_paragraphs = character_information[6]["how-to-run"]
        for paragraph in how_to_run_paragraphs:
            how_to_run = doc.add_paragraph()
            how_to_run.paragraph_format.line_spacing = 1
            how_to_run_run = how_to_run.add_run(paragraph)
            how_to_run_run.font.size = Pt(9)
            how_to_run_run.font.name = "Franklin Gothic Book"

        boxes = character_information[7]["boxes"]
        if len(boxes) > 0:
            extra_info = doc.add_paragraph()
            extra_info.paragraph_format.line_spacing = 1
            # Shading the boxes
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), 'D3D3D3')
            extra_info.paragraph_format.element.get_or_add_pPr()
            extra_info.paragraph_format.element.pPr.append(shd)

            box_count = 1
            for box in boxes:
                if box_count < len(boxes):
                    extra_info_run = extra_info.add_run(box + "\n")
                else:
                    extra_info_run = extra_info.add_run(box)
                box_count += 1
                extra_info_run.font.size = Pt(9)
                extra_info_run.font.italic = True
                extra_info_run.font.name = "Franklin Gothic Book"

        count += 1
        is_even = not is_even
        cached_type = character_information[10]["type"]

    return doc

def cover_page(doc, title, image_path):
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    section._sectPr.xpath("./w:cols")[0].set(WNS_COLS_NUM, "1")

    cover_paragraph = doc.add_paragraph()
    cover_paragraph_run = cover_paragraph.add_run("\n\n\n\n" + title)
    cover_paragraph_run.font.size = Pt(30)
    cover_paragraph_run.font.name = "Dumbledor 1"
    cover_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_picture(image_path, height=Inches(3))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    return doc

def add_jinxes(doc):
    if not jinx_exists():
        return doc

    # Add the Djinn symbol
    title = "JINXES"
    doc = cover_page(doc, title, "Images/Official Characters/Icon_djinn.png")

    # Add the jinxes
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    section._sectPr.xpath("./w:cols")[0].set(WNS_COLS_NUM, "1")

    for jinx in jinx_list:
        paragraph = doc.add_paragraph()
        jinx_char_1 = jinx["character_1"]
        jinx_char_2 = jinx["character_2"]
        run_1 = paragraph.add_run(master_almanac["characters"][jinx_char_1][0]["name"])
        if master_almanac["characters"][jinx_char_1][8]["alignment"] == "Good":
            run_1.font.color.rgb = RGBColor(0x06, 0x63, 0xB9)
        elif master_almanac["characters"][jinx_char_1][8]["alignment"] == "Evil":
            run_1.font.color.rgb = RGBColor(0x9B, 0x00, 0x00)
        run_1.font.size = Pt(16)
        run_1.font.name = "Dumbledor 1"
        run_1.bold = True

        divide_run = paragraph.add_run(" / ")
        divide_run.bold = True
        divide_run.font.size = Pt(12)
        divide_run.font.name = "Dumbledor 1"

        run_2 = paragraph.add_run(master_almanac["characters"][jinx_char_2][0]["name"])
        if master_almanac["characters"][jinx_char_2][8]["alignment"] == "Good":
            run_2.font.color.rgb = RGBColor(0x06, 0x63, 0xB9)
        elif master_almanac["characters"][jinx_char_2][8]["alignment"] == "Evil":
            run_2.font.color.rgb = RGBColor(0x9B, 0x00, 0x00)
        run_2.font.size = Pt(16)
        run_2.font.name = "Dumbledor 1"
        run_2.bold = True

        jinx_text_run = paragraph.add_run(": " + jinx["jinx"])
        jinx_text_run.font.size = Pt(12)
        jinx_text_run.font.name = "Franklin Gothic Book"
    return doc


def jinx_exists():
    global characters
    ret = False
    for i in range(len(characters)):
        char_1 = characters[i]
        for j in range(i+1, len(characters)):
            char_2 = characters[j]
            for jinx in jinxes["JINXES"]:
                jinx_char_1 = jinx["character_1"]
                jinx_char_2 = jinx["character_2"]
                if (jinx_char_1 == char_1 and jinx_char_2 == char_2) or (jinx_char_2 == char_1 and jinx_char_1 == char_2):
                    # Found a unique jinx
                    jinx_list.append(jinx)
                    ret = True

    return ret

def tomd_order():
    global characters

    townsfolk = []
    outsiders = []
    minions = []
    demons = []
    travellers = []
    fabled = []
    loric = []

    for character in characters:
        if master_almanac["characters"][character][10]["type"] == "Townsfolk":
            townsfolk.append(character)
        elif master_almanac["characters"][character][10]["type"] == "Outsider":
            outsiders.append(character)
        elif master_almanac["characters"][character][10]["type"] == "Minion":
            minions.append(character)
        elif master_almanac["characters"][character][10]["type"] == "Demon":
            demons.append(character)
        elif master_almanac["characters"][character][10]["type"] == "Traveller":
            travellers.append(character)
        elif master_almanac["characters"][character][10]["type"] == "Fabled":
            fabled.append(character)
        else:
            loric.append(character)

    if "y" in input("Would you like this sorted in Steven Approved Order?").lower():
        townsfolk = sort_characters(townsfolk, "Townsfolk")
        outsiders = sort_characters(outsiders, "Outsiders")
        minions = sort_characters(minions, "Minions")
        demons = sort_characters(demons, "Demons")

    characters = townsfolk
    characters.extend(outsiders)
    characters.extend(minions)
    characters.extend(demons)
    characters.extend(travellers)
    characters.extend(fabled)
    characters.extend(loric)


def filter_characters(script_characters):
    global characters
    characters_appearing = []

    first = True

    for i in script_characters:
        if not first:
            characters_appearing.append(i)
        else:
            first = False

    tmp_list = [value for value in characters_appearing if value in characters]

    # Got all of the characters we need, now to sort them by character type.
    characters = tmp_list
    tomd_order()


def create_master_almanac():
    characters.sort()
    # If creating a master almanac, all characters are in alphabetical order
    doc = docx.Document()

    title = "All Characters Almanac"
    title_page = doc.add_paragraph()
    title_page.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_page_runner = title_page.add_run("\n\n\n\n\n\n\n\n" + title)
    title_page_runner.bold = True
    title_page_runner.font.size = Pt(30)
    title_page_runner.font.name = "Dumbledor 1"

    title_page_credit = title_page.add_run("\nAutogenerated by BOTC Almanac Generator\nAlmanac Generator created by David Gray\nLink to GitHub:")
    title_page_credit.font.size = Pt(16)
    title_page_credit.font.name = "Dumbledor 1"

    doc.add_picture("Images/QR_Code/QR_Code.png", height=Inches(1.5))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()
    
    if 'y' in input("Would you like this sorted in Townsfolk Outsider Minion Demon order (default is full alphabetical): "):
        tomd_order()
        doc = add_characters(doc, True)
    else:
        doc = add_characters(doc, False)

    doc = add_jinxes(doc)

    doc.save("Master Almanac.docx")


def intro_paragraph_page(doc):
    intro_filename = input("Filename for script introduction (leave blank for none): ")
    if intro_filename == "":
        return doc

    intro_file = open("Introductions/"+intro_filename)

    lines = intro_file.readlines()

    for line in lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_run = p.add_run(line)
        p_run.bold = True
        p_run.font.size = Pt(16)
        p_run.font.name = "Dumbledor 1"
    return doc


def sort_characters(character_type_list, character_type):
    global sao_order
    sao_ordered_characters = sao_order[character_type]
    if sao_ordered_characters == []:
        return character_type_list

    tmp_list = [value for value in sao_ordered_characters if value in character_type_list]
    return tmp_list

def create_sub_almanac():
    doc = docx.Document()

    script_file = input("Enter the script's file name: ")
    script_characters = json.load(open("Scripts/" + script_file))

    title = script_characters[0]["name"]
    author = script_characters[0]["author"]

    if title == "":
        title = input("Enter the name of the script: ")
    title_page = doc.add_paragraph()
    title_page.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_page_runner = title_page.add_run("\n\n\n\n\n\n\n\n" + title)
    title_page_runner.bold = True
    title_page_runner.font.size = Pt(30)
    title_page_runner.font.name = "Dumbledor 1"

    if author != "":
        author_credit = title_page.add_run("\nScript by "+author)
        author_credit.font.size = Pt(20)
        author_credit.font.name = "Dumbledor 1"
        author_credit.bold = True

    title_page_credit = title_page.add_run("\n\nAutogenerated by BOTC Almanac Generator\nAlmanac Generator created by David Gray\nLink to GitHub:")
    title_page_credit.font.size = Pt(16)
    title_page_credit.font.name = "Dumbledor 1"

    doc.add_picture("Images/QR_Code/QR_Code.png", height=Inches(1.5))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()

    doc = intro_paragraph_page(doc)

    filter_characters(script_characters)

    doc = add_characters(doc, True)

    doc = add_jinxes(doc)
    doc.save(title+".docx")


def transform_character_name(character_name):
    character_name = character_name.lower()
    character_name = character_name.replace(" ", "")
    character_name = character_name.replace("'", "")
    character_name = character_name.replace("-", "")
    return character_name


def add_character():
    name = input("New Character Name : ")
    ability = input("New Character Ability : ")
    quote = input("New Character Quote : ")
    summary = input("New Character Summary : ")
    bullets = []
    bullet_number = int(input("How many bullet points are there: "))
    for i in range(bullet_number):
        bullets.append(input("Bullet : "))
    examples = []
    example_count = int(input("How many examples are there: "))
    for i in range(example_count):
        examples.append(input("Example : "))
    how_to_run = []
    how_to_run_count = int(input("How many paragraphs in the how to run section are there: "))
    for i in range(how_to_run_count):
        how_to_run.append(input("How to run paragraph : "))
    boxes = []
    box_count = int(input("How many boxes are there: "))
    for i in range(box_count):
        boxes.append(input("Box : "))
    icon_file_path = "Icon_"+transform_character_name(name)+".png"
    type = input("Character type: ")

    alignment = "Good"
    if type == "Minion" or type == "Demon":
        alignment = "Evil"
    elif type == "Traveller":
        alignment = "Both"
    elif type == "Fabled" or type == "Loric":
        alignment = "Storyteller"

    addition = [{
        "name": name.title()
    }, {
        "ability": ability
    }, {
        "quote": quote
    }, {
        "summary": summary
    }, {
        "bullets": bullets
    }, {
        "examples": examples
    }, {
        "how-to-run": how_to_run
    }, {
        "boxes": boxes
    }, {
        "alignment": alignment
    }, {
        "image_file_name": icon_file_path
    }, {
        "type": type
    }
    ]

    master_almanac["characters"].update(
        {transform_character_name(name): addition}
    )

    with open(master_almanac_filename, 'w') as f:
        json.dump(master_almanac, f, indent=4)

    # Return early if there isn't 
    if type == "Traveller" or type == "Fabled" or type == "Loric":
        return

    character_after_sao = ""
    if "y" not in input("Are they first relative to their character type in Steven Approved Order? "):
        character_after_sao = input("What character do they go after in SAO: ")

    # There is a Steven Approved Order
    sao_original = sao_order[type]
    if character_after_sao == "":
        sao_original.insert(0, transform_character_name(name))
    else:
        character_index = sao_order[type].index(transform_character_name(character_after_sao))
        sao_original.insert(character_index+1, transform_character_name(name))

    sao_order[type] = sao_original

    with open(sao_order_filename, 'w') as f:
        json.dump(sao_order, f, indent=4)


def add_jinx():
    char_1 = transform_character_name(input("First Jinxed character : "))
    char_2 = transform_character_name(input("Second Jinxed character : "))

    jinx_text = input("Text of jinx: ")

    jinx = {
            "character_1" : char_1,
            "character_2" : char_2,
            "jinx" : jinx_text
        }

    jinxes["JINXES"].append(jinx)

    with open(jinxes_filename, 'w') as f:
        json.dump(jinxes, f, indent=4)


init_characters()
if "y" in input("Would you like to add a character: ").lower():
    add_character()
elif "y" in input("Would you like to add a Jinx: ").lower():
    add_jinx()
else:
    print("Creating an almanac!")
    if "y" in input("Would you want to create a master almanac: ").lower():
        create_master_almanac()
    else:
        create_sub_almanac()
