# -*- coding: utf-8 -*-
"""
Master Builder for:
Workers in Training Convention 2026 – What to do with a new convert - Track 3
Speaker: Pastor Chris Segun Onayinka, Saints Community Church
Generates:
1. Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).docx (Root)
2. Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).txt (Root)
3. Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).md (Root)
4. Workers in Training Convention Transcript/Raw/Workers in Training Convention 2026 – What to do with a new convert - Track 3_Raw.docx
5. Workers in Training Convention Transcript/Raw/Workers in Training Convention 2026 – What to do with a new convert - Track 3_Raw.txt
"""

import os
import docx
from docx.shared import Inches, Pt, RGBColor

def create_document():
    doc = docx.Document()
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
    return doc

def build_content(doc, txt_lines, md_lines):
    def add_title(text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(text)
        run.font.name = "Lexend"
        run.font.size = Pt(18)
        run.font.bold = True
        run.font.color.rgb = RGBColor(15, 23, 42)
        txt_lines.append(text.upper() + "\n" + "=" * len(text))
        md_lines.append("# " + text)

    def add_meta(text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run(text)
        run.font.name = "Lexend"
        run.font.size = Pt(10)
        run.font.italic = True
        run.font.color.rgb = RGBColor(71, 85, 105)
        txt_lines.append(text + "\n")
        md_lines.append("*" + text + "*")

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = "Lexend"
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = RGBColor(30, 58, 138)
        txt_lines.append("\n" + text.upper() + "\n" + "-" * len(text))
        md_lines.append("## " + text)

    def add_p(text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        run = p.add_run(text)
        run.font.name = "Lexend"
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(30, 41, 59)
        txt_lines.append(text)
        md_lines.append(text)

    def add_ref(ref_text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(ref_text)
        run.font.name = "Lexend"
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.color.rgb = RGBColor(15, 23, 42)
        txt_lines.append("\n" + ref_text)
        md_lines.append("**" + ref_text + "**")

    def add_verse(verse_text):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(verse_text)
        run.font.name = "Lexend"
        run.font.size = Pt(9.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(30, 41, 59)
        txt_lines.append("    " + verse_text)
        md_lines.append("**" + verse_text + "**")

    # Document Header
    add_title("Workers in Training Convention 2026")
    add_meta("Teaching: What to do with a new convert - Track 3 | Speaker: Pastor Chris Segun Onayinka | Ministry: Saints Community Church")

    # Section 1
    add_h1("1. Raising Disciples and the Baptism with the Holy Ghost")
    add_p("Quickly, Matthew 28 and verse 20. Verse 18 says, 'Make disciples of every nation, teaching them to observe all things whatsoever I have commanded you, and lo, I am with you always to the end of the age.'")
    add_p("One important element of raising disciples—and this is not like teaching, I am just making this emphasis because the night sessions are very different—is the baptism with the Holy Ghost.")

    add_ref("Matthew 28:18–20 (KJV)")
    add_verse("[18] And Jesus came and spake unto them, saying, All power is given unto me in heaven and in earth.")
    add_verse("[19] Go ye therefore, and teach all nations, baptizing them in the name of the Father, and of the Son, and of the Holy Ghost:")
    add_verse("[20] Teaching them to observe all things whatsoever I have commanded you: and, lo, I am with you alway, even unto the end of the world. Amen.")

    add_p("Jesus's ministry was preceded by that baptism.")
    add_p("Whether you read Matthew 3, Mark 1:10–11, Luke 3:21–22, or John 1:31–34, you will see the Spirit descend and come on him.")
    add_p("So in Luke 4:18, he says, 'The Spirit of the Lord is upon me, because he hath anointed me to preach.'")
    add_p("A crucial aspect of the ministry of Jesus was the ministry of the Spirit.")

    add_ref("Mark 1:10–11 (KJV)")
    add_verse("[10] And straightway coming up out of the water, he saw the heavens opened, and the Spirit like a dove descending upon him:")
    add_verse("[11] And there came a voice from heaven, saying, Thou art my beloved Son, in whom I am well pleased.")

    add_ref("John 1:32–34 (KJV)")
    add_verse("[32] And John bare record, saying, I saw the Spirit descending from heaven like a dove, and it abode upon him.")
    add_verse("[33] And I knew him not: but he that sent me to baptize with water, the same said unto me, Upon whom thou shalt see the Spirit descending, and remaining on him, the same is he which baptizeth with the Holy Ghost.")
    add_verse("[34] And I saw, and bare record that this is the Son of God.")

    add_ref("Luke 4:18 (KJV)")
    add_verse("[18] The Spirit of the Lord is upon me, because he hath anointed me to preach the gospel to the poor; he hath sent me to heal the brokenhearted, to preach deliverance to the captives, and recovering of sight to the blind, to set at liberty them that are bruised,")

    # Section 2
    add_h1("2. From Eyewitness to Spirit Witness: Revelation and Power")
    add_p("When Jesus rose from the dead, there was a same pattern.")
    add_p("They had seen him after the flesh, so they are witnesses (Acts 1:8; Luke 24:48).")
    add_p("When he rose from the dead, he opened their understanding to see him according to the written word.")
    add_p("In Luke 24:31–32, they said, 'Did not our heart burn within us, while he opened to us the scriptures?' In Luke 24:45, he opened their understanding that they might understand the scriptures.")
    add_p("There was what their eyes could see, which was never sufficient. They required the eyes of the scripture—which is called revelation—to see Jesus.")
    add_p("They had to hear Jesus through the words of the Old Testament. They had to see him through the lenses of the Old Testament, and see his story through the story of the Old Testament.")
    add_p("They moved from the eyewitness to the Spirit witness, which is the revelation knowledge of the Old Testament.")
    add_p("It didn't stop there. He told them in Luke 24:49: 'Behold, I send the promise of my Father upon you: but tarry ye in the city of Jerusalem, until ye be endued with power from on high.'")

    add_ref("Luke 24:45–49 (KJV)")
    add_verse("[45] Then opened he their understanding, that they might understand the scriptures,")
    add_verse("[46] And said unto them, Thus it is written, and thus it behoved Christ to suffer, and to rise from the dead the third day:")
    add_verse("[47] And that repentance and remission of sins should be preached in his name among all nations, beginning at Jerusalem.")
    add_verse("[48] And ye are witnesses of these things.")
    add_verse("[49] And, behold, I send the promise of my Father upon you: but tarry ye in the city of Jerusalem, until ye be endued with power from on high.")

    add_p("In other words, they had the word revealed, coupled with the manifestation of the Spirit.")
    add_p("In salvation, the word is revealed to someone whose heart is opened to the gospel.")
    add_p("As 2 Corinthians 4:3–6 says, if our gospel be hid, it is hid to them that are lost, whose minds the god of this world hath blinded; but God commanded the light to shine out of darkness in our hearts. That is revelation.")

    add_ref("2 Corinthians 4:3–6 (KJV)")
    add_verse("[3] But if our gospel be hid, it is hid to them that are lost:")
    add_verse("[4] In whom the god of this world hath blinded the minds of them which believe not, lest the light of the glorious gospel of Christ, who is the image of God, should shine unto them.")
    add_verse("[5] For we preach not ourselves, but Christ Jesus the Lord; and ourselves your servants for Jesus' sake.")
    add_verse("[6] For God, who commanded the light to shine out of darkness, hath shined in our hearts, to give the light of the knowledge of the glory of God in the face of Jesus Christ.")

    add_p("Afterwards, he asked them to wait for the outpouring of the Spirit, otherwise called the baptism with the Spirit.")
    add_p("Look at the sequence of Jesus as well: in Luke 2:46–47, he sits down with the doctors of the law and learns the word. Then in Luke 3, the next chapter, he is baptized with the Spirit.")
    add_p("Whether the Holy Ghost came on him at the baptism or before it is of no difference now; the point was John saw the Holy Ghost descend and remain on him.")
    add_p("That pattern, he followed it. While he called Peter, James, John, and Andrew to preach, that wasn't the only thing.")
    add_p("In Luke 9:1–2, he called the twelve and gave them power and authority. You see that pattern continue.")

    add_ref("Luke 9:1–2 (KJV)")
    add_verse("[1] Then he called his twelve disciples together, and gave them power and authority over all devils, and to cure diseases.")
    add_verse("[2] And he sent them to preach the kingdom of God, and to heal the sick.")

    # Section 3
    add_h1("3. Being Intentional About Ministering the Things of the Spirit")
    add_p("This means my ministry must be characterized by the teaching and preaching of the word for people to believe and be saved, and the demonstrations of the Spirit—which includes fundamentally the baptism with the Holy Ghost.")
    add_p("This is Saints Community Church. Hear what I am about to say next: you need to be intentional about ministering the things of the Spirit.")
    add_p("We have what we call the ten sessions, put together to give you a routine and a template to monitor how you teach the word of God every week.")
    add_p("If I were you, I would ensure I don't break it. Whether anybody sees me or not, I will make sure I teach ten times a week. That is how a Christian behaves.")
    add_p("Be that intentional too: say, 'This week, ten people, twenty people will receive the baptism with the Holy Ghost. This week, ten people will know how to prophesy.'")
    add_p("The baptism of the Holy Ghost is not just for people to speak in tongues. When they speak with tongues, let them also interpret.")
    add_p("In Acts 2:4, Acts 9:17, Acts 10:44–46, and Acts 19:6, it was not just tongues.")
    add_p("Even though today people think the baptism of the Holy Ghost is just tongues, don't compare your Christianity to what you see—compare with the Bible.")
    add_p("You must achieve expertise in ministering the Spirit.")

    add_ref("Acts 2:14–17 (KJV)")
    add_verse("[14] But Peter, standing up with the eleven, lifted up his voice, and said unto them, Ye men of Judea, and all ye that dwell at Jerusalem, be this known unto you, and hearken to my words:")
    add_verse("[15] For these are not drunken, as ye suppose, seeing it is but the third hour of the day.")
    add_verse("[16] But this is that which was spoken by the prophet Joel;")
    add_verse("[17] And it shall come to pass in the last days, saith God, I will pour out of my Spirit upon all flesh: and your sons and your daughters shall prophesy, and your young men shall see visions, and your old men shall dream dreams:")

    add_p("Look at Acts 2: when they asked Peter about what was going on, he said these men are not drunk as you suppose, but this is that which was spoken by the prophet Joel.")
    add_p("See how Peter was flowing in utterance. He had become an expert in explaining the manifestation of the Spirit and how men ought to receive it.")
    add_p("Jesus did not answer that question; Peter did. In verses 38–39, he tells them how to receive it, and 3,000 in verse 41 received the baptism with the Holy Ghost.")
    add_p("We know that for sure because by chapter 4:31, the whole church was filled with the Spirit.")

    add_ref("Acts 4:31 (KJV)")
    add_verse("[31] And when they had prayed, the place was shaken where they were assembled together; and they were all filled with the Holy Ghost, and they spake the word of God with boldness.")

    add_p("Expertise is not any special skill. People we call experts are just those who are intentional and consistent.")
    add_p("I moved from when I couldn't get anybody filled with the Holy Ghost—we would hold meetings, people would just fall, and I would be happy because I saw that in Benny Hinn and R.W. Schambach videos.")
    add_p("My friend called me and said, 'No, this is not proper; the essence of ministering to people is to ensure they are filled with the Holy Ghost.' He asked me to come to one meeting at home, I saw what he did, and I changed the method.")
    add_p("In later years, we unconsciously set a record for how quickly we could get people filled with the Holy Ghost.")
    add_p("Reverend Toke set the record between five and ten seconds from when he began to explain it to when the fellow spoke in tongues. T.J. had thirty seconds, and I was around forty-five seconds to one minute.")
    add_p("What was the difference? Just being intentional about ministering the baptism with the Holy Ghost.")
    add_p("Do we have a pattern for that? In Acts 10:44, while Peter yet spake, the Holy Ghost fell; he didn't take a series on the baptism with the Holy Ghost.")

    add_ref("Acts 10:44–46 (KJV)")
    add_verse("[44] While Peter yet spake these words, the Holy Ghost fell on all them which heard the word.")
    add_verse("[45] And they of the circumcision which believed were astonished, as many as came with Peter, because that on the Gentiles also was poured out the gift of the Holy Ghost.")
    add_verse("[46] For they heard them speak with tongues, and magnify God. Then answered Peter,")

    # Section 4
    add_h1("4. Multiplying the Ministry of the Spirit Across Every Believer")
    add_p("Philip went to Samaria and preached Christ, and the apostles in Jerusalem sent Peter and John.")
    add_p("Between Acts 2 and Acts 8, Peter was already known for ministering that way. They never ministered that way in the four Gospels.")
    add_p("Exactly what Jesus did for them, they could do with a multiplied number.")
    add_p("So you must be intentional. They laid their hands, and many in Samaria received the Holy Ghost.")

    add_ref("Acts 8:14–17 (KJV)")
    add_verse("[14] Now when the apostles which were at Jerusalem heard that Samaria had received the word of God, they sent unto them Peter and John:")
    add_verse("[15] Who, when they were come down, prayed for them, that they might receive the Holy Ghost:")
    add_verse("[16] (For as yet he was fallen upon none of them: only they were baptized in the name of the Lord Jesus.)")
    add_verse("[17] Then laid they their hands on them, and they received the Holy Ghost.")

    add_p("The next chapter was Ananias. Jesus told him to go to the house of Saul of Tarsus to lay hands on him that he might receive his sight. He laid hands on him, and Paul received the baptism with the Holy Ghost.")

    add_ref("Acts 9:17 (KJV)")
    add_verse("[17] And Ananias went his way, and entered into the house; and putting his hands on him said, Brother Saul, the Lord, even Jesus, that appeared unto thee in the way as thou camest, hath sent me, that thou mightest receive thy sight, and be filled with the Holy Ghost.")

    add_p("Men and brethren, it cannot be what pastors alone do. It cannot be what leaders alone do. It has to be what all of us train ourselves to do.")
    add_p("In training people, you must show a pattern of the things of the Spirit for people to emulate and follow.")
    add_p("In 1994, I had a disciple who spoke in tongues for the first time and became an expert.")
    add_p("My mom had been born again, but she never spoke in other tongues. Whenever they had ministry at her church, she would just be praying.")
    add_p("When I knew that sister was coming to the house, I told her my mom needed to be filled with the Holy Ghost—and to make sure she fell because she used to persecute me!")
    add_p("I stood at the balcony; in two minutes, my mom was on the floor speaking in tongues, singing, and worshipping God. Someone I got filled with the Holy Ghost did that.")
    add_p("Twenty-eight years ago during a strike at the University of Ibadan, Pastor Lola had a Muslim guy who got born again but didn't speak in tongues.")
    add_p("I told her she couldn't go home until she got that guy filled with the Holy Ghost. She stayed for days until he got filled with the Holy Ghost.")
    add_p("When you go for evangelism and abandon people without them speaking in tongues, you are doing something to your ministry.")
    add_p("As Pastor Wale's song says, 'The move of the Spirit will not be lost in our generation.' I'll fast, I'll pray, I'll do the extra.")
    add_p("You must pay the price of consistency. Never again should you preach the gospel to someone and leave them without the baptism with the Holy Ghost. Make sure the job is done.")
    add_p("Ministering the things of the Spirit is not an elective; it is part and parcel of what you are learning.")
    add_p("Someone was brought to church who had been to many churches and seen big men of God without speaking in tongues. I said, 'Not in this church—leave him to the ushers.'")
    add_p("Earlier in the year, a pastor from Congo or Angola wasn't baptized with the Holy Ghost, and his wife begged me to speak to him.")
    add_p("I told him over the phone, 'You are a fraud if you don't speak in tongues. Right now I am going to pray for you once, and in the name of Jesus, begin to speak with tongues.' And that was it.")
    add_p("I remember that day we were anxious about an Arsenal game, so I didn't have time! I said, 'Speak in tongues now, now, now!' When he said 'Jesus,' I said that's not part of tongues—start again!")
    add_p("I couldn't have said that thirty-something years ago, but in consistency lies the power.")
    add_p("The moment you have eight people receive the gospel and only two get filled with the Spirit, something is happening to your ministry.")

    # Section 5
    add_h1("5. Never Lower the Bar: Recovering Spiritual Sharpness")
    add_p("Your standard for the things of the Spirit must never drop.")
    add_p("I want all our leaders—pastors, cell group leaders, fellowship leaders—to stand to your feet.")
    add_p("Over time, life takes a toll on leaders. Many now become a shadow of themselves—no longer as sharp as they used to be.")
    add_p("Some struggle because of marriage, challenges of business, career, or health, until they struggle to get a person filled with the Spirit.")
    add_p("It stems from this: never lower the bar. Always raise the bar.")
    add_p("The instructions about the things of the Spirit are that you should covet more earnestly (1 Corinthians 12:31; 14:1).")
    add_p("Your desire must be very strong, because you cannot do this work without the power of the Spirit.")

    add_ref("1 Corinthians 12:31 & 14:1 (KJV)")
    add_verse("[12:31] But covet earnestly the best gifts: and yet shew I unto you a more excellent way.")
    add_verse("[14:1] Follow after charity, and desire spiritual gifts, but rather that ye may prophesy.")

    add_p("If right now I ask you to hold a Holy Ghost meeting down the hall, you don't need preparation. Within thirty seconds, you should be in the Spirit.")
    add_p("When you struggle, or you are shocked, it should bother you.")
    add_p("I once watched a guy who used to hold meetings in university and called himself a prophet. He came to church, had money, and was still funding Christian programs, but when he ministered at a Holy Ghost meeting, he just kept saying, 'Thank God, thank God.'")
    add_p("When I called him and asked what happened, he told me he was facing challenges and feeling a sense of condemnation.")
    add_p("I said no—the fact that you responded that way is the problem. Nothing should happen. Even the bones of a dead Elisha raised the dead (2 Kings 13:21). Don't use any reasons; go for it.")
    add_p("When somebody confronts you with why you were not able to minister, you fall on your knees and say, 'Dear God.' Responding with an argument means you are very far from the solution.")
    add_p("Wherever you are tonight, if you have lost your sharpness—the immediate way you flow with the Spirit of God—pray for yourself.")
    add_p("Don't argue. Don't find a reason. What used to take five seconds now takes five minutes; what used to take ten seconds now takes an hour just to get yourself in.")
    add_p("You used to start a revival; now you are looking for people who are already knowledgeable about the things of the Spirit.")
    add_p("Psalm 74:9 says, 'We see not our signs.' You have to be bothered.")

    add_ref("Psalm 74:9 (KJV)")
    add_verse("[9] We see not our signs: there is no more any prophet: neither is there among us any that knoweth how long.")

    add_p("Make this decision: in this convention, tomorrow morning, I will get my edge back.")
    add_p("We are going to have Holy Ghost meetings. I will get my edge back. I will not be a shadow of myself.")
    add_p("Pray: 'I walk in a greater glory. I walk in a greater manifestation of the move of the Spirit.'")
    add_p("Pray for yourself.")

def main():
    root_dir = os.path.dirname(os.path.abspath(__file__))
    raw_dir = os.path.join(root_dir, "Workers in Training Convention Transcript", "Raw")
    os.makedirs(raw_dir, exist_ok=True)

    root_docx_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).docx")
    root_txt_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).txt")
    root_md_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 3 (Structured & Clean).md")

    raw_docx_path = os.path.join(raw_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 3_Raw.docx")
    raw_txt_path = os.path.join(raw_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 3_Raw.txt")

    doc = create_document()
    txt_lines = []
    md_lines = []

    print("Building Track 3 transcript content...")
    build_content(doc, txt_lines, md_lines)

    print(f"Saving {root_docx_path}...")
    doc.save(root_docx_path)

    print(f"Saving {raw_docx_path}...")
    doc.save(raw_docx_path)

    full_text = "\n\n".join(txt_lines)
    with open(root_txt_path, "w", encoding="utf-8") as f:
        f.write(full_text)
    with open(raw_txt_path, "w", encoding="utf-8") as f:
        f.write(full_text)

    full_md = "\n\n".join(md_lines)
    with open(root_md_path, "w", encoding="utf-8") as f:
        f.write(full_md)

    print("All Track 3 transcript deliverables generated successfully!")

if __name__ == "__main__":
    main()
