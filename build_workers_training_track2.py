# -*- coding: utf-8 -*-
"""
Master Builder for:
Workers in Training Convention 2026 – What to do with a new convert - Track 2
Speaker: Pastor Chris Segun Onayinka, Saints Community Church
Generates:
1. Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).docx (Root)
2. Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).txt (Root)
3. Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).md (Root)
4. Workers in Training Convention Transcript/Raw/Workers in Training Convention 2026 – What to do with a new convert - Track 2_Raw.docx
5. Workers in Training Convention Transcript/Raw/Workers in Training Convention 2026 – What to do with a new convert - Track 2_Raw.txt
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
    add_meta("Teaching: What to do with a new convert - Track 2 | Speaker: Pastor Chris Segun Onayinka | Ministry: Saints Community Church")

    # Section 1
    add_h1("1. Recap: Conviction, Revelation Knowledge, and the Great Commission")
    add_p("I will go over what I shared in the morning.")
    add_p("I started by quoting Pastor W.F. Kumuyi, the General Superintendent of the Deeper Life Christian Mission, who said: 'Nothing of eternal and rewardable value can be done without conviction. Nothing of eternal and rewardable value can be done without conviction.'")
    add_p("The work of the ministry—serving Christ—deals with eternal rewards.")
    add_p("So our approach to it must be from the depth of conviction.")
    add_p("Conviction, we said also, is dependent on available, reliable information.")
    add_p("You must have listened to the teachings on the Christian experience where we taught on consecration.")
    add_p("Consecration, we said, is built on conviction. It is not something they instruct you.")
    add_p("That is why you will struggle when others are just telling you.")
    add_p("I tell the leaders: pray for the members to have revelation knowledge, because just giving them instruction without revelation will sometimes make them feel you are burdening them and making things difficult.")
    add_p("That is because there is no clear insight into the work and what they are doing. You must understand it from the perspective of a life of conviction.")
    add_p("We went into Jesus's instruction in Matthew 28:18–20. Some versions say 'teach,' but the word is to make disciples of every nation.")
    add_p("He says, 'Teaching them to observe all things whatsoever I have commanded you: and, lo, I am with you alway.'")

    add_ref("Matthew 28:18–20 (KJV)")
    add_verse("[18] And Jesus came and spake unto them, saying, All power is given unto me in heaven and in earth.")
    add_verse("[19] Go ye therefore, and teach all nations, baptizing them in the name of the Father, and of the Son, and of the Holy Ghost:")
    add_verse("[20] Teaching them to observe all things whatsoever I have commanded you: and, lo, I am with you alway, even unto the end of the world. Amen.")

    add_p("I was making the distinction for us between people that listen to you—people that receive your teaching ministry—and people that are your disciples.")
    add_p("When Jesus met Peter, Andrew, James, and John, Matthew 4:19, Mark 1, and Luke 5 record how he met them and said, 'Follow me.'")
    add_p("It would be very awkward to just meet someone on the road and say, 'Follow me.' In fact, you don't just follow people because you attended a program.")
    add_p("I gave a background from John's Gospel 1:35–36: they were actually following John, and in following John, they had heard about Jesus.")
    add_p("They didn't just hear about Jesus; they knew who Jesus was. John had said he was the voice in the wilderness saying, 'Prepare ye the way of the Lord.' He was the forerunner of Jesus, and his message was Jesus.")
    add_p("In Acts 1:21–22, in replacing Judas, they made it very clear who had been going in and out with them all the time Jesus was with them, beginning from John's baptism.")
    add_p("Whoever would be the apostle had to be a disciple who had picked the ministry of Jesus, discerned it, and followed it from John's baptism.")
    add_p("It wasn't just a case of 'Follow me,' and it wasn't just a case of learning the word.")
    add_p("Jesus taught and preached the word before he asked them to follow him. They were always in his meetings, yet that was not discipleship yet.")
    add_p("The cost of discipleship was given to them after they had followed him. Being Jews, they knew what it meant to be someone's learner.")
    add_p("Having people sit down in meetings is not sufficient. Having people learn the doctrine is not sufficient.")
    add_p("2 Timothy 2:2 mirrors what Jesus told the disciples: 'And the things that thou hast heard of me among many witnesses, the same commit thou to faithful men, who shall be able to teach others also.'")

    add_ref("2 Timothy 2:2 (KJV)")
    add_verse("[2] And the things that thou hast heard of me among many witnesses, the same commit thou to faithful men, who shall be able to teach others also.")

    # Section 2
    add_h1("2. A Sensitive Work: Relationships, Conduct, and Focus")
    add_p("He said, 'Follow me, and I will make you fishers of men.' To make disciples is a sensitive work.")
    add_p("Why is it sensitive? Because it is not just your teaching ministry that we are dealing with; it is you. Your conduct and your decisions are crucial.")
    add_p("Why should they follow Jesus? Because it was John who asked them to follow Jesus, and Jesus was John's Lord and message.")
    add_p("I have seen people who use that scenario to mean you can go into a church and take church members, saying nobody is anybody's pastor because John's disciples became Jesus's disciples.")
    add_p("When you want to be dishonest, you can use the Bible to preach just anything. That is not true.")
    add_p("The difference is that John had told them expressly that he was not the Christ and he was not the savior; he came to show them who the savior was.")
    add_p("We also looked at different relationships in Paul's ministry: Paul and Barnabas were partners and associates in ministry, which didn't make Barnabas a follower of Paul.")
    add_p("Silas came along in Acts 15 and began to follow Paul, and in Acts 16 Timothy followed Paul.")
    add_p("The church in Rome historically had a different relationship with Paul than the church in Corinth.")
    add_p("In 1 Corinthians 4:14–15, Paul used very personalized instructions: 'I write not these things to shame you, but as my beloved sons I warn you... for in Christ Jesus I have begotten you through the gospel.'")
    add_p("In Galatians 4:19, he says, 'My little children, of whom I travail in birth again until Christ be formed in you.' In Galatians 1:6, he asks if they are so soon removed from the grace of Christ to another gospel.")
    add_p("In Thessalonica, he spoke to them like a mother to children in 1 Thessalonians 2.")
    add_p("Unlike in Romans 14 where he said, 'Accept one another' regarding food, in Galatia he practically told them they had fallen from grace.")
    add_p("Some argue that was because Galatians was his first letter and he was a little raw. I don't think so; it was the relationship he had with that church.")
    add_p("In Philippi, where he was jailed and the jailer's household received the gospel, he told them in Philippians 3:17, 'Follow me,' and in Philippians 2:12, 'Obey not as in my presence only, but now much more in my absence, work out your own salvation with fear and trembling.'")

    add_ref("1 Corinthians 4:14–15 (KJV)")
    add_verse("[14] I write not these things to shame you, but as my beloved sons I warn you.")
    add_verse("[15] For though ye have ten thousand instructors in Christ, yet have ye not many fathers: for in Christ Jesus I have begotten you through the gospel.")

    add_ref("Philippians 2:12 (KJV)")
    add_verse("[12] Wherefore, my beloved, as ye have always obeyed, not as in my presence only, but now much more in my absence, work out your own salvation with fear and trembling.")

    add_p("Why am I saying this? So that you can have proper discernment. Do not call people your disciples who don't follow you.")
    add_p("What marks out a disciple is not merely that you are teaching the person or that they embrace your teaching ministry; it is that they follow your instructions.")
    add_p("That is why it is a sensitive work. Don't think you can cure by teaching what you destroyed by your actions.")
    add_p("You are actually asking people to lay down their lives and follow you, so you must be worth following.")
    add_p("We defined a disciple as a disciplined follower of a focused leader.")
    add_p("What does it mean to be focused? To have a fixed attention on things, and to be an undistracted person.")
    add_p("The distraction of a teacher will affect his disciples. So when you avoid distractions, it is not just for you.")
    add_p("I don't use the word 'discipler.' It's not that it is wrong, I just don't use it. And when I don't use certain words, people who follow me don't use them either.")
    add_p("If you hear some of us say it, it is because you are paying attention to the ten thousand instructors on social media.")
    add_p("To disciple people, you must be ready to do it all life. Your conduct must be consistent, your message must be consistent, your focus and lifestyle must be consistent, and your relationships must be consistent.")
    add_p("In well over thirty years, there is nobody who is close to me that does not respect who I respect—meaning high regard.")
    add_p("There is no one I am close with that does not embrace the charismatic ministry. It is not possible, because it defines you.")
    add_p("Paul told Timothy in 2 Timothy 3:10, 'Thou hast fully known my doctrine, manner of life.'")

    add_ref("2 Timothy 3:10–11 (KJV)")
    add_verse("[10] But thou hast fully known my doctrine, manner of life, purpose, faith, longsuffering, charity, patience,")
    add_verse("[11] Persecutions, afflictions, which came unto me at Antioch, at Iconium, at Lystra; what persecutions I endured: but out of them all the Lord delivered me.")

    add_p("Does it mean I don't have people I relate with cordially who do not embrace the charismatic move? Oh yes, I do.")
    add_p("It is not right to de-fellowship people or de-Christianize them. Earlier on as a younger Christian, God gave me the opportunity to travel across denominations across the country and West Africa with the African Invasion Mission.")
    add_p("That showed me how to relate with people without changing my conviction or stance. However, relating cordially does not translate into endorsing them or bringing them close to influence my persuasions.")
    add_p("Imagine if Jesus went to take a chieftaincy title from Pilate or from the Pharisees when they wanted to make him king. He avoided those distractions.")
    add_p("Your lifestyle must reflect your ministry, and your ministry must reflect your message. There must be no contradiction in that.")

    # Section 3
    add_h1("3. First-Timers, Christian Family, and Laying the Foundation")
    add_p("Remember what we are dealing with: what to do with a new convert, and I also added a new member.")
    add_p("I have had varied experiences. One Sunday morning in Lagos, a friend introduced me to a new church because our ministry—Royal Family then—was meeting in the evenings.")
    add_p("When we went to this church, they served us chicken, fried rice, cake, and very good juice. I made up my mind I was coming back next week.")
    add_p("I knew it was for first-timers, so the next time around, I came back as a first-timer again, dressed differently. Afterward, I went to go and teach in our own meeting in the evening.")
    add_p("Then I went to another church, and they didn't give any snacks; they just gave us books about 'In Him.'")
    add_p("I was still waiting for refreshments when they introduced us to fellowship! In my head I felt that if somebody is coming to your house for the first time, at least offer them something.")
    add_p("The two things can coexist. Those who offer food are saying, 'You are family.' Those who give you 'In Him' are saying, 'You are a Christian.'")
    add_p("They must walk together: we are a Christian family. Don't go to any extreme.")
    add_p("In Acts 2:42, they continued stedfastly in the apostles' doctrine, and fellowship, and in breaking of bread, and in prayers. And they continued—which means it was not just once.")

    add_ref("Acts 2:42 (KJV)")
    add_verse("[42] And they continued stedfastly in the apostles' doctrine and fellowship, and in breaking of bread, and in prayers.")

    add_p("A question can arise: how did Paul lay claim to Timothy as his son, as well as Silas and Titus?")
    add_p("Paul laid the foundation of their doctrinal persuasion. That is why in his letter to Timothy, he reiterated that what he was teaching, he taught him.")
    add_p("What to do with a new convert is just one word: disciple the new convert.")
    add_p("It starts with what you said to have the person converted, believe, or turn to Jesus.")
    add_p("You notice that Paul's audience shifted with time. In Acts 9, he was engaging Jews. In Acts 11 at Antioch, he was teaching Jews and Gentiles.")
    add_p("In Acts 13, he was in the synagogue again. By Acts 14 at Lystra, he was in the idol-worshipping Gentile world with idolatry, spiritism, and voodoo.")
    add_p("In Acts 16, there was a girl with a spirit of divination saying, 'These men are the servants of the most high God.'")
    add_p("In Ephesus in Acts 19, the seven sons of Sceva were trying to cast out a demon, and people came and burned their magical arts. You won't see that in Jerusalem or Israel, because Israel already had vestiges of God's covenant.")
    add_p("Yet no matter the audience or their present conditions, the message is the same, and the motive is the same.")

    # Section 4
    add_h1("4. Preaching (Kerusso / Euangelizo) and Teaching (Didasko / Didache)")
    add_p("Let's look at two texts of scripture very quickly: Mark 16:15 and Luke 24:46–47.")

    add_ref("Mark 16:15–17 (KJV)")
    add_verse("[15] And he said unto them, Go ye into all the world, and preach the gospel to every creature.")
    add_verse("[16] He that believeth and is baptized shall be saved; but he that believeth not shall be damned.")
    add_verse("[17] And these signs shall follow them that believe; In my name shall they cast out devils; they shall speak with new tongues;")

    add_ref("Luke 24:46–47 (KJV)")
    add_verse("[46] And said unto them, Thus it is written, and thus it behoved Christ to suffer, and to rise from the dead the third day:")
    add_verse("[47] And that repentance and remission of sins should be preached in his name among all nations, beginning at Jerusalem.")

    add_p("In Matthew 28:18–20, it appears like there are two sets of instructions: to preach (make disciples) and to teach them to observe all things whatsoever I have commanded you.")
    add_p("Let me give you a modern way people define it: preaching is when you are not explaining scripture, almost like a motivation or shouting; teaching is when someone gives Greek definitions.")
    add_p("That is not a biblical way of speaking; that is a modern way of speaking.")
    add_p("Is there a difference between preaching and teaching? We say this so you will know the responsibility on you when you are talking to the unsaved.")
    add_p("The word teaching has two major words in the New Testament Greek: didasko (d-i-d-a-s-k-o), which means primarily to instruct, and didache (d-i-d-a-c-h-e), which deals with what is taught and the mode of explanation.")
    add_p("Then you have the teacher, which is didaskalos (d-i-d-a-s-k-a-l-o-s). Didasko, didache, and didaskalos always result in the endpoint called doctrine, didaskalia (d-i-d-a-s-k-a-l-i-a).")
    add_p("Meanwhile, the word preach has two major words: euangelizo (where you have evangelism) and kerusso (k-e-r-u-s-s-o), which often ends with the word kerygma (the proclaimed message).")
    add_p("Do they mean different things? No.")
    add_p("I initially thought I was just meant to preach—say something and get the audience on their feet—and didn't think I had the responsibility to sit down and explain. Many times we fall into the error of taking words out of their context.")
    add_p("In Mark 16:15, 'preach the gospel' uses kerusso, which simply means to proclaim, to make a message heard, a public declaration.")
    add_p("In Acts 8:5, Philip went to Samaria and preached Christ (kerusso), and in verse 12, he was preaching concerning the kingdom of God and Jesus Christ (euangelizo).")

    add_ref("Acts 8:5, 12 (KJV)")
    add_verse("[5] Then Philip went down to the city of Samaria, and preached Christ unto them.")
    add_verse("[12] But when they believed Philip preaching the things concerning the kingdom of God, and the name of Jesus Christ, they were baptized, both men and women.")

    add_p("What is the difference between euangelizo and kerusso? Euangelizo means to bring a particular news, a fact, or information about an event to your hearers. Kerusso is general: to proclaim, to make public.")
    add_p("They are synonyms, just like saying 'he conquered them,' 'he won the battle,' and 'he is victorious' are different expressions for the same action.")
    add_p("What then is teaching? Nobody here understood anything without explanation. Explanation need not be detailed, but the fact that you understood it and believed it means it was explained.")
    add_p("Teaching means to explain, also by the way of instruction.")
    add_p("When I preach Jesus, I am making public what he has done. Saying 'Jesus died for your sins' is an explanation. Telling you how he died for your sins is explaining further.")
    add_p("Preaching and teaching are also synonymous; they are part of what we do when we tell people about Jesus.")
    add_p("Don't say, 'We don't teach the unbeliever.' That's not true. The preaching of the gospel itself is an explanation.")
    add_p("That is why Jesus in Matthew 4, Matthew 7:28–29, and Matthew 9 was going around teaching and preaching to a mixed audience of believers and unbelievers.")
    add_p("When I am talking about Jesus to any audience anywhere, what I am saying—no matter how I say it—is an explanation. I will now determine whether I take it seriously enough to explain it properly.")
    add_p("Preaching the gospel is teaching. Teaching the gospel is preaching.")
    add_p("When I got saved, the little I remember hearing was the preacher saying, 'Jesus Christ died for your sins. All of us without God are in sin, and all have sinned and come short of the glory of God and will perish without Jesus. That is why he went on the cross for us, and he is calling you to repentance. He is coming soon, and only those who believe in him will go with him.'")
    add_p("Was that sufficient to have me born again? Yes, that is why I am here. No matter how short he spoke, he was teaching and preaching: preaching is making it known, and teaching is the explanation that made it known.")

    # Section 5
    add_h1("5. Attitude in Preaching, Prayer Gaps, and Avoiding Complaints")
    add_p("This means we must be intentional about what we are saying.")
    add_p("Look at 1 Corinthians 2:1–5. Paul says, 'When I came to you, I came not with excellency of speech or of wisdom, declaring unto you the testimony of God.'")
    add_p("For Paul to say he didn't come this way means coming that way was an option. In chapter 1, he noted that to the Greeks this is foolishness, and to the Jews it is a scandal.")
    add_p("Paul had the option of not offending the Jews or Gentiles, yet he determined not to know anything among them save Jesus Christ, and him crucified.")

    add_ref("1 Corinthians 2:1–5 (KJV)")
    add_verse("[1] And I, brethren, when I came to you, came not with excellency of speech or of wisdom, declaring unto you the testimony of God.")
    add_verse("[2] For I determined not to know any thing among you, save Jesus Christ, and him crucified.")
    add_verse("[3] And I was with you in weakness, and in fear, and in much trembling.")
    add_verse("[4] And my speech and my preaching was not with enticing words of man's wisdom, but in demonstration of the Spirit and of power:")
    add_verse("[5] That your faith should not stand in the wisdom of men, but in the power of God.")

    add_p("Take verse 3 as the high point of your attitude when going out to preach the gospel: 'I was with you in weakness, and in fear, and in much trembling.'")
    add_p("We must not be flimsy about it. Paul was in awe of this message.")
    add_p("Two things you must put in mind: the message is important, and your approach to the message is important.")
    add_p("The message requires that you explain it, and that you have the kind of attitude that will not confuse the audience.")
    add_p("Paul saying this in Corinth—where there was much worship of idols—meant that where you are preaching makes no difference; what matters is what you are saying and how you are saying it.")
    add_p("A pastor in Europe came to talk to me about what we were seeing here and said he didn't know how to do it in his country, giving me reasons. I get those reasons all the time. I told him, 'No, just pray.'")
    add_p("The moment you start to complain about your disciples or about the place you are in, there is a prayer gap.")
    add_p("Someone came to me crying, saying, 'The people I'm teaching don't come to church, after I worked hard and stood with this family through different storms of life, they just stopped following me and went to another ministry.'")
    add_p("I said, 'You have not been praying. That is the only answer.'")
    add_p("When you stop praying, you start complaining. Put that in capital letters.")
    add_p("Jesus said, 'Watch and pray, that ye enter not into temptation: the spirit indeed is willing, but the flesh is weak.'")
    add_p("It doesn't end with complaining; you start to grumble inside yourself. Then if you are not careful, you start saying, 'It's not only on the pulpit we do ministry,' or 'The gospel is better lived than preached,' or 'Doing your job diligently is the gospel.'")
    add_p("Somebody even preached that Jesus said to preach the gospel to the poor, and they removed 'preach' and just focused on helping the poor or rehabilitating people.")
    add_p("Because someone gave you an 'alternative to practical'—just like students who avoid the lab—you don't do the real work.")
    add_p("That lamentation over an undecided disciple is meant to be in prayer. Going to complain to your pastor is often just saying, 'See, I'm trying, don't come and stress me.'")
    add_p("You have stopped praying. You are just moving your mouth, finding others who are also complaining so you can encourage each other in complaints. Because you are changing someone's life, prayer is the work.")

    # Section 6
    add_h1("6. Laying the Foundation of Jesus Across the Book of Acts")
    add_p("Your approach to anyone you choose to disciple must be to lay the proper foundation, and that foundation must be what you are going to build upon.")
    add_p("Let's read 1 Corinthians 3:9–11.")

    add_ref("1 Corinthians 3:9–11 (KJV)")
    add_verse("[9] For we are labourers together with God: ye are God's husbandry, ye are God's building.")
    add_verse("[10] According to the grace of God which is given unto me, as a wise masterbuilder, I have laid the foundation, and another buildeth thereon. But let every man take heed how he buildeth thereupon.")
    add_verse("[11] For other foundation can no man lay than that is laid, which is Jesus Christ.")

    add_p("When you are going to someone who is yet to believe the gospel, you see yourself as laying a foundation. Foundation for what? The foundation of Jesus, for Jesus.")
    add_p("We have been given the details of how the apostles handled audiences in the book of Acts.")
    add_p("In Acts 2, when the 120 spoke in tongues, some were amazed and others mocked. From verse 14 to 36, Peter explained the scriptures—from Joel, to Second Samuel, to the Book of Psalms—talking about Jesus and the events of the four Gospels.")
    add_p("They didn't repent merely because they saw the demonstration of the Spirit; they repented because Peter explained the scriptures, and in verse 37 they asked, 'Men and brethren, what shall we do?'")

    add_ref("Acts 2:37–38 (KJV)")
    add_verse("[37] Now when they heard this, they were pricked in their heart, and said unto Peter and to the rest of the apostles, Men and brethren, what shall we do?")
    add_verse("[38] Then Peter said unto them, Repent, and be baptized every one of you in the name of Jesus Christ for the remission of sins, and ye shall receive the gift of the Holy Ghost.")

    add_p("The second time is Acts 3 at the Beautiful Gate: Peter spoke about the God of Abraham, Isaac, and Jacob, went through the Old Testament, the four gospel events, the prophets, Moses in verse 22, Samuel in verse 24, and Abraham in verse 25, then called them to repent in verse 19.")
    add_p("The third time is Acts 5:30–31: 'The God of our fathers raised up Jesus... Him hath God exalted with his right hand to be a Prince and a Saviour, for to give repentance to Israel, and forgiveness of sins.'")
    add_p("In Acts 7, Stephen from verse 2 to 53 went through the entire Old Testament, explaining it.")
    add_p("Note that the documentation of these events is summarized in codified language, not word-for-word, yet the pattern is clear.")
    add_p("In Acts 8:34–35, when Philip met the Ethiopian eunuch, he began at the same scripture and preached unto him Jesus.")

    add_ref("Acts 8:34–35 (KJV)")
    add_verse("[34] And the eunuch answered Philip, and said, I pray thee, of whom speaketh the prophet this? of himself, or of some other man?")
    add_verse("[35] Then Philip opened his mouth, and began at the same scripture, and preached unto him Jesus.")

    add_p("In Acts 10:36–43, in the house of Cornelius, Peter spoke about the prophets and the Old Testament—again, doctrinal and explanatory.")
    add_p("In Acts 11:21, a great number believed and turned to the Lord, and in verse 26, they taught much people about Jesus.")
    add_p("In Acts 13:16–41, Paul gave a long explanation, and in verses 48–49, the word of the Lord was published throughout all the region.")
    add_p("In Acts 16:31–32, in the house of the jailer, Paul said, 'Believe on the Lord Jesus Christ, and thou shalt be saved, and thy house,' and then spake unto him the word of the Lord—meaning he explained it to him.")
    add_p("In Acts 17:2–3, Paul reasoned with them out of the scriptures for three Sabbath days, opening and alleging that Christ must needs have suffered and risen again. Look at verse 11 for the Bereans:")

    add_ref("Acts 17:2–3, 11 (KJV)")
    add_verse("[2] And Paul, as his manner was, went in unto them, and three sabbath days reasoned with them out of the scriptures,")
    add_verse("[3] Opening and alleging, that Christ must needs have suffered, and risen again from the dead; and that this Jesus, whom I preach unto you, is Christ.")
    add_verse("[11] These were more noble than those in Thessalonica, in that they received the word with all readiness of mind, and searched the scriptures daily, whether those things were so.")

    add_p("In Acts 18:4–5, Paul reasoned in the synagogue every Sabbath day and testified that Jesus is the Christ. In Acts 19:8–10, he taught daily.")
    add_p("In Acts 21 through 26, Paul again spoke stories from the Old Testament and from the scriptures.")
    add_p("This means the very foundation-laying for a new convert, or someone hearing about Jesus for the first time, requires expansive explanation and sermons.")
    add_p("Why was the preaching of the gospel in Acts and the four Gospels so expansive? Because the intention was to raise disciples. The intention was to make disciples.")
    add_p("Don't preach 'seeker-sensitive' things just to appeal to the person. It is exhaustive. Sometimes they come back the next day to hear it again and again.")
    add_p("Nowhere was the preaching of the gospel just a 'microwave message.' It is a story. It is a narrative.")
    add_p("This is the reason why you must pay attention in church. Anyone who doesn't know what to say to a sinner either belongs to a church that doesn't give enough information, or he is not paying attention.")
    add_p("The preaching of the gospel requires that you, the preacher, be a very good student who is learning well how to teach the gospel.")
    add_p("The foundation must be well laid through a proper presentation. Talking to people about Jesus is a serious task that requires you to know what you are saying and be sure of it.")

    # Section 7
    add_h1("7. Conviction in the Exclusivity of Christ and Earnest Pleading")
    add_p("I learned this years ago from Reverend Chris Oyakhilome, and I think it was a very important question he asked the audience that night: 'Are you convinced that the gospel is actually the only message that saves?'")
    add_p("When you engage some believers and see what they subscribe to, you know somewhere in their minds they think salvation is possible outside of Jesus. They might not be vocal about it, at least yet.")
    add_p("When you are convinced that Jesus Christ is the savior of the world, your approach will be very different.")
    add_p("Someone from another country came to me and asked, 'We have a lot of Muslims; is there a special way to preach to Muslims?' I said, 'No.'")
    add_p("God has chosen through the foolishness of preaching to save, and the preaching is the message of Jesus.")
    add_p("Today, half of his growing church are converted Muslims. You may need to change how you pray, and pray more, but the message that saves is the same.")
    add_p("I am convinced that Jesus is the savior of the world. I am convinced that he is the only savior. I am convinced that sin is a global, universal problem.")
    add_p("I am convinced there is only one God over all, the creator of the heavens and the earth and every human being, and that he has planned through Jesus—both before and after the cross—to bring all men to the knowledge of him.")
    add_p("This motivation cannot happen just because your pastor tells you. It is what you know, what you are convinced about, and what you carry out on your own.")
    add_p("That is why you will go to someone ten times saying the same thing, or spend one or two hours explaining, because you are convinced.")
    add_p("I have seen men try to convince a lady for four years to marry them, and eventually she married them, because they were convinced. Why would you give up in four minutes?")
    add_p("People go to business pitches or to the embassy consular officer, dressed well and pleading earnestly, because they are convinced they have to travel. That is called passion and desire.")
    add_p("Why can't we preach the gospel with greater force? Do you know it is possible to beg people to be saved? The apostles begged; God pleaded in the Old Testament.")
    add_p("Paul Yonggi Cho, who led the largest church in the world in South Korea, got saved because a young girl kept coming to his house and crying until he said, 'Okay, don't cry, I will believe!' Why was she crying? She was convinced.")
    add_p("Do you believe that Jesus Christ is the savior of the world, and that every eye must see him and everyone must hear about him?")
    add_p("People ask, 'What about those who have not heard the gospel?' Don't busy yourself with that one—make sure they hear it! Go and preach first, and let the Judge of the whole earth decide.")
    add_p("In late 1994, someone took me to a Muslim home to talk about Jesus. I saw the praying mats, didn't focus on them, didn't attack Islam, and just started talking about Jesus. Only one left; every other person listened.")
    add_p("Have confidence in the gospel, that it has power in its preaching to save. Why do I know? Because that is how I got saved, and because I believe the Bible.")

    # Section 8
    add_h1("8. Closing Charge and Prayer")
    add_p("Let's stand to our feet.")
    add_p("Why am I preaching? I am preaching because it is the message that saves.")
    add_p("Why am I preaching with such intensity? Because I want to make disciples of that person. I am laying a foundation for a future work, to build upon it.")
    add_p("Saints Community Church, and any other ministry that has the opportunity to hear this: let us take preaching seriously.")
    add_p("Preaching the gospel will never be outdated. That is the only thing that we need to do.")
    add_p("Do you believe that? Have you been weary of it? Has your zeal been shaken in preaching the gospel? It is time to pray.")
    add_p("You cannot be tired of talking about Jesus to people—in America, in Europe, in Australia, or in Africa.")
    add_p("The world is not going to set the agenda for the church. Global crisis or national crisis will not set the agenda for the church. It is God who sets the agenda for his church.")
    add_p("Pray for yourself.")
    add_p("'Use me, Lord, use me, Lord, to save the world.'")
    add_p("Amen.")

def main():
    root_dir = os.path.dirname(os.path.abspath(__file__))
    raw_dir = os.path.join(root_dir, "Workers in Training Convention Transcript", "Raw")
    os.makedirs(raw_dir, exist_ok=True)

    root_docx_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).docx")
    root_txt_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).txt")
    root_md_path = os.path.join(root_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 2 (Structured & Clean).md")

    raw_docx_path = os.path.join(raw_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 2_Raw.docx")
    raw_txt_path = os.path.join(raw_dir, "Workers in Training Convention 2026 – What to do with a new convert - Track 2_Raw.txt")

    doc = create_document()
    txt_lines = []
    md_lines = []

    print("Building Track 2 transcript content...")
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

    print("All Track 2 transcript deliverables generated successfully!")

if __name__ == "__main__":
    main()
