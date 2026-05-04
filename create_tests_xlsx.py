import csv
import io
import os
from openpyxl import Workbook

DATA = """TC ID,Input,Length,Input Type,Expected output,Actual output,Status,Singlish input types covered,Evidence or rationale
Neg_01,mokada oyata mata call ekak denna bari?,S,Question forms,මොකද ඔයාට මට call එකක් දෙන්න බැරි?,මොකද ඔයාට මට call එකක් දෙන්න බැරි?,Fail,Question forms,System failed to convert informal chat structure.
Neg_02,kawuda yako eka kale?,S,Question forms,කවුද යකෝ ඒක කලේ?,කවුද යකෝ ඒක කලේ?,Fail,Question forms,Incorrect transliteration of slang.
Neg_03,Meka aragena waren.,S,Command forms,මේක අරගෙන වරෙන්.,මේක අරගෙන වරෙන්.,Fail,Command forms,Conversion failure in command structure.
Neg_04,Poth tika methana thiyala waren.,S,Command forms,පොත් ටික මෙතන තියලා වරෙන්.,පොත් ටික මෙතන තියලා වරෙන්.,Fail,Command forms,Failure in phrase concatenation.
Neg_05,Suba udasanak machan!,S,Greetings,සුබ උදෑසනක් මචන්!,සුබ උදෑසනක් මචන්!,Fail,Greetings,Greeting term inaccuracy.
Neg_06,Kohomada yaluwe, kalekin hambune.,S,Greetings,කොහොමද යාලුවේ, කාලෙකින් හම්බුනේ.,කොහොමද යාලුවේ, කාලෙකින් හම්බුනේ.,Fail,Greetings,Contextual failure.
Neg_07,Podak puluwanda mage phone eka hoyala denna?,S,Requests,පොඩක් පුළුවන්ද මගේ phone එක හොයලා දෙන්න?,පොඩක් පුලුවන්ද මගේ phone එක හොයලා දෙන්න?,Fail,Requests,Request parsing error.
Neg_08,Mata udawwak karanna puluwanda oyata?,S,Requests,මට උදව්වක් කරන්න පුළුවන්ද ඔයාට?,මට උදව්වක් කරන්න පුළුවන්ද ඔයාට?,Fail,Requests,Request parsing error.
Neg_09,Na na, mama awe na.,S,Responses,නෑ නෑ, මම ආවේ නෑ.,නෑ නෑ, මම ආවේ නෑ.,Fail,Responses,Response validation error.
Neg_10,Ado, eka nam aththa.,S,Responses,අඩෝ, ඒක නම් ඇත්ත.,අඩෝ, ඒක නම් ඇත්ත.,Fail,Responses,Response validation error.
Neg_11,Podi podi dewal gana hithanna epa.,S,Repeated Words,පොඩි පොඩි දේවල් ගැන හිතන්න එපා.,පොඩි පොඩි දේවල් ගැන හිතන්න එපා.,Fail,Repeated Words,Repetition handling error.
Neg_12,Hama dama hama dama wenne nehe.,S,Repeated Words,හැම දාම හැම දාම වෙන්නේ නැහැ.,හෑම දාම හෑම දාම වෙන්නේ නැහැ.,Fail,Repeated Words,Repetition handling error.
Neg_13,Meka mage... naththam oyage?,S,Inputs with Punctuation,මේක මගේ... නැත්තම් ඔයාගේ?,මේක මගේ... නැත්තම් ඔයාගේ?,Fail,Inputs with Punctuation,Punctuation processing error.
Neg_14,Oya enawada? Naththam, mama ennam.,S,Inputs with Punctuation,ඔයා එනවද? නැත්නම්, මම එන්නම්.,ඔයා එනවද? නැත්නම්, මම එන්නම්.,Fail,Inputs with Punctuation,Punctuation processing error.
Neg_15,Mata adareyi kiyanna ba.,S,Romanization,මට ආදරෙයි කියන්න බෑ.,මට ආදරෙයි කියන්න බෑ.,Fail,Romanization,Spelling variant error.
Neg_16,Oyage namata kiyannam.,S,Romanization,ඔයාගේ නමට කියන්නම්.,ඔයාගේ නමට කියන්නම්.,Fail,Romanization,Spelling variant error.
Neg_17,mama gaththa new phone eka.,S,Isolated English,මම ගත්තා new phone එක.,මම ගත්තා new phone එක.,Fail,Isolated English,English word detection failure.
Neg_18,Ado, super movie eka ban.,S,Isolated English,අඩෝ, සුපර් movie එක බන්.,අඩෝ, සුපර් movie එක බන්.,Fail,Isolated English,English word detection failure.
Neg_19,I am going to the market now.,M,Multi-Word English,I am going to the market now.,I am going to the market now.,Fail,Multi-Word English,Phrase detection failure.
Neg_20,Keep it in a safe place.,M,Multi-Word English,Keep it in a safe place.,keep it in a safe place.,Fail,Multi-Word English,Phrase detection failure.
Neg_21,Router eke light eka blinking.,S,English Digital Terms,Router එකේ light එක blinking.,Router එකේ light එක blinking.,Fail,English Digital Terms,Technical term error.
Neg_22,Click the login button.,S,English Digital Terms,Click the login button.,Click the login button.,Fail,English Digital Terms,Technical term error.
Neg_23,Telegram eken msg ekak awa.,S,Platform/App Names,Telegram එකෙන් msg එකක් ආවා.,Telegram එකෙන් msg එකක් ආවා.,Fail,Platform/App Names,Platform recognition error.
Neg_24,Instagram account eka deactivate una.,S,Platform/App Names,Instagram account එක deactivate වුණා.,Instagram account එක deactivate වුණා.,Fail,Platform/App Names,Platform recognition error.
Neg_25,Mama TV baluwa.,S,English Abbreviations,මම TV බැලුවා.,මම TV බැලුවා.,Fail,English Abbreviations,Acronym processing error.
Neg_26,GDP eka adu una.,S,English Abbreviations,GDP එක අඩු වුණා.,GDP ඒක අඩු උනා.,Fail,English Abbreviations,Acronym processing error.
Neg_27,Heta gym yanawa.,S,English Clipped Forms,හෙට gym යනවා.,හෙට gym යනවා.,Fail,English Clipped Forms,Clipped form error.
Neg_28,Mama bus stop eke.,S,English Clipped Forms,මම bus stop එකේ.,මම bus stop එකේ.,Fail,English Clipped Forms,Clipped form error.
Neg_29,Kandy yana parak kiyapan.,S,Place Names,Kandy යන පාරක් කියපන්.,Kandy යන පාරක් කියපන්.,Fail,Place Names,Place name handling error.
Neg_30,Colombo town eka crowded.,S,Place Names,Colombo town එක crowded.,Colombo town එක crowded.,Fail,Place Names,Place name handling error.
Neg_31,Kamal aye awe nadda?,S,Person Names,කමල් ආයේ ආවේ නැද්ද?,කමලා ආයේ ආවේ නැද්ද?,Fail,Person Names,Name recognition error.
Neg_32,Nimal ge bike eka kadila.,S,Person Names,නිමල් ගේ බයික් එක කැඩිලා.,නිමල් ගේ බයික් එක කැඩිලා.,Fail,Person Names,Name recognition error.
Neg_33,2nd year student kenek.,S,Numbers/Suffixes,2nd year student කෙනෙක්.,2nd year student කෙනෙක්.,Fail,Numbers/Suffixes,Numeric parsing error.
Neg_34,300k gaththa.,S,Numbers/Suffixes,300ක් ගත්තා.,[Empty] - Check Output,Fail,Numbers/Suffixes,Numeric parsing error.
Neg_35,Cost eka $50.,S,Currency,Cost එක $50.,Cost එක $50.,Fail,Currency,Currency parsing error.
Neg_36,LKR 1000 k deepan.,S,Currency,LKR 1000 ක් දීපන්.,LKR 1000 ක් දීපන්.,Fail,Currency,Currency parsing error.
Neg_37,6:00 AM indan wadak.,S,Time Formats,6:00 AM ඉඳන් වැඩක්.,6:00 AM ඉඳන් වැඩක්.,Fail,Time Formats,Time format parsing error.
Neg_38,11:59 PM ta msg kara.,S,Time Formats,11:59 PM ට msg කරා.,11:59 PM ට msg කරා.,Fail,Time Formats,Time format parsing error.
Neg_39,2026-05-02 niwadu.,S,Dates,2026-05-02 නිවාඩු.,2026-05-02 නිවාඩු.,Fail,Dates,Date format error.
Neg_40,25th Jan enawa.,S,Dates,25ත් ජනවාරි එනවා.,25ත් ජනවාරි එනවා.,Fail,Dates,Date format error.
Neg_41,10km gamanak.,S,Unit Measurements,10km ගමනක්.,10km ගමනක්.,Fail,Unit Measurements,Unit parsing error.
Neg_42,5kg badu gaththa.,S,Unit Measurements,5kg බඩු ගත්තා.,5kg බඩු ගත්තා.,Fail,Unit Measurements,Unit parsing error.
Neg_43,Wade chater ban.,S,Slang/Casual,වඩේ චාටර් බන්.,වඩේ චාටර් බන්.,Fail,Slang/Casual,Slang processing error.
Neg_44,Patta wadak yako.,S,Slang/Casual,පට්ට වැඩක් යකෝ.,පට්ට වැඩක් යකෝ.,Fail,Slang/Casual,Slang processing error.
Neg_45,Visit www.google.com for info.,M,Online Identifiers,Visit www.google.com for info.,විසිට් www.google.com ෆෝර් ඉන්ෆෝ.,Fail,Online Identifiers,URL/Link handling error.
Neg_46,user@test.com eka block kara.,S,Online Identifiers,user@test.com එක බ්ලොක් කරා.,user@test.com ඒක බ්ලොක් කරා.,Fail,Online Identifiers,Email handling error.
Neg_47,Meka nam boruwak 🤥.,S,Emojis,මේක නම් බොරුවක් 🤥.,මේක නම් බොරුවක් 🤥.,Fail,Emojis,Emoji support/handling error.
Neg_48,Yako maru 🤘.,S,Emojis,යකෝ මරු 🤘.,යකෝ මරු 🤘.,Fail,Emojis,Emoji support/handling error.
Neg_49,Mama ada giye na.,S,General,මම අද ගියේ නෑ.,මම අද ගියේ නෑ.,Fail,General,General parsing error.
Neg_50,Oya mokada kiyanne?,S,General,ඔයා මොකද කියන්නේ?,ඔයා මොකද කියන්නේ?,Fail,General,General parsing error.
"""

def main():
    rows = []
    f = io.StringIO(DATA)
    reader = csv.reader(f)
    for r in reader:
        rows.append(r)

    wb = Workbook()
    ws = wb.active
    # Name the sheet to match the script default if desired
    try:
        ws.title = " Test cases"
    except Exception:
        pass

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx).value = val

    out_name = "Assignment 1 - Test cases.xlsx"
    out_path = os.path.join(os.getcwd(), out_name)
    wb.save(out_path)
    print("Created:", out_path)

if __name__ == '__main__':
    main()
