import os
import io
import re
import json
import math
import time
import random
import zipfile
import textwrap
import openpyxl
import requests
import numpy as np
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageEnhance, ImageFilter

try:
    from ddgs import DDGS
except ImportError:
    try:
        from duckduckgo_search import DDGS
    except ImportError:
        DDGS = None

# ==============================================================================
# KONFIGURASI UTAMA
# ==============================================================================
EXCEL_INPUT = "mass_update_media_info_380848301_20261214174504.xlsx"
EXCEL_OUTPUT = "mass_update_media_SIAP_UPLOAD.xlsx"
OUTPUT_DIR = "output_covers"

BASE_URL = "https://raw.githubusercontent.com/XLXLVIILX/jgsproduct/main/output_covers"

# Set angka (misal 5) untuk tes dulu; gunakan 9999 untuk memproses seluruh TARGET_IDS
TEST_LIMIT = 9999

# Set True jika ingin menimpa gambar lama di output_covers; False untuk auto-resume
OVERWRITE_EXISTING = True

# Hanya 18 ID target berikut yang akan di-remake & di-update link Foto Sampul-nya di Excel output
TARGET_IDS = {
    "53451496897",
    "54154067313",
    "54416040221",
    "54801725319",
    "55201637342",
    "55201637325",
    "55751646991",
    "56561380571",
    "56951647028",
    "56951647029",
    "57151646996",
    "57351436002",
    "57551445622",
    "57904071649",
    "58051445626",
    "58051445635",
    "58066038048",
    "58066038046",
}

# Mapping manual AppID Steam yang terverifikasi (untuk game delisted / ambigu / remake)
MANUAL_APPID_MAP = {
    "53001637369": 1904540,  # Football Manager 2023 (delisted)
    "52451431014": 1100600,  # Football Manager 2020 (delisted)
    "51901445616": 1263850,  # Football Manager 2021 (delisted)
    "42826433480": 872790,   # Football Manager 2019 (delisted)
    "52751656192": 7940,     # Call of Duty 4: Modern Warfare
    "50851656244": 209100,   # Resident Evil: Operation Raccoon City (delisted)
    "48851456121": 928600,   # F1 2019 (delisted)
    "41826533533": 1080110,  # F1 2020 (delisted)
    "45751451276": 1659040,  # HITMAN 3 / World of Assassination
    "43826557990": 952060,   # Resident Evil 3 (2020 Remake)
    "49101937853": 2461850,  # Senua's Saga: Hellblade II
    "47851465935": 1451810,  # LEGO 2K Drive
    "49601465682": 2552430,  # KINGDOM HEARTS -HD 1.5+2.5 ReMIX-
    "44226423549": 1942660,  # WWE 2K23 (delisted)
    "51851431094": 2021880,  # Ara: History Untold
    "50151436105": 393080,   # Call of Duty: Modern Warfare Remastered
    "43326423487": 1850570,  # Death Stranding Director's Cut
    "50207179505": 2643390,  # Star Trek: Voyager - Across the Unknown
    "48354096644": 2799860,  # INAZUMA ELEVEN: Victory Road
    "47551451286": 790820,   # Valkyria Chronicles 4 Complete Edition
    "53401445702": 42680,    # Call of Duty: Modern Warfare 3 (2011)
    "50051431266": 838380,   # DEAD OR ALIVE 6
    "52701637462": 254700,   # Resident Evil 4 (2005) - bukan 2023 Remake (2050650)
    "49451456012": 1999770,  # Atelier Ryza 3: Alchemist of the End & the Secret Key (non-DX)
    "54154067313": 1693980,  # Dead Space Remake
    "54416040221": 2050650,  # Resident Evil 4 Remake
    "55301637426": 55150,    # Warhammer 40,000: Space Marine - Anniversary Edition
    "55551647029": 391720,   # Layers of Fear (2016)
    "56151445631": 958400,   # Project CARS 3 (delisted)
    "57551445622": 228400,   # ACE COMBAT ASSAULT HORIZON (delisted)
    "57551445644": 40990,    # Mafia (Classic)
    "57851445646": 996470,   # eFootball PES 2020 (delisted)
    "58066038047": 50130,    # Mafia II (Classic)
    "54801725319": 33230,    # Assassin's Creed II - bukan AC III Remastered (911400)
    "57801445813": 19830,    # Tom Clancy's Rainbow Six 3: Raven Shield - bukan Siege (359550)
    "57551445618": 623280,   # Dungeons & Dragons: Dark Alliance - bukan D&D Online (206480)
    "55001637362": 638970,   # Yakuza 0 (delisted original)
    "56561380571": 3265700,  # Vampire Crawlers: The Turbo Wildcard from Vampire Survivors
}

# ID game yang memang non-Steam / delisted tanpa aset library Steam CDN (langsung cari art resmi)
NON_STEAM_IDS = {
    "41926428506",  # Syndicate (2012) - EA Origin
    "52001445592",  # Forza Motorsport 7 - Microsoft Store
    "51251431022",  # Madden NFL 20 - EA App
    "51151642427",  # Driver San Francisco - delisted without library assets
    "50701445604",  # Spider-Man: Web of Shadows - non-Steam
    "49751465937",  # The Amazing Spider-Man - delisted without library assets
    "49751465912",  # Need for Speed Carbon - non-Steam
    "48851662338",  # Halo Wars 2 - Microsoft Store
    "48751465909",  # Spider-Man: Shattered Dimensions - non-Steam
    "48751465856",  # KINGDOM HEARTS Melody of Memory - Epic Games
    "48351456019",  # Medal of Honor Warfighter - EA App
    "45851451218",  # Tom Clancy's Ghost Recon Advanced Warfighter - non-Steam
    "45701450994",  # Ninja Blade - delisted without library assets
    "43126428522",  # PC Building Simulator 2 - Epic Games
    "51801445707",  # Call of Duty: Modern Warfare 2 Campaign Remastered - Battle.net
    "45101451130",  # FINAL FANTASY I-VI Bundle - pakai artwork resmi bundle
    "51951494446",  # Silent Hill 2 (2001) - bukan 2024 Remake (2124490)
    "55301637363",  # The Godfather - EA
    "55851647050",  # Gears of War 4 - Microsoft Store
    "55861376979",  # Plants vs Zombies Garden Warfare - EA App
    "57851445631",  # Alan Wake Remastered - Epic Games
    "58066038045",  # X-Men Origins: Wolverine - non-Steam
}

# ID game yang screenshot Steam-nya penuh menu/UI/teks (prioritaskan library_hero.jpg bersih)
PREFER_HERO_BG_IDS = {
    "43826557990",  # Resident Evil 3 (screenshot Steam menyertakan UI menu Resistance)
    "46051451223",  # PEAK (prompt ROPE/grab di screenshot)
    "48851662414",  # Final Fantasy XII The Zodiac Age (menu license board di screenshot)
    "49951451017",  # Daemon X Machina: Titanic Scion (label HUD di screenshot)
    "52411376904",  # Magical Princess (menu skill di screenshot)
    "46951465971",  # Riders Republic (angka HUD di tepi kanan screenshot)
    "49511400707",  # Pratfall (pakai official hero art bersih)
    "52701637462",  # Resident Evil 4 (2005) (pakai official hero art bersih)
    "49451456012",  # Atelier Ryza 3 (non-DX) (pakai official hero art bersih)
    # 158 batch: screenshot Steam memuat UI/HUD/menu/teks
    "54011385392",  # RACCOIN (UI Target/Hand/Gadget/Call di screenshot)
    "57408215765",  # VOID/BREAKER (HUD CHAIN REACTION/PICK UP/ammo di screenshot)
    "57451445701",  # Dune: Spice Wars (map UI strategi penuh ikon)
    "57451445712",  # Solium Infernum (UI bar atas di screenshot)
    "56351445646",  # Remember Me (ikon UI di screenshot)
    "57851445651",  # Yakuza 4 Remastered (angka HUD di tepi kanan)
    "54651501682",  # L.A. Noire (close-up buku catatan teks)
    "55001637362",  # Yakuza 0 (UI MONEY di screenshot)
    "57551445618",  # Dungeons & Dragons: Dark Alliance (official hero art bersih)
}

# Override URL manual bila ada poster / background tertentu yang perlu diganti presisi
# (terverifikasi dari LaunchBox GamesDB, Steam & GOG agar bebas banner rusak / UI / crop)
MANUAL_POSTER_URL_MAP = {
    "46951465968": "https://images.launchbox-app.com/r2_0077e2ce-f5c3-49ec-875f-3a17c3d24d38.png",  # Splinter Cell: Chaos Theory (600x900)
    "48901465643": "https://images.gog-statics.com/1b67909a6d5f2079d05fbef50be6618d796acc85b4686bc456fadb2e716038ad.jpg",  # TimeShift (GOG clean)
    "48901465648": "https://images.launchbox-app.com/d886e699-6e49-42ff-bda9-75073d129647.png",  # Prince of Persia: The Sands of Time (600x900)
    "50451642403": "https://images.launchbox-app.com/9510fbe4-7eb1-4f03-ae55-0e98cf6cd4f5.jpg",  # Tom Clancy's EndWar (PC)
    "46451465832": "https://images.launchbox-app.com/506eb11d-ac50-425d-8baa-fff6c9a5eb05.png",  # Ghost Recon: Future Soldier (600x900)
    "51951494446": "https://images.launchbox-app.com/c4007fff-9166-4389-83b6-e338c2278a29.jpg",  # Silent Hill 2 (2001)
    "43126428522": "https://images.launchbox-app.com/2c221942-26c8-4f57-a4f0-12cbb0e38b65.jpg",  # PC Building Simulator 2 (1200x1600)
    "45851451218": "https://images.launchbox-app.com/2da774ab-523b-4b1b-aa9d-a6cbcd2be311.jpg",  # Ghost Recon Advanced Warfighter (PC)
    "48751465909": "https://images.launchbox-app.com/6e2310ad-e78b-418c-82c2-569f2c76a5f4.png",  # Spider-Man: Shattered Dimensions (600x900)
    "48351456019": "https://images.launchbox-app.com/bfd7fcfd-2a3b-4b08-8555-6bd346d34f1d.jpg",  # Medal of Honor: Warfighter (PC)
    "49751465912": "https://images.launchbox-app.com/33f9e5ea-06b6-4dc0-9fbb-d84080372017.jpg",  # Need for Speed: Carbon
    "41926428506": "https://images.launchbox-app.com/bb59e9da-3d96-4ba4-8567-9b40c31c47f3.jpg",  # Syndicate (2012, PC)
    "48851662338": "https://images.launchbox-app.com/49348ba9-029d-4351-863b-9b6ad39cae80.jpg",  # Halo Wars 2 (1440x2160)
    "48751465856": "https://images.launchbox-app.com/de7c7b0d-3647-48e4-aabf-6c174ec5f82e.jpg",  # KINGDOM HEARTS Melody of Memory (1440x2160)
    # 12 target remake posters (borderless exact 2:3 / clean PC box art)
    "49751465937": "https://images.launchbox-app.com/5b3ea34e-ce2e-45f3-9755-8588278ae44c.png",  # The Amazing Spider-Man (600x900)
    "50001647093": "https://images.launchbox-app.com/d9f31a21-188b-47db-95e6-6d2ef0bd339b.jpg",  # Assassin's Creed III Remastered (800x1200)
    "50151436105": "https://images.launchbox-app.com/9cac8be7-0c2c-419a-8b0f-4dfc5bad5004.jpg",  # Call of Duty: Modern Warfare Remastered (600x900)
    "50951656254": "https://images.launchbox-app.com/7699d89c-d52b-4788-8508-f3598dfff9d3.png",  # FINAL FANTASY XIII-2 (600x900)
    "51151642427": "https://images.launchbox-app.com/r2_8f3d7a59-8d42-4b4e-8d53-ea7e115a6d5a.jpg",  # Driver: San Francisco (PC 775x1090)
    "51801445707": "https://images.launchbox-app.com/b5dc4c0b-5ff7-4ef2-b97a-2e447919b13f.png",  # Call of Duty: MW2 Campaign Remastered (600x900)
    # 158 batch verified clean posters
    "57801445813": "https://images.launchbox-app.com/8735fd8c-a948-4a2c-9a15-9de5c3941fae.png",  # Rainbow Six 3: Raven Shield (600x900)
    "56351445659": "https://images.launchbox-app.com/4a8dd5e1-48d5-4343-b4ff-2f6ac56d81b3.jpg",  # Splinter Cell: Blacklist (600x900)
    "56351445663": "https://images.launchbox-app.com/f698c893-0ee3-4c4d-9d4d-205730abb63a.jpg",  # Splinter Cell: Double Agent (PC 3045x4286)
    "57451445645": "https://images.launchbox-app.com/39e6a360-a598-4df9-b5df-bd2307294d3c.png",  # Dynasty Warriors 9 (600x900)
    "57551445622": "https://images.launchbox-app.com/0ce6c2fd-0d25-42a7-9b5f-60b61a704b81.jpg",  # Ace Combat: Assault Horizon EE (1050x1575 2:3 borderless)
    "57751445876": "https://images.launchbox-app.com/r2_d2f93ed6-7689-42dc-8b75-cc501a5bd981.png",  # Splinter Cell 1 (600x900)
    "57851445638": "https://images.launchbox-app.com/d7e62391-fe3c-4336-9971-42ce9c64f4f8.jpg",  # Split/Second (1280x1804)
    "55851647050": "https://images.launchbox-app.com/bc3fb512-1fb8-4d10-8007-51ba5cc8c7c3.jpg",  # Gears of War 4 (720x1080)
    "55861376979": "https://images.launchbox-app.com/387cf22d-48cd-4c4c-aa39-aa5182501c64.jpg",  # Plants vs Zombies: Garden Warfare (720x1080)
    "57851445631": "https://images.launchbox-app.com/ba02357a-2f18-4e82-8cd9-7dc8ac1323e4.jpg",  # Alan Wake Remastered (1440x2160)
    "58066038045": "https://images.launchbox-app.com/r2_527f07cd-54bd-4911-a8a7-a39abe356982.jpg",  # X-Men Origins: Wolverine (1527x1758)
}
MANUAL_BG_URL_MAP = {
    "46951465968": "https://images.launchbox-app.com/615a05a8-3836-4e80-bf82-0bca283899d7.jpg",  # Splinter Cell: Chaos Theory (1920x1080)
    "48901465643": "https://images.launchbox-app.com/53f98784-4cc3-41bb-b397-f74a77a7ccdd.jpg",  # TimeShift (1366x768)
    "48901465648": "https://images.launchbox-app.com/e4234795-af27-4612-a689-d9117f2e8fce.jpg",  # Prince of Persia: The Sands of Time (1920x1080)
    "50451642403": "https://images.launchbox-app.com/r2_40697782-2f37-4665-b222-db798ec98153.jpg",  # Tom Clancy's EndWar (1920x1280)
    "46451465832": "https://images.launchbox-app.com/31fbda89-37b7-4c13-9ca2-0ad192b0201f.jpg",  # Ghost Recon: Future Soldier (1920x1080)
    "51951494446": "https://images.launchbox-app.com/713b1f3c-950b-47c7-b7ba-8ac1122b0c0c.jpg",  # Silent Hill 2 (2001, 1920x1080)
    "45851451218": "https://images.launchbox-app.com/5038dbd3-6728-4583-8c91-f41f2a6e9bdd.jpg",  # Ghost Recon Advanced Warfighter (1920x1080)
    "48751465909": "https://images.launchbox-app.com/a18dd06a-be6b-4d8b-9f48-c576cc811c68.jpg",  # Spider-Man: Shattered Dimensions (1920x1080)
    "48351456019": "https://images.launchbox-app.com/856cb270-2cce-40a9-9266-71e8eecf97eb.jpg",  # Medal of Honor: Warfighter (1920x1080)
    "51801445707": "https://images.launchbox-app.com/e900c08f-6bab-41e2-b4ca-cb35521a0248.jpg",  # Call of Duty: MW2 Remastered (1920x1080)
    "50701445604": "https://images.launchbox-app.com/0fceaeb9-6c0f-4ad3-93eb-084dff6d53e2.jpg",  # Spider-Man: Web of Shadows (1920x1080)
    "49751465912": "https://images.launchbox-app.com/34f476e3-6d25-4aa8-b777-1171d54465dc.jpg",  # Need for Speed: Carbon (1920x1080)
    "41926428506": "https://images.launchbox-app.com/r2_eebcf7b1-58b2-48c3-b97d-4d8b977592a4.jpg",  # Syndicate (2012, 1920x1080)
    "48851662338": "https://images.launchbox-app.com/r2_25e00268-3160-4bad-b18a-112ee387d798.jpg",  # Halo Wars 2 (3556x2000)
    "48751465856": "https://images.launchbox-app.com/bcc67c5b-16b6-4b6c-b2d1-22c9c5b733e8.jpg",  # KINGDOM HEARTS Melody of Memory (1920x1080)
    "45101451130": "https://images.launchbox-app.com/11f31490-2a6f-4424-b179-a2c535636fdb.jpg",  # FINAL FANTASY I-VI Bundle (clean pixel art fanart)
    # 12 target remake clean UI-free gameplay / fanart backgrounds
    "48911396879": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/3357650/8913ab7128c72ddd1b407c274e9615b2f6e658a2/ss_8913ab7128c72ddd1b407c274e9615b2f6e658a2.1920x1080.jpg?t=1797909207",  # PRAGMATA gameplay #2
    "49451465961": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1332010/ss_e8f0cbd5efdba352e89c4cfcee3fe991a1e1be8a.1920x1080.jpg?t=1785424330",  # Stray neon alley #0
    "49751465937": "https://images.launchbox-app.com/a77e958b-0cd4-4beb-bb19-4c8cac54df42.jpg",  # The Amazing Spider-Man (3840x2160)
    "50001647093": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/911400/ss_63cd3caea8cbe8881aadd73a98a334a77d320f3a.1920x1080.jpg?t=1786631735",  # AC3 Remastered forest leap #1
    "50051431266": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/838380/ss_66a519981ec336cbb3f3f1b8bdf4daddcd7426e4.1920x1080.jpg?t=1781139571",  # DOA 6 stage #4
    "50151436105": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/393080/ss_e038703be57131b2a3535015dadcba7e603e7baf.1920x1080.jpg?t=1780963789",  # CoD MWR sniper #3
    "50951656254": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/292140/ss_31b718794f7b5a11debc272c4e2bd7455da45094.1920x1080.jpg?t=1775177243",  # FF XIII-2 #1
    "51151642427": "https://images.launchbox-app.com/f7eaac19-9cb8-4a02-bfa0-549699318874.jpg",  # Driver: San Francisco (1920x1080)
    "53151496802": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1388590/ss_d6b56425a0f2c950cc2d5b37569d39891978ea6e.1920x1080.jpg?t=1781263976",  # Yakuza 6 Onomichi street #5
    "53401445675": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/2400430/ss_f28e98c1aac68d0ba025cf8e327025f906050069.1920x1080.jpg?t=1757478014",  # Capcom FC 2 Power Stone #3
    "53401445702": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/42680/ss_9f1fa5b5127f5d079baeed252c9f951d504f5f8d.1920x1080.jpg?t=1788479870",  # CoD MW3 urban combat #0
    # 158 batch verified clean UI-free fanart backgrounds
    "57801445813": "https://images.launchbox-app.com/6ad07678-1b53-4782-bdf3-0dc0070dd639.jpg",  # Rainbow Six 3: Raven Shield (1366x768)
    "56351445659": "https://images.launchbox-app.com/f348c06b-303f-47cc-bda5-19052b31395d.jpg",  # Splinter Cell: Blacklist (1920x1080)
    "56351445663": "https://images.launchbox-app.com/r2_e46237cd-ab8f-48d6-9d76-445bc7525636.jpg",  # Splinter Cell: Double Agent (3840x2160)
    "57451445645": "https://images.launchbox-app.com/fb1f60db-d637-4076-81b2-d6abc49689e2.jpg",  # Dynasty Warriors 9 (1920x1080)
    "57551445622": "https://images.launchbox-app.com/b6356a7d-0c2c-4954-93ab-dc6619ab74d5.jpg",  # Ace Combat: Assault Horizon (1920x1080)
    "57751445876": "https://images.launchbox-app.com/r2_0c0c314b-c1a0-4408-9a77-951e2f385452.jpg",  # Splinter Cell 1 (2560x1440)
    "55851647050": "https://images.launchbox-app.com/eaa537d2-58a3-4570-bc0d-8a286659889b.jpg",  # Gears of War 4 (825x463)
    "55861376979": "https://images.launchbox-app.com/589347a4-3754-4db9-9743-b7545304c41d.jpg",  # Plants vs Zombies: Garden Warfare (1920x1080)
    "57851445631": "https://images.launchbox-app.com/r2_6c78e2ce-113f-4659-97c7-c703cfb43dc9.jpg",  # Alan Wake Remastered (3840x2160)
    "58066038045": "https://images.launchbox-app.com/d4823e09-b59b-4477-bd37-732b09e4b369.jpg",  # X-Men Origins: Wolverine (1920x1080)
    "55001637365": "https://images.launchbox-app.com/r2_383dd052-4bb9-458f-8145-89c148093768.png",  # Starship Troopers: Terran Command (1438x810)
    # 18 target remake verified clean UI-free gameplay / hero backgrounds
    "53451496897": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1190000/ss_2580e6de172fa14d2530a6ad774d05146017af5a.1920x1080.jpg?t=1797604480",  # Car Mechanic Simulator 2021 #4
    "54154067313": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1693980/ss_06f8cc8ad27e53078b09df03c5c3fb1c75459960.1920x1080.jpg?t=1777396576",  # Dead Space Remake #1
    "54416040221": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/2050650/ss_0554b945aafc847d55f780f7968de00aafa968a3.1920x1080.jpg?t=1772502922",  # Resident Evil 4 Remake #2
    "54801725319": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/33230/ss_d3967a58038cc5e59332bb0043ab1ca343112bc6.1920x1080.jpg?t=1794343819",  # Assassin's Creed II #1
    "55201637325": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/612880/ss_3abc2dfc77f8bb39eb36bf37eef23b1ab021a554.1920x1080.jpg?t=1750784115",  # Wolfenstein II #1
    "55201637342": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/287290/ss_4977dc5b787f0818b06d1f3589858dce1ad358eb.1920x1080.jpg?t=1769125412",  # RE Revelations 2 #2
    "55751646991": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1877020/ss_dfd242d7a2fb85e715cbc1a70b0f1b8e5f30f611.1920x1080.jpg?t=1734085250",  # JJK Cursed Clash #3
    "56561380571": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/3265700/baf02b93170c9ca0b0e6b28be34b04a77009213d/library_hero.jpg?t=1776925935",  # Vampire Crawlers hero (clean, zero HUD)
    "56951647028": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1235140/ss_d8bcb8c72368ec09506d3a60d42ff2a1901e39f7.1920x1080.jpg?t=1797348774",  # Yakuza: Like a Dragon #1
    "56951647029": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/2478970/ss_473d64db7b83d6eaf8d47cadec83dd55bc1e9b5e.1920x1080.jpg?t=1788752575",  # Tomb Raider I-III Remastered #1
    "57151646996": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/7000/0000001596.1920x1080.jpg?t=1729009388",  # Tomb Raider: Legend #4
    "57351436002": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1627720/ss_436fc8fb935dbdb2fb3d98e191633264ce5c94ce.1920x1080.jpg?t=1794963244",  # Lies of P #5
    "57904071649": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/2988580/b92821648eddca5730924df55d73f502972bb021/ss_b92821648eddca5730924df55d73f502972bb021.1920x1080.jpg?t=1797249668",  # Yakuza 0 Director's Cut #3
    "58051445626": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/22300/0000006114.1920x1080.jpg?t=1732208474",  # Fallout 3 #2
    "58051445635": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/2492040/ss_c4fd040c094d08dfe6ade1f140b4e10db4dba466.1920x1080.jpg?t=1796175627",  # Fatal Fury: CotW #3
    "58066038046": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/1091500/ss_b529b0abc43f55fc23fe8058eddb6e37c9629a6a.1920x1080.jpg?t=1794474878",  # Cyberpunk 2077 #2
    "58066038048": "https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/3489700/ss_1ae903bf4153fa2c2b3ee4381eb355532ba79eab.1920x1080.jpg?t=1776466244",  # Stellar Blade #2
}

# Teks & Branding Cover
SUBTITLE_TEXT = "MASUK LIBRARY"
BADGE_TEXT = "STEAM"
SHOP_LINE_1 = "JOSHUA"
SHOP_LINE_2 = "GAMING SHOP"

# Struktur Kolom File Shopee Media Info
START_ROW = 7
COL_ID = 1             # Kolom A: Kode Produk
COL_NAME = 3           # Kolom C: Nama Produk
COL_CATEGORY = 4       # Kolom D: Kategori
COL_COVER = 5          # Kolom E: Foto Sampul
COL_SCREENSHOTS = list(range(6, 14))  # Kolom F-M: Foto Produk 1 s/d 8

# ID Produk yang otomatis di-skip (non-game / etalase khusus)
SKIP_IDS = {
    "52523005577",  # Google Gemini AI Plus 6 Bulan Akun Pribadi
    "45373089274",  # Google Gemini AI Pro 3 Bulan Akun Pribadi
    "46454230051",  # REQUEST GAME - joshuagamingshop
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}

os.makedirs(OUTPUT_DIR, exist_ok=True)


# ==============================================================================
# 1. LOADER EXCEL SHOPEE (FIX BUG activePane="bottom_left" DI OPENPYXL)
# ==============================================================================
def load_shopee_workbook(path):
    """Membuka template Excel Shopee tanpa error XML activePane pada openpyxl."""
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                text = text.replace('activePane="bottom_left"', 'activePane="bottomLeft"')
                text = text.replace('activePane="bottom_right"', 'activePane="bottomRight"')
                text = text.replace('activePane="top_left"', 'activePane="topLeft"')
                text = text.replace('activePane="top_right"', 'activePane="topRight"')
                data = text.encode("utf-8")
            zout.writestr(item, data)
    buf.seek(0)
    return openpyxl.load_workbook(buf)


# ==============================================================================
# 2. PEMBERSIHAN JUDUL & SMART QUERY STEAM
# ==============================================================================
EDITION_PATTERN = re.compile(
    r"\b("
    r"director'?s\s+cut|enhanced\s+edition|definitive\s+edition|remastered|"
    r"complete\s+edition|ultimate\s+edition|deluxe\s+edition|gold\s+edition|"
    r"special\s+edition|anniversary\s+edition|history\s+edition|digital\s+deluxe|"
    r"game\s+of\s+the\s+year|goty|hd\s+remaster|hd\s+collection|remake"
    r")\b",
    flags=re.IGNORECASE,
)

BANNED_STEAM_WORDS = {
    "soundtrack", "ost", "demo", "dlc", "season pass", "artbook", "wallpaper",
    "playtest", "beta", "prologue", "server", "editor", "in-game editor", "sdk",
    "sound test", "telemetry", "touch", "weapon stash", "deluxe pack",
    "untold scenarios", "expansion", "upgrade", "costume", "skin", "music",
}


def norm_title(s):
    s = str(s).lower()
    s = re.sub(r"[™®©:;\-–—'\"’‘.,!?()+/&]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def bersihkan_judul(raw_title):
    """
    Mengembalikan (display_title, search_queries):
    - display_title : Judul rapi untuk ditulis di cover (tanpa '- PC Game' & '(Hypervisor)').
    - search_queries: Daftar variasi query berurutan agar pencarian Steam jauh lebih akurat.
    """
    teks = str(raw_title).strip()
    teks = re.sub(r"\s*-\s*PC\s*(Game|Port)\s*$", "", teks, flags=re.IGNORECASE)
    teks = re.sub(r"\s*\(Hypervisor\)\s*", " ", teks, flags=re.IGNORECASE)
    display_title = re.sub(r"\s+", " ", teks).strip()

    base = display_title.split("/")[0].strip()
    base = re.sub(r"\s*\((Classic|\d{4})\)\s*", " ", base, flags=re.IGNORECASE)
    base = re.sub(r"\s+", " ", base).strip()

    queries = []
    if base:
        queries.append(base)

    # Fallback 1: hapus embel-embel edisi
    no_edition = EDITION_PATTERN.sub("", base)
    no_edition = re.sub(r"[:\-–—]+\s*$", "", no_edition)
    no_edition = re.sub(r"\s+", " ", no_edition).strip()
    if no_edition and no_edition not in queries:
        queries.append(no_edition)

    # Fallback 2: jika judul sangat panjang (>4 kata), coba 3 kata pertama
    words = no_edition.split()
    if len(words) > 4:
        short_q = " ".join(words[:3])
        if short_q not in queries:
            queries.append(short_q)

    return display_title, queries


# ==============================================================================
# 3. AUTO-TRIM LETTERBOX, HUD SAFE-ZONE CROP & CLEAN GAMEPLAY SCORING
# ==============================================================================
def trim_letterbox(img, std_thresh=11.0, diff_thresh=20.0, max_crop_ratio=0.38):
    """Memotong otomatis bar abu-abu/hitam/putih (letterbox padding) pada sisi luar gambar."""
    rgb = img.convert("RGB")
    w, h = rgb.size
    scale = min(1.0, 300.0 / max(w, h))
    sw, sh = max(1, int(w * scale)), max(1, int(h * scale))
    small = rgb.resize((sw, sh), Image.Resampling.BILINEAR)
    arr = np.asarray(small, dtype=np.float32)

    def is_uniform(line, ref):
        std = float(np.max(np.std(line, axis=0)))
        diff = float(np.max(np.abs(np.mean(line, axis=0) - ref)))
        return std < std_thresh and diff < diff_thresh

    top = 0
    ref_top = np.mean(arr[0, :, :], axis=0)
    if float(np.max(np.std(arr[0, :, :], axis=0))) < std_thresh:
        for y in range(int(sh * max_crop_ratio)):
            if is_uniform(arr[y, :, :], ref_top):
                top = y + 1
            else:
                break

    bottom = sh
    ref_bot = np.mean(arr[-1, :, :], axis=0)
    if float(np.max(np.std(arr[-1, :, :], axis=0))) < std_thresh:
        for y in range(sh - 1, int(sh * (1.0 - max_crop_ratio)), -1):
            if is_uniform(arr[y, :, :], ref_bot):
                bottom = y
            else:
                break

    left = 0
    ref_left = np.mean(arr[:, 0, :], axis=0)
    if float(np.max(np.std(arr[:, 0, :], axis=0))) < std_thresh:
        for x in range(int(sw * max_crop_ratio)):
            if is_uniform(arr[:, x, :], ref_left):
                left = x + 1
            else:
                break

    right = sw
    ref_right = np.mean(arr[:, -1, :], axis=0)
    if float(np.max(np.std(arr[:, -1, :], axis=0))) < std_thresh:
        for x in range(sw - 1, int(sw * (1.0 - max_crop_ratio)), -1):
            if is_uniform(arr[:, x, :], ref_right):
                right = x
            else:
                break

    c_left = int((left / sw) * w) + (4 if left > 0 else 0)
    c_top = int((top / sh) * h) + (4 if top > 0 else 0)
    c_right = int((right / sw) * w) - (4 if right < sw else 0)
    c_bottom = int((bottom / sh) * h) - (4 if bottom < sh else 0)

    if c_right - c_left < w * 0.40 or c_bottom - c_top < h * 0.35:
        return rgb
    return rgb.crop((c_left, c_top, c_right, c_bottom))


def crop_hud_safe_zone(img, top_pct=0.11, bottom_pct=0.14, left_pct=0.08, right_pct=0.08):
    """
    Memotong area pinggir tempat HUD / minimap / health bar / subtitle biasanya berada.
    Hanya diterapkan pada background gameplay screenshot (bukan poster vertikal).
    """
    rgb = trim_letterbox(img)
    w, h = rgb.size
    if w < 400 or h < 250:
        return rgb
    x1 = int(w * left_pct)
    y1 = int(h * top_pct)
    x2 = int(w * (1.0 - right_pct))
    y2 = int(h * (1.0 - bottom_pct))
    if x2 - x1 < 300 or y2 - y1 < 200:
        return rgb
    return rgb.crop((x1, y1, x2, y2))


def score_clean_gameplay(img):
    """
    Memberi skor kualitas screenshot untuk background (semakin tinggi = semakin bersih dari UI/HUD).
    Menghukum:
    - Frame terlalu gelap (loading screen / logo di layar hitam) atau terlalu putih
    - Banyak teks/edge tajam horizontal di area subtitle (bawah) & header (atas)
    - Kotak kontras tinggi/terang di 4 sudut (minimap, health bar, skor)
    - Saturasi berlebih / menu kotak solid
    """
    rgb = img.convert("RGB")
    w, h = rgb.size
    small = rgb.resize((320, 180), Image.Resampling.BILINEAR)
    arr = np.asarray(small, dtype=np.float32)
    gray = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]

    mean_luma = float(np.mean(gray))
    std_luma = float(np.std(gray))

    # Reject / heavy penalty for black loading screens or white title cards
    score = 0.0
    if mean_luma < 22 or mean_luma > 225:
        score -= 100.0
    elif 45 <= mean_luma <= 155:
        score += 20.0
    else:
        score += 8.0

    # Good cinematic dynamic range
    score += min(25.0, std_luma * 0.45)

    # Prefer widescreen landscape images
    ratio = w / max(1, h)
    if 1.5 <= ratio <= 2.1:
        score += 18.0
    elif 1.25 <= ratio <= 2.5:
        score += 8.0
    else:
        score -= 25.0

    # High resolution bonus
    if w >= 1280:
        score += 12.0
    elif w >= 900:
        score += 6.0

    # Edge / gradient energy map (UI text & HUD boxes create sharp high-contrast edges)
    gx = np.abs(np.diff(gray, axis=1, prepend=gray[:, :1]))
    gy = np.abs(np.diff(gray, axis=0, prepend=gray[:1, :]))
    edges = gx + gy
    center_edge = float(np.mean(edges[45:135, 64:256])) + 1e-5

    # Check 4 HUD corner zones + top header / bottom subtitle / side panel zones
    tl = float(np.mean(edges[0:38, 0:82]))
    tr = float(np.mean(edges[0:38, 238:320]))
    bl = float(np.mean(edges[136:180, 0:82]))
    br = float(np.mean(edges[136:180, 238:320]))
    top_zone = float(np.mean(edges[0:34, 60:260]))
    sub_zone = float(np.mean(edges[138:176, 60:260]))
    left_panel = float(np.mean(edges[28:152, 0:46]))
    right_panel = float(np.mean(edges[28:152, 274:320]))

    # Ratio of edge density in HUD zones compared to center (high = likely UI/text)
    corner_ratio = (tl + tr + bl + br) / (4.0 * center_edge)
    sub_ratio = sub_zone / center_edge
    top_ratio = top_zone / center_edge
    side_ratio = max(left_panel, right_panel) / center_edge
    score -= max(0.0, corner_ratio - 0.88) * 34.0
    score -= max(0.0, sub_ratio - 0.98) * 38.0
    score -= max(0.0, top_ratio - 1.00) * 24.0
    score -= max(0.0, side_ratio - 1.08) * 22.0

    # Detect ultra-bright white text pixels in bottom/top/side strips (subtitles / menu bars / HUD numbers)
    bottom_white = float(np.mean(gray[140:176, 40:280] > 225))
    top_white = float(np.mean(gray[0:34, 0:320] > 225))
    side_white = float(np.mean(gray[34:140, 0:40] > 225)) + float(np.mean(gray[34:140, 280:320] > 225))
    score -= (bottom_white + top_white) * 120.0
    score -= side_white * 60.0

    # Detect flat solid UI panels or saturated HUD badges in corners
    sat = np.max(arr, axis=2) - np.min(arr, axis=2)
    corner_sat = float(np.mean(sat[138:178, 0:90])) + float(np.mean(sat[0:36, 230:320]))
    if corner_sat > 125:
        score -= 14.0

    # Detect dark opaque UI panel bars at top/bottom/sides (low std & dark luma vs brighter center)
    center_luma = float(np.mean(gray[45:135, 64:256]))
    top_bar = float(np.std(gray[0:22, 20:300])) < 14.0 and float(np.mean(gray[0:22, 20:300])) < center_luma * 0.55
    bot_bar = float(np.std(gray[158:180, 20:300])) < 14.0 and float(np.mean(gray[158:180, 20:300])) < center_luma * 0.55
    if top_bar or bot_bar:
        score -= 18.0

    return score


def _first_run(indices):
    if not indices:
        return []
    run = [indices[0]]
    for idx in indices[1:]:
        if idx <= run[-1] + 2:
            run.append(idx)
        else:
            break
    return run


def _last_run(indices):
    if not indices:
        return []
    run = [indices[-1]]
    for idx in reversed(indices[:-1]):
        if idx >= run[-1] - 2:
            run.append(idx)
        else:
            break
    return list(reversed(run))


def extract_inner_poster(old_cov):
    """Deteksi border putih pada cover lama dan crop tepat di DALAMNYA (anti double border)."""
    rgb = old_cov.convert("RGB")
    w, h = rgb.size
    small = rgb.resize((400, 400), Image.Resampling.BILINEAR)
    px = small.load()

    def is_white(x, y):
        r, g, b = px[x, y]
        return r > 180 and g > 180 and b > 180

    row_white = [sum(1 for x in range(10, 260) if is_white(x, y)) for y in range(400)]
    col_white = [sum(1 for y in range(50, 370) if is_white(x, y)) for x in range(400)]

    top_run = _first_run([y for y in range(40, 150) if row_white[y] > 120])
    bot_run = _last_run([y for y in range(260, 385) if row_white[y] > 120])
    left_run = _first_run([x for x in range(10, 100) if col_white[x] > 140])
    right_run = _last_run([x for x in range(140, 270) if col_white[x] > 140])

    if top_run and bot_run and left_run and right_run:
        y1 = top_run[-1] + 4
        y2 = bot_run[0] - 4
        x1 = left_run[-1] + 4
        x2 = right_run[0] - 4
        if x2 - x1 > 80 and y2 - y1 > 100:
            return rgb.crop((
                int((x1 / 400) * w),
                int((y1 / 400) * h),
                int((x2 / 400) * w),
                int((y2 / 400) * h),
            ))

    return rgb.crop((int(w * 0.08), int(h * 0.24), int(w * 0.51), int(h * 0.82)))


# ==============================================================================
# 4. PENGAMBILAN GAMBAR (AKURAT, BEBAS UI, POSTER 2:3 UTUH TANPA CROP TEKS)
# ==============================================================================
def download_image(url, timeout=10, mode="RGB"):
    if not url:
        return None
    try:
        resp = requests.get(str(url).strip(), headers=HEADERS, timeout=timeout)
        if resp.status_code == 200 and len(resp.content) > 1500:
            img = Image.open(io.BytesIO(resp.content))
            if mode == "RGBA":
                return img.convert("RGBA")
            return img.convert("RGB")
    except Exception:
        return None
    return None


def find_steam_appid(search_queries, sku=None):
    """
    Mencari AppID Steam secara akurat:
    - Cek NON_STEAM_IDS & MANUAL_APPID_MAP terlebih dahulu.
    - Hindari Soundtrack, DLC, Demo, In-Game Editor, Touch, Telemetry, dll.
    - Verifikasi skor kecocokan judul & tipe appdetails == 'game'.
    """
    if sku in NON_STEAM_IDS:
        return None
    if sku in MANUAL_APPID_MAP:
        return MANUAL_APPID_MAP[sku]

    best_id = None
    best_score = -999

    for q in search_queries:
        qn = norm_title(q)
        qtoks = set(qn.split())
        if not qtoks:
            continue
        try:
            url = (
                f"https://store.steampowered.com/api/storesearch/"
                f"?term={requests.utils.quote(q)}&cc=US&l=en"
            )
            res = requests.get(url, headers=HEADERS, timeout=10).json()
            items = res.get("items", [])
        except Exception:
            continue

        for idx, it in enumerate(items[:10]):
            name = it.get("name", "")
            nn = norm_title(name)
            ntoks = set(nn.split())
            if not ntoks:
                continue

            inter = len(qtoks & ntoks)
            if inter == 0:
                continue
            extra = len(ntoks - qtoks)
            missing = len(qtoks - ntoks)
            sc = inter * 12 - extra * 5 - missing * 7 - idx * 0.25

            if nn == qn:
                sc += 120
            elif qn in nn and extra <= 2:
                sc += 25

            for bw in BANNED_STEAM_WORDS:
                if bw in nn and bw not in qn:
                    sc -= 80

            if sc > best_score:
                best_score = sc
                best_id = it["id"]

        if best_score >= 100:
            break

    # Jangan terima kecocokan yang sangat lemah (menghindari salah game seperti "Syndicate" -> "Stealth Syndicate")
    if best_id is None or best_score < 12:
        return None
    return best_id


def compose_hero_logo_poster(hero_img, logo_img, target_w=600, target_h=900):
    """
    Membuat poster vertikal 2:3 dari library_hero.jpg + logo.png transparan Steam
    jika poster vertikal resmi tidak tersedia.
    """
    poster = ImageOps.fit(hero_img.convert("RGB"), (target_w, target_h), method=Image.Resampling.LANCZOS)
    # Vignette gelap halus agar logo terbaca sangat jelas
    overlay = Image.new("RGBA", (target_w, target_h), (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    for y in range(int(target_h * 0.45), target_h):
        t = (y - target_h * 0.45) / (target_h * 0.55)
        alpha = int(175 * (t ** 1.4))
        od.line([(0, y), (target_w, y)], fill=(0, 0, 0, alpha))
    comp = Image.alpha_composite(poster.convert("RGBA"), overlay)

    if logo_img is not None:
        logo = logo_img.convert("RGBA")
        # Trim transparent padding around logo
        bbox = logo.getbbox()
        if bbox:
            logo = logo.crop(bbox)
        max_lw = int(target_w * 0.84)
        max_lh = int(target_h * 0.34)
        lw, lh = logo.size
        scale = min(max_lw / max(1, lw), max_lh / max(1, lh))
        nw, nh = max(1, int(lw * scale)), max(1, int(lh * scale))
        logo_resized = logo.resize((nw, nh), Image.Resampling.LANCZOS)
        lx = (target_w - nw) // 2
        ly = target_h - nh - int(target_h * 0.08)
        comp.alpha_composite(logo_resized, (lx, ly))

    return comp.convert("RGB")


def fetch_ddg_images(query, max_results=10, prefer_portrait=False):
    """Mencari gambar via DuckDuckGo dan mengurutkannya berdasarkan orientasi & resolusi."""
    if DDGS is None or not query:
        return []
    out = []
    try:
        with DDGS() as ddgs:
            results = list(ddgs.images(query, max_results=max_results))
        for item in results:
            url = item.get("image", "")
            if not url or not url.startswith("http"):
                continue
            low = url.lower()
            # Skip known watermarked/low-quality/wiki-icon domains
            if any(bad in low for bad in ["watermark", "shutterstock", "getty", "istock", "alamy", "dreamstime"]):
                continue
            iw = item.get("width") or 0
            ih = item.get("height") or 0
            if prefer_portrait and iw and ih:
                ratio = iw / max(1, ih)
                if ratio > 0.92 or ratio < 0.48:
                    continue
            elif not prefer_portrait and iw and ih:
                ratio = iw / max(1, ih)
                if ratio < 1.2:
                    continue
            out.append(url)
    except Exception:
        return []
    return out


def get_steam_browse_assets(app_id):
    """
    Mengambil URL aset resmi Steam terbaru (termasuk URL ber-hash seperti library_capsule_2x.jpg
    dan library_hero.jpg) melalui API IStoreBrowseService/GetItems/v1/.
    """
    posters = []
    heroes = []
    logos = []
    try:
        r = requests.get(
            "https://api.steampowered.com/IStoreBrowseService/GetItems/v1/",
            params={
                "input_json": json.dumps({
                    "ids": [{"appid": int(app_id)}],
                    "context": {"language": "english", "country_code": "US"},
                    "data_request": {"include_assets": True},
                })
            },
            headers=HEADERS,
            timeout=10,
        ).json()
        items = r.get("response", {}).get("store_items", [])
        if not items:
            return posters, heroes, logos
        assets = items[0].get("assets", {})
        fmt = assets.get("asset_url_format", "")
        if not fmt:
            return posters, heroes, logos

        def make_url(rel):
            if not rel:
                return None
            return "https://shared.akamai.steamstatic.com/store_item_assets/" + fmt.replace("${FILENAME}", rel)

        for k in ("library_capsule_2x", "library_capsule"):
            u = make_url(assets.get(k))
            if u:
                posters.append(u)
        u_hero = make_url(assets.get("library_hero"))
        if u_hero:
            heroes.append(u_hero)
        u_logo = make_url(assets.get("library_logo"))
        if u_logo:
            logos.append(u_logo)
    except Exception:
        pass
    return posters, heroes, logos


def fetch_game_images(search_queries, screenshot_urls, old_cover_url, sku=None, display_title=""):
    """
    Prioritas:
    POSTER:
      1. Steam library_600x800_2x.jpg / 600x800.jpg / IStoreBrowseService library_capsule_2x / library_600x900
      2. Komposit library_hero.jpg + logo.png transparan Steam
      3. DuckDuckGo official vertical box art / cover art
      4. Crop presisi border dalam cover lama Shopee (opsi terakhir)
    BACKGROUND (bebas UI/HUD):
      1. Seleksi kandidat screenshot gameplay asli Steam (skor kebersihan HUD) + HUD safe-zone crop
      2. library_hero.jpg / background_raw Steam (bersih tanpa UI)
      3. DuckDuckGo clean gameplay / wallpaper tanpa teks + HUD safe-zone crop
      4. Shopee CDN (Kolom F-M) yang di-trim & di-crop HUD safe-zone
    """
    poster_img = None
    bg_img = None
    poster_source = "none"
    bg_source = "none"

    if sku in MANUAL_POSTER_URL_MAP:
        fetched = download_image(MANUAL_POSTER_URL_MAP[sku], timeout=12)
        if fetched is not None:
            poster_img = fetched
            poster_source = "manual_poster"

    if sku in MANUAL_BG_URL_MAP:
        bg_url = MANUAL_BG_URL_MAP[sku]
        fetched = download_image(bg_url, timeout=12)
        if fetched is not None:
            if "steamstatic.com" in bg_url and "library_hero" not in bg_url:
                bg_img = crop_hud_safe_zone(fetched)
                bg_source = "manual_bg_ss"
            else:
                bg_img = trim_letterbox(fetched)
                bg_source = "manual_bg"

    if poster_img is not None and bg_img is not None:
        return poster_img, bg_img, MANUAL_APPID_MAP.get(sku), poster_source, bg_source

    app_id = find_steam_appid(search_queries, sku=sku)
    hero_img = None
    logo_img = None

    if app_id:
        browse_posters, browse_heroes, browse_logos = get_steam_browse_assets(app_id)

        # 1. Poster vertikal resmi 2:3 Steam (library_600x900_2x.jpg / library_600x900.jpg / hashed capsule_2x)
        if poster_img is None:
            poster_candidates = [
                *browse_posters,
                f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/library_600x900_2x.jpg",
                f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/library_600x900.jpg",
                f"https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/{app_id}/library_600x900_2x.jpg",
                f"https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/{app_id}/library_600x900.jpg",
            ]
            for p_url in poster_candidates:
                fetched = download_image(p_url)
                if fetched is not None:
                    poster_img = fetched
                    poster_source = f"steam_poster({app_id})"
                    break

        # Ambil hero & logo (berguna untuk fallback poster maupun fallback bg bersih tanpa UI)
        if (poster_img is None) or (bg_img is None):
            for h_url in [
                *browse_heroes,
                f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/library_hero.jpg",
                f"https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/{app_id}/library_hero.jpg",
            ]:
                hero_img = download_image(h_url)
                if hero_img is not None:
                    break
        if poster_img is None:
            for l_url in [
                *browse_logos,
                f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/logo.png",
                f"https://shared.akamai.steamstatic.com/store_item_assets/steam/apps/{app_id}/logo.png",
            ]:
                logo_img = download_image(l_url, mode="RGBA")
                if logo_img is not None:
                    break

        if poster_img is None and hero_img is not None and logo_img is not None:
            poster_img = compose_hero_logo_poster(hero_img, logo_img, 600, 900)
            poster_source = f"steam_hero_logo({app_id})"

        # Game manajemen/strategi/olahraga sering punya screenshot penuh menu/tabel UI
        ui_heavy_keywords = (
            "football manager", "ara history", "humankind", "europa universalis",
            "star trek infinite", "pc building simulator", "madden", "schedule i",
        )
        is_ui_heavy = (sku in PREFER_HERO_BG_IDS) or any(k in display_title.lower() for k in ui_heavy_keywords)

        # 2. Background: Seleksi kandidat screenshot gameplay Steam terbersih + HUD safe-zone crop
        if bg_img is None:
            best_ss = None
            best_ss_score = -999.0
            try:
                detail_url = f"https://store.steampowered.com/api/appdetails?appids={app_id}"
                d_resp = requests.get(detail_url, headers=HEADERS, timeout=10).json()
                app_data = d_resp.get(str(app_id), {}).get("data", {})
                ss_list = app_data.get("screenshots", [])
                if ss_list and not (is_ui_heavy and hero_img is not None):
                    # Sample up to 8 diverse screenshots (skip index 0 which often has title card)
                    sample = ss_list[1:9] if len(ss_list) > 2 else ss_list[:8]
                    for ss in sample:
                        cand = download_image(ss.get("path_full"), timeout=8)
                        if cand is None:
                            continue
                        cropped = crop_hud_safe_zone(cand)
                        sc = score_clean_gameplay(cropped)
                        if sc > best_ss_score:
                            best_ss_score = sc
                            best_ss = cropped

                if is_ui_heavy and hero_img is not None:
                    bg_img = trim_letterbox(hero_img)
                    bg_source = f"steam_hero_ui_safe({app_id})"
                elif best_ss is not None and best_ss_score >= 68.0:
                    bg_img = best_ss
                    bg_source = f"steam_ss_clean({app_id}, sc={best_ss_score:.1f})"
                elif hero_img is not None:
                    bg_img = trim_letterbox(hero_img)
                    bg_source = f"steam_hero({app_id})"
                elif best_ss is not None:
                    bg_img = best_ss
                    bg_source = f"steam_ss_fallback({app_id}, sc={best_ss_score:.1f})"
                elif app_data.get("background_raw"):
                    bg_raw = download_image(app_data["background_raw"])
                    if bg_raw is not None:
                        bg_img = trim_letterbox(bg_raw)
                        bg_source = f"steam_bg_raw({app_id})"
            except Exception:
                if hero_img is not None:
                    bg_img = trim_letterbox(hero_img)
                    bg_source = f"steam_hero_err({app_id})"

    # C. Fallback Poster non-Steam: DuckDuckGo official vertical box art / cover art
    base_q = search_queries[0] if search_queries else display_title
    if poster_img is None and base_q:
        urls = fetch_ddg_images(f"{base_q} PC game official cover art vertical box art", max_results=12, prefer_portrait=True)
        for u in urls:
            fetched = download_image(u, timeout=8)
            if fetched is None:
                continue
            w, h = fetched.size
            if w < 300 or h < 400:
                continue
            ratio = w / max(1, h)
            if 0.55 <= ratio <= 0.85:
                poster_img = trim_letterbox(fetched)
                poster_source = "ddg_vertical_cover"
                break

    # D. Fallback Background non-Steam: DuckDuckGo wallpaper / clean gameplay art tanpa UI
    if bg_img is None and base_q:
        urls = fetch_ddg_images(f"{base_q} wallpaper landscape no text 1920x1080", max_results=10, prefer_portrait=False)
        best_ddg = None
        best_ddg_score = -999.0
        for u in urls[:6]:
            fetched = download_image(u, timeout=8)
            if fetched is None:
                continue
            cropped = crop_hud_safe_zone(fetched, top_pct=0.06, bottom_pct=0.08, left_pct=0.05, right_pct=0.05)
            sc = score_clean_gameplay(cropped)
            if sc > best_ddg_score:
                best_ddg_score = sc
                best_ddg = cropped
        if best_ddg is not None:
            bg_img = best_ddg
            bg_source = f"ddg_clean_bg(sc={best_ddg_score:.1f})"

    # E. Fallback Background Shopee CDN (Kolom F-M) + scoring & HUD safe-zone crop
    if bg_img is None:
        valid_ss = [str(u).strip() for u in screenshot_urls if u and str(u).strip().startswith("http")]
        best_sh = None
        best_sh_score = -999.0
        for ss_url in valid_ss[:6]:
            fetched = download_image(ss_url)
            if fetched is None:
                continue
            cropped = crop_hud_safe_zone(fetched)
            sc = score_clean_gameplay(cropped)
            if sc > best_sh_score:
                best_sh_score = sc
                best_sh = cropped
        if best_sh is not None:
            bg_img = best_sh
            bg_source = f"shopee_ss_clean(sc={best_sh_score:.1f})"

    # F. Fallback terakhir poster: crop presisi di dalam border putih cover lama (Kolom E)
    if poster_img is None and old_cover_url:
        old_cov = download_image(old_cover_url)
        if old_cov is not None:
            poster_img = extract_inner_poster(old_cov)
            poster_source = "old_cover_inner"
            if bg_img is None:
                bg_img = crop_hud_safe_zone(poster_img)
                bg_source = "old_cover_bg"

    if poster_img is None and bg_img is not None:
        poster_img = bg_img.copy()
        poster_source = "from_bg"
    if bg_img is None and poster_img is not None:
        bg_img = poster_img.copy()
        bg_source = "from_poster"

    if bg_img is not None:
        bg_img = trim_letterbox(bg_img)

    return poster_img, bg_img, app_id, poster_source, bg_source


# ==============================================================================
# 5. HELPER DESAIN, FONT, LOGO D-PAD HOLLOW & LOGO STEAM
# ==============================================================================
def load_font(size):
    candidates = [
        "static/Montserrat-Regular.ttf",
        "static/Montserrat-Medium.ttf",
        "Montserrat-Regular.ttf",
        "Montserrat-Medium.ttf",
        "C:/Windows/Fonts/GOTHIC.TTF",
        "C:/Windows/Fonts/segoeui.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def get_dominant_color(img):
    """Mengambil warna dominan yang cukup gelap & kaya warna agar tint tidak terlihat pudar/abu-abu."""
    small = img.resize((50, 50))
    pixels = list(small.get_flattened_data()) if hasattr(small, "get_flattened_data") else list(small.getdata())
    colorful = [p for p in pixels if (max(p) - min(p)) > 25 and 25 < sum(p) / 3 < 210]
    pool = colorful if len(colorful) >= 30 else [p for p in pixels if 25 < sum(p) / 3 < 210]
    if not pool:
        return (75, 18, 22)
    r = sum(p[0] for p in pool) // len(pool)
    g = sum(p[1] for p in pool) // len(pool)
    b = sum(p[2] for p in pool) // len(pool)
    return (int(r * 0.45), int(g * 0.45), int(b * 0.45))


def fit_poster_no_crop(poster_img, max_w, max_h):
    """
    Memasukkan poster ke dalam slot rasio 2:3 (max_w x max_h) tanpa memotong teks nama game
    dan tanpa sidebar abu-abu di dalam border putih:
    - Poster di-scale proporsional hingga pas di dalam max_w x max_h (100% utuh).
    - Border putih membungkus pas tepat di sekeliling poster.
    """
    rgb = poster_img.convert("RGB")
    return ImageOps.contain(rgb, (max_w, max_h), method=Image.Resampling.LANCZOS)


def get_tracked_width(draw, text, font, tracking):
    if not text:
        return 0
    return sum(draw.textlength(ch, font=font) for ch in text) + tracking * (len(text) - 1)


def draw_tracked_text(draw, pos, text, font, fill=(242, 242, 242), tracking=6):
    x, y = pos
    for ch in text:
        draw.text((x, y), ch, font=font, fill=fill)
        x += draw.textlength(ch, font=font) + tracking


def draw_tracked_text_right(draw, right_x, y, text, font, fill=(242, 242, 242), tracking=6):
    total_w = get_tracked_width(draw, text, font, tracking)
    draw_tracked_text(draw, (right_x - total_w, y), text, font, fill=fill, tracking=tracking)


def fit_font_for_width(draw, text, base_size, tracking, max_width):
    size = base_size
    while size > 18:
        font = load_font(size)
        if get_tracked_width(draw, text, font, tracking) <= max_width:
            return font
        size -= 2
    return load_font(18)


def draw_dpad_logo(canvas, right_x=950, top_y=69, size=86, color=(146, 71, 245, 255)):
    """Logo D-Pad ungu hollow (garis luar) rata kanan atas; pakai dpad_logo.png jika tersedia."""
    x = right_x - size
    y = top_y

    if os.path.exists("dpad_logo.png"):
        icon = Image.open("dpad_logo.png").convert("RGBA").resize((size, size), Image.Resampling.LANCZOS)
        canvas.alpha_composite(icon, (x, y))
        return

    scale = 4
    S = size * scale
    c = S / 2.0
    sw = 7 * scale
    r = sw / 2.0

    gap = 10.5 * scale
    tip_h = 10.5 * scale
    rect_h = 17.5 * scale
    half_w = 11.5 * scale

    base_pts = [
        (0, -gap),
        (-half_w, -(gap + tip_h)),
        (-half_w, -(gap + tip_h + rect_h)),
        (half_w, -(gap + tip_h + rect_h)),
        (half_w, -(gap + tip_h)),
    ]

    layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    rotations = [
        lambda px, py: (px, py),
        lambda px, py: (-py, px),
        lambda px, py: (-px, -py),
        lambda px, py: (py, -px),
    ]

    for rot in rotations:
        pts = [(c + rot(px, py)[0], c + rot(px, py)[1]) for px, py in base_pts]
        for i in range(len(pts)):
            d.line([pts[i], pts[(i + 1) % len(pts)]], fill=color, width=int(sw))
        for vx, vy in pts:
            d.ellipse([vx - r, vy - r, vx + r, vy + r], fill=color)

    final_icon = layer.resize((size, size), Image.Resampling.LANCZOS)
    canvas.alpha_composite(final_icon, (x, y))


def _tangent_quad(x1, y1, r1, x2, y2, r2):
    dx, dy = x2 - x1, y2 - y1
    dist = math.hypot(dx, dy)
    nx, ny = -dy / dist, dx / dist
    return [
        (x1 + nx * r1, y1 + ny * r1),
        (x1 - nx * r1, y1 - ny * r1),
        (x2 - nx * r2, y2 - ny * r2),
        (x2 + nx * r2, y2 + ny * r2),
    ]


def draw_steam_logo(canvas, x, y, size=62):
    """Logo Steam di kiri bawah; otomatis pakai steam_logo.png jika ada di folder yang sama."""
    if os.path.exists("steam_logo.png"):
        icon = Image.open("steam_logo.png").convert("RGBA").resize((size, size), Image.Resampling.LANCZOS)
        canvas.alpha_composite(icon, (x, y))
        return

    scale = 4
    S = size * scale
    cx, cy = S * 0.5, S * 0.5
    R = S * 0.48

    badge = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    b_draw = ImageDraw.Draw(badge)
    for row in range(S):
        t = row / S
        r_col = int(20 + (42 - 20) * t)
        g_col = int(35 + (115 - 35) * t)
        b_col = int(60 + (175 - 60) * t)
        b_draw.line([(0, row), (S, row)], fill=(r_col, g_col, b_col, 255))

    gear = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    g_draw = ImageDraw.Draw(gear)

    x1, y1 = cx + 0.22 * R, cy - 0.18 * R
    r1_out, r1_in, r1_dot = 0.27 * R, 0.15 * R, 0.085 * R

    x2, y2 = cx - 0.05 * R, cy + 0.23 * R
    r2_out, r2_in, r2_dot = 0.19 * R, 0.10 * R, 0.05 * R

    x0, y0 = cx - 1.05 * R, cy + 0.02 * R
    r0, r2_arm = 0.09 * R, 0.14 * R

    g_draw.polygon(_tangent_quad(x0, y0, r0, x2, y2, r2_arm), fill=(255, 255, 255, 255))
    g_draw.polygon(_tangent_quad(x1, y1, r1_out, x2, y2, r2_out), fill=(255, 255, 255, 255))
    g_draw.ellipse([x1 - r1_out, y1 - r1_out, x1 + r1_out, y1 + r1_out], fill=(255, 255, 255, 255))
    g_draw.ellipse([x2 - r2_out, y2 - r2_out, x2 + r2_out, y2 + r2_out], fill=(255, 255, 255, 255))

    g_draw.ellipse([x1 - r1_in, y1 - r1_in, x1 + r1_in, y1 + r1_in], fill=(0, 0, 0, 0))
    g_draw.ellipse([x2 - r2_in, y2 - r2_in, x2 + r2_in, y2 + r2_in], fill=(0, 0, 0, 0))

    g_draw.ellipse([x1 - r1_dot, y1 - r1_dot, x1 + r1_dot, y1 + r1_dot], fill=(255, 255, 255, 255))
    g_draw.ellipse([x2 - r2_dot, y2 - r2_dot, x2 + r2_dot, y2 + r2_dot], fill=(255, 255, 255, 255))

    combined = Image.alpha_composite(badge, gear)
    mask = Image.new("L", (S, S), 0)
    m_draw = ImageDraw.Draw(mask)
    m_draw.ellipse([cx - R, cy - R, cx + R, cy + R], fill=255)
    combined.putalpha(mask)

    final_logo = combined.resize((size, size), Image.Resampling.LANCZOS)
    canvas.alpha_composite(final_logo, (x, y))


def render_cover(display_title, poster_img, bg_img, save_path):
    """Merender cover 1000x1000 full-bleed sesuai layout Joshua Gaming Shop (kotak 480x630 outer / 464x614 inner)."""
    W, H = 1000, 1000
    LEFT_MARGIN = 56
    RIGHT_MARGIN = 950
    tint_color = get_dominant_color(poster_img)

    # 1. Background penuh 1000x1000 + kontras & tint gelap sinematik
    bg = ImageOps.fit(bg_img, (W, H), method=Image.Resampling.LANCZOS)
    bg = ImageEnhance.Contrast(bg).enhance(1.10)
    bg = ImageEnhance.Brightness(bg).enhance(0.50)
    tint_layer = Image.new("RGB", (W, H), tint_color)
    canvas = Image.blend(bg, tint_layer, alpha=0.40).convert("RGBA")

    # 2. Panel vertikal gelap di sisi kiri (295px)
    overlay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    ov_draw = ImageDraw.Draw(overlay)
    ov_draw.rectangle([0, 0, 295, H], fill=(12, 4, 6, 165))
    canvas = Image.alpha_composite(canvas, overlay)

    # 3. Poster vertikal kiri dalam kotak 480x630 outer / 464x614 inner + border putih 8px
    box_x, box_y = LEFT_MARGIN, 216
    box_w, box_h = 480, 630
    border_w = 8
    inner_w, inner_h = box_w - 2 * border_w, box_h - 2 * border_w
    fitted_poster = ImageOps.fit(
        poster_img.convert("RGB"),
        (inner_w, inner_h),
        method=Image.Resampling.LANCZOS,
        centering=(0.5, 0.5),
    )
    canvas.paste(fitted_poster, (box_x + border_w, box_y + border_w))

    # 4. Logo D-Pad (kanan atas) & Logo Steam (kiri bawah)
    draw_dpad_logo(canvas, right_x=RIGHT_MARGIN, top_y=69, size=86)
    logo_size = 62
    logo_y = 902
    draw_steam_logo(canvas, LEFT_MARGIN, logo_y, size=logo_size)

    draw = ImageDraw.Draw(canvas)
    draw.rectangle([box_x, box_y, box_x + box_w - 1, box_y + box_h - 1], outline="white", width=border_w)

    f_top = load_font(21)
    f_shop = load_font(22)
    f_badge = load_font(26)

    # 5. Branding kiri atas
    draw_tracked_text(draw, (LEFT_MARGIN, 70), "WINDOWS", f_top, tracking=7)
    draw_tracked_text(draw, (LEFT_MARGIN, 100), "GAMES", f_top, tracking=7)
    draw.line([(LEFT_MARGIN, 134), (LEFT_MARGIN + 22, 134)], fill=(242, 242, 242), width=2)

    # 6. Judul game kanan tengah (auto-wrap hingga 3 baris & auto-fit)
    title_x = 605
    max_title_w = RIGHT_MARGIN - title_x
    wrapped_lines = textwrap.wrap(display_title.upper(), width=12)[:3]
    curr_y = 385 if len(wrapped_lines) <= 2 else 335

    for idx, line in enumerate(wrapped_lines):
        base_sz = 42 if idx == 0 else 34
        f_line = fit_font_for_width(draw, line, base_sz, tracking=6, max_width=max_title_w)
        draw_tracked_text(draw, (title_x, curr_y), line, f_line, tracking=6)
        curr_y += 56 if idx == 0 else 48

    # Garis pemisah & Subtitle ("MASUK LIBRARY")
    curr_y += 34
    draw.line([(title_x, curr_y), (title_x + 36, curr_y)], fill=(242, 242, 242), width=3)
    curr_y += 34
    f_sub = fit_font_for_width(draw, SUBTITLE_TEXT, 25, tracking=5, max_width=max_title_w)
    draw_tracked_text(draw, (title_x, curr_y), SUBTITLE_TEXT, f_sub, tracking=5)

    # 7. Teks "STEAM" rata tengah vertikal terhadap logo
    bbox = draw.textbbox((0, 0), BADGE_TEXT, font=f_badge)
    text_h = bbox[3] - bbox[1]
    badge_y = logo_y + (logo_size - text_h) // 2 - bbox[1]
    draw_tracked_text(draw, (LEFT_MARGIN + logo_size + 22, badge_y), BADGE_TEXT, f_badge, tracking=7)

    # 8. Branding toko kanan bawah (rata kanan sejajar logo D-Pad)
    draw_tracked_text_right(draw, RIGHT_MARGIN, 906, SHOP_LINE_1, f_shop, tracking=6)
    draw_tracked_text_right(draw, RIGHT_MARGIN, 938, SHOP_LINE_2, f_shop, tracking=6)

    canvas.convert("RGB").save(save_path, "JPEG", quality=92, optimize=True)


# ==============================================================================
# 6. EKSEKUSI BATCH DARI EXCEL SHOPEE (KHUSUS 18 TARGET_IDS)
# ==============================================================================
def main():
    print(f"Membuka file Excel: {EXCEL_INPUT} ...")
    wb = load_shopee_workbook(EXCEL_INPUT)
    ws = wb.active

    processed = 0
    skipped = 0
    failed = []
    report_lines = []

    for row in range(START_ROW, ws.max_row + 1):
        product_id = ws.cell(row=row, column=COL_ID).value
        raw_name = ws.cell(row=row, column=COL_NAME).value
        category = str(ws.cell(row=row, column=COL_CATEGORY).value or "")

        if not product_id or not raw_name:
            continue

        sku = str(product_id).strip()

        if sku in SKIP_IDS or "Softwares" in category or "REQUEST GAME" in str(raw_name).upper():
            skipped += 1
            continue

        # PENTING: Hanya proses ID yang ada di TARGET_IDS.
        # Baris di luar TARGET_IDS TIDAK DIUBAH sama sekali (tetap pakai link asli EXCEL_INPUT).
        if sku not in TARGET_IDS:
            skipped += 1
            continue

        if TEST_LIMIT is not None and processed >= TEST_LIMIT:
            break

        display_title, search_queries = bersihkan_judul(raw_name)
        filename = f"{sku}.jpg"
        out_path = os.path.join(OUTPUT_DIR, filename)

        if not OVERWRITE_EXISTING and os.path.exists(out_path):
            ws.cell(row=row, column=COL_COVER).value = f"{BASE_URL}/{filename}"
            processed += 1
            continue

        screenshot_urls = [ws.cell(row=row, column=c).value for c in COL_SCREENSHOTS]
        old_cover_url = ws.cell(row=row, column=COL_COVER).value

        poster_img, bg_img, app_id, p_src, b_src = fetch_game_images(
            search_queries, screenshot_urls, old_cover_url, sku=sku, display_title=display_title
        )
        if poster_img is None:
            failed.append(f"Row {row} | {sku} | {raw_name} -> queries: {search_queries}")
            print(f"[GAGAL] Row {row} | {display_title}")
            continue

        render_cover(display_title, poster_img, bg_img, out_path)
        ws.cell(row=row, column=COL_COVER).value = f"{BASE_URL}/{filename}"
        processed += 1
        line = f"[{processed:3d}] {sku} | {display_title} | app={app_id} | p={p_src} | b={b_src}"
        print(line, flush=True)
        report_lines.append(line)

        if processed % 25 == 0:
            wb.save(EXCEL_OUTPUT)
            print(f"--- Progres disimpan sementara ({processed} game) ---", flush=True)

        time.sleep(0.2)

    wb.save(EXCEL_OUTPUT)
    print("\n=== SELESAI ===")
    print(f"Berhasil diproses  : {processed} game")
    print(f"Dilewati (non-tgt) : {skipped} produk")
    print(f"Gagal gambar       : {len(failed)} game")
    print(f"File Excel baru    : {EXCEL_OUTPUT}")

    if failed:
        with open("gagal_cover.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(failed))
        print("Daftar game yang gagal dicatat di: gagal_cover.txt")


if __name__ == "__main__":
    main()