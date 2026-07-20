import os
import sys
import re
import uuid
import asyncio
import logging
import sqlite3
import jdatetime
from pathlib import Path
from sqlite3 import Error
from datetime import datetime
from openpyxl import Workbook
from telethon import TelegramClient, events, functions, types, utils ,Button
from telethon import errors
from telethon.errors import FloodWaitError, UserRestrictedError,UserAdminInvalidError,ParticipantIdInvalidError,ChatAdminRequiredError , UserNotParticipantError, UserIsBlockedError, InputUserDeactivatedError , MessageNotModifiedError
from telethon.tl.types import ChannelParticipantAdmin ,ChannelParticipantsAdmins, MessageMediaWebPage, WebPageEmpty
from telethon.events import NewMessage
from telethon.tl.functions.messages import CheckChatInviteRequest
from telethon.tl.functions.channels import GetParticipantRequest,GetFullChannelRequest
from dotenv import load_dotenv

#------------------------------------
load_dotenv()
API_ID = int(os.getenv("API_ID"))
API_HASH = os.getenv("API_HASH")
BOT_TOKEN = os.getenv("BOT_TOKEN")
owner = int(os.getenv("OWNER_ID"))
support_channel_id = int(os.getenv("support_channel_id"))
bot_name = os.getenv("bot_name")
start_text = os.getenv("start_text")

#------------------------------------
client = TelegramClient('uploader', API_ID, API_HASH)
client.start(bot_token=BOT_TOKEN)
logging.basicConfig(format='[%(levelname) 5s/%(asctime)s] %(name)s: %(message)s',
                    level=logging.INFO)
logger = logging.getLogger(__name__)

#-------------------------------------
admin = []
dirbase = os.getcwd()
admin.append(owner)

#-------------------------------------
#         Buttons
con = sqlite3.connect('data.db')
cur = con.cursor()
cur.execute('''CREATE TABLE IF NOT EXISTS users(
                    id integer PRIMARY KEY,
                    ban integer,
                    is_admin integer,
                    joined_at text
                    )''')

cur.execute('''CREATE TABLE IF NOT EXISTS files(
                    id text PRIMARY KEY,
                    user_id integer,
                    msg_ids integer,
                    views integer,
                    likes integer
                                )''')

cur.execute('''CREATE TABLE IF NOT EXISTS grfiles(
                    id text PRIMARY KEY,
                    user_id integer,
                    msg_ids text,
                    views integer,
                    likes integer,
                    created_at text
                                )''')

cur.execute('''CREATE TABLE IF NOT EXISTS likes(
                    id text,
                    user_id integer
                    )''')
cur.execute('''CREATE TABLE IF NOT EXISTS botjoins(
                    id text PRIMARY KEY,
                    user_id integer
                    )''')
cur.execute('''CREATE TABLE IF NOT EXISTS admins(
                    user_id integer PRIMARY KEY
                    )''')
cur.execute('INSERT OR IGNORE INTO admins VALUES(?)',(owner,))
joined_at = datetime.now().isoformat(sep=" ", timespec="seconds")
cur.execute(f'SELECT is_admin FROM users WHERE id = {owner}')
data = cur.fetchone()
if not data:
    cur.execute('INSERT OR IGNORE INTO users VALUES(?,?,?,?)',(owner,0,1,joined_at))
else:
    cur.execute(f'UPDATE users SET is_admin = 1 WHERE id= {owner}')
cur.execute('''CREATE TABLE IF NOT EXISTS settexts(
                    matn text PRIMARY KEY,
                    text text,
                    user_id integer
                    )''')
cur.execute(f'SELECT * FROM settexts WHERE matn = "START"')
data = cur.fetchone()
if not data:
    entity = ('START','خوش اومدی',0)
    cur.execute('INSERT OR IGNORE INTO settexts VALUES(?,?,?)',entity)
    con.commit()
cur.execute('''CREATE TABLE IF NOT EXISTS direct(
                    direct integer PRIMARY KEY
                    )''')
cur.execute(f'SELECT * FROM direct')
data = cur.fetchone()
if data:
    pass
else:
    cur.execute('INSERT OR IGNORE INTO direct VALUES(?)',(0,))
cur.execute('''CREATE TABLE IF NOT EXISTS userfile(
                    userfile integer PRIMARY KEY
                    )''')
cur.execute('''CREATE TABLE IF NOT EXISTS likeandviewsettings(
                    part text PRIMARY KEY,
                    status integer
                    )''')
cur.execute('INSERT OR IGNORE INTO likeandviewsettings VALUES(?,?)',('VIEW',0))  
cur.execute('INSERT OR IGNORE INTO likeandviewsettings VALUES(?,?)',('LIKE',0))  

cur.execute('''CREATE TABLE IF NOT EXISTS tabligh(
                    id intger PRIMARY KEY,
                    user_id integer,
                    message_id integer
                    )''')
cur.execute(f'SELECT * FROM tabligh')
data = cur.fetchone()
if data:
    pass
else:
    cur.execute('INSERT OR IGNORE INTO tabligh VALUES(?,?,?)',(0,0,0))
#وضعیت - زمان - تعداد انتخاب فایل - تعداد لایک - تعداد بازدید
cur.execute('''CREATE TABLE IF NOT EXISTS setfiles(
                    vaziat text PRIMARY KEY,
                    time integer,
                    counts integer,
                    likes integer,
                    views integer
                    )''')
cur.execute(f'SELECT * FROM setfiles')
data = cur.fetchone()
if data:
    pass
else:
    cur.execute('INSERT OR IGNORE INTO setfiles VALUES(?,?,?,?,?)',('OFF',0,0,0,0))

cur.execute('''CREATE TABLE IF NOT EXISTS users_update(
                    id integer PRIMARY KEY,
                    active integer,
                    deactive integer,
                    time text
                    )''')
cur.execute(f'SELECT * FROM users_update')
data = cur.fetchone()
if data:
    pass
else:
    cur.execute('INSERT OR IGNORE INTO users_update VALUES(?,?,?,?)',(1,0,0,'Not Updated!'))     


con.commit()
con.close()


#============================

main_markup = [
    [Button.text('درخواست یا پیشنهاد فیلم',resize=True),Button.text('دریافت جدید ترین ها')]
]

admin_panel_murkup=[
    [Button.text('آمار ربات',resize=True),Button.text('ارسال پیام'),Button.text('تنظیم تبلیغ')],
    [Button.text('BACKUP ♻️'),Button.text('کاربران'),Button.text('تنظیمات')],
    [Button.text('برگشت')]
]
users_but = [
    [Button.text('دریافت ده کاربر اخیر',resize=True),Button.text('دریافت همه کاربران', resize=True)],
    [Button.text('مشخصات کاربر')],
    [Button.text('برگشت')]
]

go_admin_pan=[
    [Button.text('درخواست یا پیشنهاد فیلم',resize=True),Button.text('دریافت جدید ترین ها')],
    [Button.text('آپلود'),Button.text('آپلود آلبومی')],
    [Button.text('مدیریت')]
    ]

back_up = [
    [Button.text('دیتابیس',resize=True),Button.text('فایل آپلودر')],
    [Button.text('فایل log'),Button.text('session')],
    [Button.text('برگشت')]
]
set_pannel=[
    [Button.text('جوین اجباری',resize=True),Button.text('ادمین ها')],
    [Button.text('متون'),Button.text('روشن/خاموش کردن بخش ها'),Button.text('تصدیق آمار')],
    [Button.text('برگشت')]
]
set_join=[
    [Button.text('افزودن جوین اجباری',resize = True),Button.text('حذف جوین اجباری')],
    [Button.text('لیست جوین ها')],
    [Button.text('برگشت')]
]

set_add=[
    [Button.text('افزودن ادمین',resize = True),Button.text('حذف ادمین')],
    [Button.text('لیست ادمین ها')],
    [Button.text('برگشت')]
]
moton = [
    [Button.text('متن استارت')],
    [Button.text('برگشت')]
]
s_message_panel_ad =[
    [Button.text('پیام',resize = True),Button.text('فوروارد')],
    [Button.text('برگشت')]
]
tab_button=[
    [Button.text('ثبت تبلیغ جدید',resize=True),Button.text('حذف تبلیغ')],
    [Button.text('برگشت')]
]
def addlocks():
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM botjoins')
        data = cur.fetchall()
        gofl = []
        for url in data:
            gofl.append([Button.url('کانال',url=f'https://t.me/{url[0]}')])
        return gofl 
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()
gofl = addlocks()    
taiid = [
    [Button.inline('تایید عضویت✅',data=b'ckekjoin')]
    ]
qhofl_markup= gofl+taiid
#==========================
#           def           #
from telethon.tl.functions.channels import GetParticipantRequest

async def ckekuser(user_id):
    user_id=int(user_id)
    admin = addmins(id=user_id)
    if admin:
        return True
    else:
        try:
            con = sqlite3.connect('data.db')
            cur = con.cursor()
            cur.execute(f'SELECT * FROM botjoins')
            data = cur.fetchall()
            # بررسی عضویت کاربر در کانال
            if len(data) == 0 :
                return True
            else:
                joined=len(data)
                rezult = False
                for id in data:
                    channel_id = int(id[1])
                    try:
                        result = await client(functions.channels.GetParticipantRequest(
                            channel = channel_id,
                            participant = user_id
                        ))
                        joined-=1
                    except UserNotParticipantError:
                        pass
                if joined==0:
                    return True
                else:
                    return False                
        except errors.rpcerrorlist.ChatAdminRequiredError as e :
            return 'Bot Admin Error'
        except Error as e:
            logger.error(f"Error --> {e}", exc_info=True)
            await client.send_message(owner,f'مشکلی در گرفتن جوین ها از دیتابیس رخ داد! {e}')
            return True
        except ValueError:
            return True
        finally:
            con.close()

async def directfile(edit : str = None, select : bool = None):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM direct')
        data = cur.fetchone()
        if data[0] == 0 and edit == 'off':
            cur.execute(f"UPDATE direct SET direct = 1 WHERE direct= 0")
            con.commit()
        elif data[0] ==1 and edit == 'onn':
            cur.execute(f"UPDATE direct SET direct = 0 WHERE direct= 1")
            con.commit()
        elif select:
            return int(data[0])
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()


def is_only_link(message):
    pattern = re.compile(r"^http[s]?://(?:[a-zA-Z]|[0-9]|[$-_@.&+]|[!*\\(\\),]|(?:%[0-9a-fA-F][0-9a-fA-F]))+$")
    if re.match(pattern, message):
        return True
    else:
        return False

async def update_text(text):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        if text == 'START':
            cur.execute(f'SELECT * FROM settexts WHERE matn = "START"')
            data = cur.fetchone()
            start_text = str(data[1])
            return start_text
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()

def addmins(id : int):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM admins')
        data = cur.fetchall()
        admin = []
        for user in data:
            admin.append(int(user[0]))
        if id in admin:
            return True
        else:
            return False
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()

#-----------------------------

async def check_ban_user(user_id):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT *  FROM users WHERE id = {user_id}')
        data = cur.fetchone()
        if not data:
            # in data vojod nadarad
            return False
        else:
            if data[1]==1:
                return True
            else:
                return False

    except Error as e :
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()

#------------------------------

async def ckek_user_to_add(id):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM users WHERE id = {id}')
        data = cur.fetchall()
        if not data:
            # in data vojod nadarad
            return False
        else:
            return True
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
        return False
    finally:
        cur.close()
        con.close()

#-------------------------

async def add_userdata(id,time):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        x = str(time)
        x = x.split(' ')[1]
        x = x.split('+')[0]
        jdate = jdatetime.date.fromgregorian(date=time)
        time = jdate.strftime("%Y/%m/%d ")
        entity = (id,0,0,f'{time}{x}')
        cur.execute('INSERT OR IGNORE INTO users VALUES(?,?,?,?)',entity)
        con.commit()
    except Error:
        pass
    except TypeError:
        pass
    finally:
        con.close()

#--------------------------
        
async def check_media(id,haw : str = None):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        query = id
        if haw == 'get':
            cur.execute(f'SELECT * FROM files WHERE id LIKE "{query}"')
            data = cur.fetchone()
        if haw == 'album':
            cur.execute(f'SELECT * FROM grfiles WHERE id LIKE "{query}"')
            data = cur.fetchone()
        con.close()
        if data:
            return data
        else:
            return False
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()
#-----------------------------------
async def add_media(id,user_id,msg_id):
    args = (str(id),user_id,str(msg_id),0,0)
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute('INSERT OR IGNORE INTO files VALUES(?,?,?,?,?)',args)
        con.commit()
        return True
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
        return False
    finally:
        con.close()

#-----------------------------------
async def addgroup(id,user_id,msg_id,time):
    x = str(time)
    x = x.split(' ')[1]
    x = x.split('+')[0]
    jdate = jdatetime.date.fromgregorian(date=time)
    time = jdate.strftime("%Y/%m/%d ")
    args = (str(id),user_id,str(msg_id),0,0,f'{time}{x}')
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute('INSERT OR IGNORE INTO grfiles VALUES(?,?,?,?,?,?)',args)
        con.commit()
        return True
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
        return False
    finally:
        con.close()        

#----------------------
async def textt(text):
    if text == 'start':
        return True
    else:
        return False

#-----------------------
async def add_seen(id,haw : str = None):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        if haw == 'get':
            cur.execute(f"SELECT * FROM files WHERE id='{id}'")
            data = cur.fetchone()
            if data:
                new = data[3] + 1
                cur.execute(f"UPDATE files SET views ={new} WHERE id='{id}'")
                con.commit()
        elif haw == 'album':
            cur.execute(f"SELECT * FROM grfiles WHERE id='{id}'")
            data = cur.fetchone()
            if data:
                new = data[3] + 1
                cur.execute(f"UPDATE grfiles SET views ={new} WHERE id='{id}'")
                con.commit()
        else:
            pass
            #print(f"No record found with id: {id}")
    except sqlite3.Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()

#-------------------------
        
async def add_like(id, user_id,haw :str = None):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        if haw == 'get':
            cur.execute(f"SELECT * FROM likes WHERE id = '{id}' AND user_id = {user_id}")
            data = cur.fetchone()
            if data:
                return False
            else:
                cur.execute("INSERT INTO likes (id, user_id) VALUES (?, ?)", (id, user_id))
                con.commit()
                cur.execute(f"SELECT * FROM files WHERE id='{id}'")
                data = cur.fetchone()
                if data:
                    new = data[4] + 1
                    cur.execute(f"UPDATE files SET likes={new} WHERE id='{id}'")
                    con.commit()
                    return True
                else:
                    pass
        elif haw == 'album' :
            cur.execute(f"SELECT * FROM likes WHERE id = '{id}' AND user_id = {user_id}")
            data = cur.fetchone()
            if data:
                return False
            else:
                cur.execute("INSERT INTO likes (id, user_id) VALUES (?, ?)", (id, user_id))
                con.commit()
                cur.execute(f"SELECT * FROM grfiles WHERE id='{id}'")
                data = cur.fetchone()
                if data:
                    new = data[4] + 1
                    cur.execute(f"UPDATE grfiles SET likes={new} WHERE id='{id}'")
                    con.commit()
                    return True
                else:
                    pass            
    except sqlite3.Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()

#-----------------------------
async def username(id):
    entity = await client.get_entity(int(id))
    name = (utils.get_display_name(entity))
    return name

#----------------------------

async def set_exel():
    try:
        filename = "users.xlsx"
        wb = Workbook()
        sheet = wb.active
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM users')
        data = cur.fetchall()
       
        sheet["A1"] = "All USERS:"
        sheet["B2"] = "name"
        sheet["D2"] = "joined at"
        sheet["F2"] = "user id"
        sheet["H2"] = "ban"
        sheet["J2"] = "is admin"
 
        for i,x in enumerate(data):
            name = await username(x[0])
            sheet[f"B{i+3}"] = f"{name}"
            sheet[f"D{i+3}"] = f"{x[3]}"
            sheet[f"F{i+3}"] = f"{x[0]}"
            sheet[f"H{i+3}"] = f"{'NO' if x[1] == 0 else 'YES'}"
            sheet[f"J{i+3}"] = f"{'NO' if x[2] == 0 else 'YES'}"    
    except Error as e:
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()
        wb.save(filename)
        return filename

#----------------------------
async def edit_user(id,new_data):
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM users WHERE id = {id}')
        data = cur.fetchone()

        if data[1]==new_data:
            return False
        else:
            cur.execute(f'UPDATE users SET ban = {new_data} WHERE id = {id}') #آپدیت
            con.commit()
            return True  
    except Error as e :
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()
#-----------------------------
async def get_tab():
    try:
        con = sqlite3.connect('data.db')
        cur = con.cursor()
        cur.execute(f'SELECT * FROM tabligh WHERE id = 0')
        data = cur.fetchone()
        return data  
    except Error as e :
        logger.error(f"Error --> {e}", exc_info=True)
    finally:
        con.close()
#-----------------------------
@client.on(events.NewMessage(func=lambda e: e.is_private,pattern= '/start'))
async def starthndr(event : NewMessage):
    text = event.raw_text
    id = event.chat_id
    joined =await ckekuser(id)
    ban = await check_ban_user(event.chat_id)
    start = await textt(text)
    admin = addmins(id)
    time = event.date
    if not joined and 'get' in text and not start and not ban and not admin:
        add_data = await add_userdata(id,time) 
        gofl = addlocks() 
        get =text.split('get-')[1]
        qhofl_markup=gofl+[[Button.inline('تایید عضوست✅',data=f'get-{get}')]]
        await add_seen(id,haw='get')
        await event.reply('لطفا برای دریافت فایل اول در کانال های زیر عضو شوید و سپس  دریافت فیلم را بزنید!',buttons=qhofl_markup)

    if not joined and 'album' in text and not start and not ban and not admin:
        add_data = await add_userdata(id,time) 
        gofl = addlocks() 
        get =text.split('album-')[1]
        qhofl_markup=gofl+[[Button.inline('تایید عضوست✅',data=f'album-{get}')]]
        await add_seen(id,haw='album')
        await event.reply('لطفا برای دریافت فایل اول در کانال های زیر عضو شوید و سپس  دریافت فیلم را بزنید!',buttons=qhofl_markup)    
    
    elif joined  and 'get' in text and not start  and not ban:
        add_data = await add_userdata(id,time)
        id = text.split('get-')[1]
        get = await check_media(id,haw = 'get')
        # print(get)
        if get:
            await add_seen(id,haw='get')
            user_id = get[1]
            views = get[3]
            likes = get[4]
            date = 60
            likesbutton = []
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM likeandviewsettings')
                settings = cur.fetchall()
                view_status = settings[1][1]
                like_status = settings[0][1]
                if view_status == 0:
                    likesbutton.append([Button.inline(f'🤍 {likes}',data=f'like={id}-{event.chat_id}')])
                if like_status == 0:
                    likesbutton.append([Button.inline(f'👀 {views}',data='seen')])
                
            except Error as e:
                logger.error(f"Error --> {e}", exc_info=True)
            finally:
                con.close()  
            likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
            msg_id = int(get[2])
            message = await client.get_messages(user_id, ids=msg_id)
            msg = await client.send_message(event.chat_id, message, buttons=likesbutton)
            id = text.split('get-')[1]
            await client.send_message(event.chat_id,'فایل بالا تا یک دقیقه دیگر پاک میشود \nلطفا آن را در سیو مسیجتان ذخیره کنید!',buttons =[Button.inline('دانلود مجدد♻️',data =f'get-{id}')] )
            x =await get_tab()
            if x[1]!=0:
                mess = await client.get_messages(x[1], ids=x[2])
                await mess.forward_to(event.chat_id)
            await asyncio.sleep(date)
            await msg.delete()
        else:
            await event.reply('دیتای مورد نظر شما موجود نمی باشد!')
            
    elif joined and 'album' in text and not start and not ban:
        add_data = await add_userdata(id,time)
        id = text.split('album-')[1]
        get = await check_media(id,haw = 'album')
        if get:
            await add_seen(id,haw='album')
            user_id = get[1]
            views = get[3]
            likes = get[4]
            date = 60
            likesbutton = []
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM likeandviewsettings')
                settings = cur.fetchall()
                view_status = settings[1][1]
                like_status = settings[0][1]
                if view_status == 0:
                    likesbutton.append([Button.inline(f'🤍 {likes}',data=f'alke={id}-{event.chat_id}')])
                if like_status == 0:
                    likesbutton.append([Button.inline(f'👀 {views}',data='seen')])
                
            except Error as e:
                logger.error(f"Error --> {e}", exc_info=True)
            finally:
                con.close()  
            likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
            msg_id = get[2]
            ids = eval(msg_id)
            messages =[]
            for id in ids:
                message = await client.get_messages(user_id, ids=id)
                if message is not None and message.text != "":
                    msg = await client.send_message(event.chat_id, message,buttons=likesbutton)
                else:
                    msg = await client.send_message(event.chat_id,"...",buttons=likesbutton)
                messages.append(msg)
            id = text.split('album-')[1]
            await client.send_message(event.chat_id,'فایل بالا تا یک دقیقه دیگر پاک میشود \nلطفا آن را در سیو مسیجتان ذخیره کنید!',buttons =[Button.inline('دانلود مجدد♻️',data =f'album-{id}')] )
            x =await get_tab()
            if x[1]!=0:
                mess = await client.get_messages(x[1], ids=x[2])
                await mess.forward_to(event.chat_id)
            await asyncio.sleep(date)
            for msg in messages:
                await msg.delete()
        else:
            await event.reply('دیتای مورد نظر شما موجود نمی باشد!')
    elif ban:
        await event.reply('شما بن شدید و حتی فایل را نمی توانید دریافت کنید!')

    
    elif admin and not start:
        await event.respond("خوش اومدی ادمین جون:)",buttons=go_admin_pan)
        user = await ckek_user_to_add(id)
        if not user:
            add_data = await add_userdata(id,time)


@client.on(events.NewMessage(func=lambda e: e.is_private))
async def starthndr(event):
    text = event.raw_text
    id = event.chat_id
    admin = addmins(id) 
    if admin:
        if text == 'آپلود آلبومی':
            vaziat = await directfile(select=True)
            try:
                if int(vaziat) == 0:
                    x = await directfile(edit='off')
                async with client.conversation(event.chat_id, timeout=600) as conv:
                    await conv.send_message(
                        'لطفا اول فایل‌های خود را بفرستید و سپس "اتمام" را بزنید!',
                        buttons=[[Button.text('برگشت', resize=True), Button.text('اتمام')]]
                    )
                    msg_ids = []
                    while True:
                        new = await conv.get_response()
                        if new.media:
                            msg_ids.append(new.id)
                        elif new.text in ['اتمام', '/start', 'برگشت']:
                            break
                        else:
                            await conv.send_message('دستور نامعتبر است!', buttons=go_admin_pan)
                            break
                    if len(msg_ids) == 0:
                        if new.text=='اتمام':
                            await conv.send_message(
                                'چه انتظاراتی دارید؟!\nفایلی نفرستادید که آلبومی ساخته شود!',
                                buttons=go_admin_pan
                            )
                        else:
                            pass
                    else:
                        time = event.date
                        album_id = str(uuid.uuid4().hex[:15].upper())
                        media = await addgroup(album_id, id, str(msg_ids),time)
                        if media  and not new.text in ['/start','برگشت'] and not len(msg_ids)==0:
                            await event.reply(
                                                f'فایل شما با موفقیت آپلود شد!\n\nلینک:\nhttps://t.me/{bot_name}?start=album-{album_id}',
                                                link_preview=False,
                                                buttons=go_admin_pan
                                                )
                        else:
                            await event.reply('آپلود موفقیت‌آمیز نبود، لطفاً مجدداً تلاش کنید.', buttons=go_admin_pan)
            except asyncio.TimeoutError:
                await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار برای دریافت فایل 10 دقیقه می باشد!', buttons=go_admin_pan)
            except Exception as e:
                await client.send_message(id, f'ایرادی پیش آمد: {e}', buttons=go_admin_pan)
            finally:
                if int(vaziat) == 0:
                    await directfile(edit='on')
        if text == 'آپلود':
            vaziat = await directfile(select=True)
            try:
                if int(vaziat)==0:
                    x = await directfile(edit='off')
                async with client.conversation(event.chat_id, timeout=600) as conv:
                    await conv.send_message('لطفا فایل خود را بفرستید!',buttons=[Button.text('برگشت',resize=True)])
                    response = await conv.get_response()
                    if response.text=='برگشت':
                        pass
                    elif response.media:
                        #print(response.stringify())
                        msg_id = response.id
                        user_id = response.peer_id.user_id
                        id = str(uuid.uuid4().hex[:15].upper())
                        media = await add_media(id,user_id,int(msg_id))
                        if media:
                            await event.reply(f'فایل شمابا موفقیت آپلود شد!\n\nلینک:\nhttps://t.me/{bot_name}?start=get-{id}',link_preview=False,buttons = go_admin_pan)
                        else:
                            await event.reply('آپلود شما موفقیت آمیز نبود لطفا مجددا تلاش نمایید',buttons = go_admin_pan)
            
            except asyncio.TimeoutError:
                await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
            except Exception as e:
                await client.send_message(id,f'ایرادی پیش اومد : {e}')
            finally:
                await asyncio.sleep(1)
                if int(vaziat)==0:
                    x = await directfile(edit='onn')
        if text == 'برگشت':
            await event.reply('به صفحه اصلی برگشتید!',buttons = go_admin_pan)

        elif text.lower()=="مدیریت" :
            await client.send_message(event.chat_id,'ادمین گرامی به پنل مدیریت خوش اومدین:))',buttons=admin_panel_murkup)
        elif text == 'برگشت به پنل':
            await event.reply('به پنل ادمین برگشتید!',buttons = go_admin_pan)
        elif text=='آمار ربات':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM users')
                data = cur.fetchall()
                users=str(len(data))
                cur.execute(f'SELECT * FROM files')
                dataf = cur.fetchall()
                cur.execute(f'SELECT * FROM grfiles')
                dataa = cur.fetchall()
                files=str(len(dataf)+len(dataa))
                cur.execute(f'SELECT * FROM likes')
                data = cur.fetchall()
                likes=str(len(data))
                adminfiles = 0
                cur.execute(f'SELECT * FROM botjoins')
                data = cur.fetchall()
                channel_url=str(len(data))
                cur.execute("SELECT SUM(views) FROM files")
                seenf = cur.fetchone()[0]
                cur.execute("SELECT SUM(views) FROM grfiles")
                seena = cur.fetchone()[0]
                seen = int(seena) if seena is not None else 0 + int(seenf) if seenf is not None else 0
                client.parse_mode = 'markdown'
                cur.execute("SELECT * FROM users_update")
                update = cur.fetchone()
                if update[1] != 0:
                    percent = update[1]/int(users)
                else:
                    percent = 0
                date = update[3].split(' ')[0]
                text =f'**>> آمار ربات:\n\n__ •  تعداد کاربران__ : {users}__\n__ • تعداد کل فایل های آپلود شده__ : {files}\n__ • تعداد لایک های انجام شده__ : {likes}\n__ • تعداد بازدید های کل__ : {seen}\n__ • تعداد قفل ها__ : {str(channel_url)}**'    
                text = text+f'**\n_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_⁠_\n>> بروزرسانی های کاربران:\n\n__ • تاریخ آخرین آپدیت__ : {date}\n__ • کاربران فعال__ : {update[1]}\n__ • کاربران غیر فعال__ : {update[2]}\n__ • {round(percent,2)} درصد کاربران ربات فعال هستند!**'
            except Error as e:
                logger.error(f"Error --> {e}", exc_info=True)
            finally:
                con.close()
            await event.reply(text)
        elif text== 'BACKUP ♻️':
            await client.send_message(event.chat_id,'لطفا انتخاب کنید!',buttons = back_up)

        elif text == 'دیتابیس':
            await event.reply('فایل دیتابیس',file=f'{dirbase}/data.db',buttons = back_up)

        elif text == 'فایل آپلودر':
            await event.reply('فایل آپلودر',file=f'{dirbase}/uploaderben.py',buttons = back_up)
        elif text == 'فایل log':
            try:
                await event.reply('فایل لاگ',file=f'{dirbase}/nohup.out',buttons = back_up)
            except ValueError:
                await event.reply('فایل وجود ندارد!')
        elif text == 'session':
            await event.reply('سشن فایل که برای لاگین استفاده شده',file=f'{dirbase}/uploader.session',buttons = back_up)
        elif text == 'کاربران' :
            await event.reply('لطفا از پایین انتخاب کنید!',buttons = users_but)
        elif text == 'دریافت ده کاربر اخیر':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute('SELECT id FROM users ORDER BY joined_at DESC LIMIT 10;')
                data = cur.fetchall()
                mentions = "ده کاربر اخیر :\n"
                num = 1
                client.parse_mode = 'html'
                for x in data:
                    name =await username(int(x[0]))
                    mentions += f'({num}) <a href="tg://user?id={x[0]}">{name}</a> \n'
                    num += 1
                await event.reply(mentions)
            except Error as e:
                await event.reply('متاسفانه مشکلی زخ داد!')
            finally:
                con.close()
        elif text == 'دریافت همه کاربران':
            karbaran = [
        [Button.text('دریافت متنی', resize=True), Button.text('فایل اکسل')],
        [Button.text('برگشت'),Button.text('فایل تکست')]
    ]
            await event.reply(
        'لطفا انتخاب کنید\nممکن است دریافت متنی به دلیل حجم بالای کاربران در دسترس نباشد!',
        buttons=karbaran
    )

        elif text == 'دریافت متنی':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute('SELECT id FROM users')
                data = cur.fetchall()
                users = data
                users_list = []
                for item in users:
                    id, = item
                    users_list.append(id)

                client.parse_mode = 'html'
                mentions = ""
                num = 1
                for index, user in enumerate(users_list):
                    name = await username(int(user))
                    mentions += f' ({num}) <a href="tg://user?id={user}">{name}</a> '
                    num+=1

                    # هر 25 کاربر را ارسال کن
                    if (index + 1) % 25 == 0:
                        await event.reply(mentions)
                        mentions = ""  # Reset the mentions for the next batch

                # ارسال باقی‌مانده کاربران (اگر تعداد کاربران مضرب 25 نباشد)
                if mentions:
                    await event.reply(mentions)

            except Error as e:
                await event.reply('کاربران شما بیش از آن بود که بتوانم بگویم شما میتوانید از فایل دیتا بیس به کاربرانتان دسترسی داشته باشید!')
            finally:
                con.close()
        elif text == 'فایل اکسل':
            update = await set_exel()
            file = (dirbase+r'/users.xlsx')
            # print(file)
            await event.reply('فایل کاربران به صورت اکسل',file=file)
            os.remove(file)
        elif text =='فایل تکست':
            # Using Path from pathlib
            file_path = Path(dirbase+r'/users.txt')
            # print(file_path)
            # Open the file in write mode using with statement
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM users')
                data = cur.fetchall()
                users = data
                users_list = []
                with file_path.open('w') as file:
                    file.write('# USERS LIST TXT FILE\n')
                    for item in users:
                        name = await username(item[0])
                        file.write(f'NAME : {name} - USER ID : {item[0]} - JOINED AT : {item[3]} - BAN : {"NO" if item[1] == 0 else "YES"} - IS ADMIN : {"NO" if item[2] == 0 else "YES"}\n')
                await event.reply('فایل کاربران به صورت تکست',file=file_path)
                os.remove(file_path)
            except Error as e:
                logger.error(f"Error --> {e}", exc_info=True)
                await event.reply('متاسفانه مشکلی رخ داد!\n',e)
            finally:
                con.close()
        elif text =='جوین اجباری':
            await event.reply('انتخاب کن', buttons=set_join)
        elif text =='تنظیمات':
            await event.reply('انتخاب کن', buttons=set_pannel)
        elif text =='ادمین ها':
            await event.reply('انتخاب کن', buttons=set_add)
        elif text == 'متون':
            await event.reply('انتخاب کن',buttons=moton)
        elif text == 'افزودن جوین اجباری':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message('لطفا اول ربات را در کانال یا گروه مد نظر ادمین کنید سپس لینک را با https://t.me بفرستید!')
                    response =await conv.get_response()
                    channel_username = response.text
                    check = False
                    if '">' in response.text:
                        channel_username = response.text.split('">')[1].split('</a>')[0]
                    elif '@' in response.text:
                            channel_username=response.text.split('@')[1]                   
                    elif 'https://t.me/https://t.me/' in response.text:
                        channel_username= response.text.split('https://t.me/https://t.me/')[1]
                    if 'https://t.me/' in channel_username:
                        channel_username= channel_username.split('https://t.me/')[1]
                    # print(channel_username)
                    await conv.send_message(f'https://t.me/{channel_username}')
                    await conv.send_message('اگر لینک بالا درست است\nحالا لطفا یک پیام از کانال فوروارد کنید!')
                    channel_id = 0
                    response= await conv.get_response()
                    #print(response.stringify())
                    channel_id = response.fwd_from.from_id.channel_id
                    # print(channel_id)
                    if channel_id!=0:
                        check = True
                    #await conv.send_message('لینک رو درست بفرست')
                    if response.text in ['برگشت','/start']:
                        check = False
                    if check:
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            entity = (channel_username,channel_id)
                            cur.execute('INSERT OR IGNORE INTO botjoins VALUES(?,?)',entity)
                            con.commit()
                            await conv.send_message(f'تنظیم جوین اجباری با موفقیت انجام شد!\nلینک کانال جوین : [ https://t.me/{channel_username} ]\nchannel id = {channel_id}\nتوسط [ {event.chat_id} ]',link_preview=False)
                        except Error as e:
                            await conv.send_message(f'متاسفانه مشکلی توی افزودن کانال به دیتابیس پیش اومد\n{e}')
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    if "'NoneType' object has no attribute 'from_id'" in str(e):
                        pass
                    else:
                        await conv.send_message(f'متاسفانه خطایی رخ داد! {e}')


        elif text == 'حذف جوین اجباری':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message('لطفا لینک کانالی که میخواهید از جوین ها حذف کنید وارد کنید!')
                    response =await conv.get_response()   
                    # print(response.text)        
                    if response.text == 'برگشت' or response.text =='/start':
                        pass
                    else:
                        channel_username=response.text
                        if '">' in response.text:
                            channel_username = response.text.split('">')[1].split('</a>')[0]
                        elif '@' in response.text:
                                channel_username=response.text.split('@')[1]                   
                        elif 'https://t.me/https://t.me/' in response.text:
                            channel_username= response.text.split('https://t.me/https://t.me/')[1]
                        if 'https://t.me/' in channel_username:
                            channel_username= channel_username.split('https://t.me/')[1]
                        # print(channel_username)
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            cur.execute(f'DELETE FROM botjoins WHERE id = "{channel_username}" ')
                            con.commit()
                            await conv.send_message(f'کانال : [ {channel_username} ]\nاز جوین های اجباری حذف شد!',link_preview=False)
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
                            await conv.send_message(f'این کانال از قبل هم جوین اجباری نبود🗿\nایدی کانالی که میخواستی حذف کنی :\n https://t.me/{channel_username}\nارور: {e}',link_preview=False)
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه خطایی رخ داد! {e}')

        elif text == 'لیست جوین ها':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM botjoins')
                data = cur.fetchall()
                text = f'لیست جوین های اجباری \n'
                for chan in data:
                    text+=f' https://t.me/{chan[0]}  - ایدی {chan[1]}'
                await client.send_message(event.chat_id,text,link_preview=False)
                
            except Error as e:
                await conv.send_message(f'مشکلی در گرفتن جوین ها از دیتابیس رخ داد!')
            finally:
                con.close()

        elif text == 'افزودن ادمین':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message('لطفا ایدی عددی کاربری را که میخواهید ادمین کنید ارسال کنید\nایدی عددی را میتوانید از @userinfobot بگیرید!')
                    response =await conv.get_response()
                    if response.text == 'برگشت' or response.text == '/start':
                        pass
                    else:
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            entity = (response.text,)
                            cur.execute('INSERT OR IGNORE INTO admins VALUES(?)',entity)
                            cur.execute(f'UPDATE users SET is_admin = 1 WHERE id= {response.text}')
                            con.commit()
                            await conv.send_message(f'کاربر {response.text} ادمین شد!')
                            await client.send_message(int(response.text),'شما در این ربات ادمین شدید لطفا برای کار کردن مجدد ربات /start را بزنید!',buttons = admin_panel_murkup)
                        
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
                            await conv.send_message(f'متاسفانه مشکلی توی دیتابیس پیش اومد\n{e}')
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')
        elif text =='حذف ادمین':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                await conv.send_message('لطفا ایدی عددی ادمین را برای عذل بفرستید')
                response =await conv.get_response()
                if response.text == 'برگشت' or response.text =='/start':
                    pass
                else:
                    try:
                        x = True
                        con = sqlite3.connect('data.db')
                        cur = con.cursor()
                        cur.execute(f'DELETE FROM admins WHERE user_id = "{response.text}" ')
                        cur.execute(f'UPDATE users SET is_admin = 1 WHERE id= {response.text}')
                        con.commit()
                        if x:
                            await conv.send_message(f'ادمین {response.text} به کاربر عادی عذل شد!')
                            await client.send_message(int(response.text),'شما از ادمینی عذل شدید لطفا برای کار کردن مجدد با ربات دستور /start را وارد کنید!',buttons = main_markup)
                        if not x:
                            await conv.send_message(f'کاربر {response.text} از قبل ادمین نبود!')
                    except Error as e:
                        logger.error(f"Error --> {e}", exc_info=True)
                        await conv.send_message(f'کاربر ادمین ربات نبود یا مشکلی پیش اومد')
                    finally:
                        con.close()

        elif text == 'لیست ادمین ها':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM admins')
                data = cur.fetchall()
                text = f'لیست ادمین ها : \n'
                client.parse_mode = 'html'
                for admin in data:
                    text+=f'- {admin[0]} | <a href="tg://user?id={admin[0]}">ADMIN</a>'
                await client.send_message(event.chat_id,text,link_preview=False)
                
            except Error as e:
                await conv.send_message(f'مشکلی در گرفتن جوین ها از دیتابیس رخ داد!')
            finally:
                con.close()
        elif text== 'متن استارت':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message('لطفا متنی که میخوای تنظیم بشه رو بفرست')
                    response =await conv.get_response()
                    if response.text == 'برگشت' or response.text == '/start':
                        pass
                    else:
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            cur.execute("SELECT * FROM settexts WHERE matn = 'START'")
                            data = cur.fetchall()
                            if data :
                                cur.execute("UPDATE settexts SET text = ? WHERE matn = 'START'", (response.text,))
                                con.commit()
                            else:
                                entity = ('START',response.text,event.chat_id)
                                cur.execute('INSERT OR IGNORE INTO settexts VALUES(?,?,?)',entity)
                                con.commit()
                            await conv.send_message(f'متن START بروز شد!')
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
                            await conv.send_message(f'متاسفانه مشکلی توی دیتابیس پیش اومد\n{e}')
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')
        elif text == 'مشخصات کاربر':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                await conv.send_message("آیدی عددی کاربر را وارد کنید‼️",buttons=can_murkup)
                response = await conv.get_response()
                try:
                    id = int(response.text)
                    if response.text=='برگشت':
                        pass
                    else:
                        try:
                            en = await client.get_entity(id)
                            name = (utils.get_display_name(en))
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            cur.execute(f'SELECT * FROM users WHERE id = {id}')
                            data = cur.fetchone()
                            # print(data[0])
                            if data:
                                edit_users = [
                                                [Button.inline('بن',data=f'ban-{id}'),Button.inline('آنبن', data =f'unbaan-{id}')]
                                            ]
                                user = data[0]
                                ban = data[1]
                                if ban == 0:
                                    ban = '❌'
                                else:
                                    ban = '✅'
                                cur.execute(f'SELECT * FROM files WHERE user_id = {user}')
                                data = cur.fetchall()
                                uplodes = len(data)
                                cur.execute(f'SELECT * FROM likes WHERE user_id = {user}')
                                data = cur.fetchall()
                                likes = len(data)
                                await client.send_message(event.chat_id,f'آیدی فرد :   {user}\n تعداد فایل هایی که آپلود کرده :   {uplodes}\nتعداد تعداد فایل هایی که لایک کرده :   {likes}\nوضعیت بن :   {ban}',buttons=edit_users)
                            else:
                                await event.reply(f'کاربر {response.text} در ربات عضو نیست!')
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
                            await client.sened_message(event.chat_id,'متاسفانه مشکلی پیش آمده', buttons=go_admin_pan)
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    if response.text =='برگشت':
                        pass
                    else:
                        await event.reply('لطفا ایدی عددی کاربر را  وارد کنید‌ مانند\n\n12338323',buttons=go_admin_pan)
        elif text == 'ویو و لایک':
            try:
                con = sqlite3.connect('data.db')
                cur = con.cursor()
                cur.execute(f'SELECT * FROM likeandviewsettings')
                data = cur.fetchall()
                view_like_pan=[]
                for x in data:
                    if x[0]=='VIEW':
                        if x[1] == 0:
                            view_like_pan.append([Button.inline('✔ ویو',data = f'SETVIOFF')])
                        else :
                            view_like_pan.append([Button.inline('❌ ویو',data = f'SETVIONN')])
                    else:
                        if x[1] == 0:
                            view_like_pan.append([Button.inline('✔ لایک',data = f'SETLIOFF')])
                        else :
                            view_like_pan.append([Button.inline('❌ لایک',data = f'SETLIONN')])
                await event.reply('تنظیمات نمایش لایک و ویو به شرح زیر است\nبا زدن بر روی هر دکمه وضعیت آن تغییر میکند و خاموش و روشن می شود!',buttons=view_like_pan)
            except Error as e:
                logger.error(f"Error --> {e}", exc_info=True)
                await client.sened_message(event.chat_id,'متاسفانه مشکلی پیش آمده', buttons=go_admin_pan)
            finally:
                con.close()                
        elif text == 'ارسال پیام':
            time = event.date
            vaziat = await directfile(select=True)
            try:
                if int(vaziat)==0:
                    x = await directfile(edit='off')
                async with client.conversation(event.chat_id, timeout=600) as conv:
                    await conv.send_message('انتخاب کنید',buttons=s_message_panel_ad)
                    response = await conv.get_response()
                    if response.text == 'پیام':
                        await conv.send_message("پیام خود را بفرستید",buttons=can_murkup)
                        response = await conv.get_response()
                        try:
                            file=None
                            if response.media:
                                file=response.media
                            text=str(response.text)
                            
                            if response.text=='برگشت':
                                pass
                            else:
                                s_accept = [
                                [Button.text('بله',resize =True),Button.text('نه',resize=True)],
                                [Button.text('برگشت',resize=True)]
                                ]
                                await conv.send_message(f'آیا از ارسال پیام اطمینان دارید؟',buttons=s_accept)
                                pm = await conv.get_response()
                                if pm.text=='برگشت':
                                    pass
                                elif pm.text=='نه':
                                    await event.respond('اوکیه. ارسال پیام لغو شد!',buttons = go_admin_pan)
                                elif pm.text=='بله':
                                    await event.reply('**__پیامت در حال ارساله!__\nتا تموم شدن ارسال پیام منتظر بمانید و از ارسال مجدد خود داری کنید!**',buttons = go_admin_pan)
                                    try:
                                        con = sqlite3.connect('data.db')
                                        cur = con.cursor()
                                        cur.execute('SELECT id FROM users')
                                        data = cur.fetchall()  
                                        users=str(len(data))    
                                        user_succes = 0
                                        un_succes=0
                                        blocked=0
                                        deletedusers=0
                                        int_users = []
                                        for number_tuple in data:
                                            number = int(number_tuple[0])
                                            int_users.append(number)
                                        try:
                                            for id in int_users:
                                                entity = await client.get_entity(id)
                                                try:
                                                    if text !="":
                                                        await client.send_message(entity,f'{text}',file=file)
                                                    else:
                                                        await client.send_message(entity,file=file)
                                                    #await client.forward_messages(entity)
                                                    user_succes+=1
                                                    await asyncio.sleep(2)
                                                except Error as e:
                                                    un_succes +=1
                                                    # print(e)
                                                except UserIsBlockedError:
                                                    blocked +=1
                                                except InputUserDeactivatedError:
                                                    deletedusers +=1
                                        except Error as e:
                                            await event.respond(f'متاسفانه مشکلی در ارسال پام ها پیش اومد!,{e}')
                                            logger.error(f"Error --> {e}", exc_info=True)
                                        finally:
                                            percent = int(user_succes) / int(users) * 100
                                            un_succes = un_succes + blocked + deletedusers
                                            jdate = jdatetime.date.fromgregorian(date=time)
                                            time = jdate.strftime("%Y/%m/%d ")
                                            cur.execute(f'UPDATE users_update SET active = "{user_succes}",deactive ="{un_succes}",time = "{time}" WHERE id = "1"')
                                            con.commit()
                                            await client.send_message(event.chat_id,f'آمار کل ربات : {users} \nتعداد نفراتی که ربات را بلاک کرده اند: {blocked}\nتعداد اکانت هایی که حسابشان حذف شده است: {deletedusers} \nآمار ارسال پیام موفق : {user_succes} \nآمار ارسال ناموفق : {un_succes} \nدرصد موفقیت : {percent}%')                                             
                                    except Error as e:
                                        logger.error(f"Error --> {e}", exc_info=True)
                                    finally:
                                        con.close()
                                
                                else:
                                    await event.reply('به خانه برگشتید',buttons = go_admin_pan)
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
                    elif response.text == 'فوروارد':
                        await conv.send_message("پیام خود را فوروارد کنید!",buttons=can_murkup)
                        response = await conv.get_response()
                        try:
                            if response.text=='برگشت':
                                pass
                            else:
                                s_accept = [
                                [Button.text('بله',resize =True),Button.text('نه',resize=True)],
                                [Button.text('برگشت',resize=True)]
                                ]
                                await conv.send_message(f'آیا از ارسال پیام اطمینان دارید؟',buttons=s_accept)
                                pm = await conv.get_response()
                                if pm.text=='برگشت':
                                    pass
                                elif pm.text=='نه':
                                    await event.respond('اوکیه. ارسال پیام لغو شد!',buttons = go_admin_pan)
                                elif pm.text=='بله':
                                    await event.reply('**__پیامت در حال ارساله!__\nتا تموم شدن ارسال پیام منتظر بمانید و از ارسال مجدد خود داری کنید!**',buttons = go_admin_pan)
                                    try:
                                        con = sqlite3.connect('data.db')
                                        cur = con.cursor()
                                        cur.execute('SELECT id FROM users')
                                        data = cur.fetchall()  
                                        users=str(len(data))    
                                        user_succes = 0
                                        un_succes=0
                                        blocked=0
                                        deletedusers=0
                                        int_users = []
                                        for number_tuple in data:
                                            number = int(number_tuple[0])
                                            int_users.append(number)

                                        try:
                                            for id in int_users:
                                                entity = await client.get_entity(id)
                                                try:
                                                    await response.forward_to(entity)
                                                    #await client.forward_messages(entity)
                                                    user_succes+=1
                                                    await asyncio.sleep(2)
                                                except Error as e:
                                                    un_succes+=1
                                                    # print(e)
                                                except UserIsBlockedError:
                                                    blocked+=1
                                                except InputUserDeactivatedError:
                                                    deletedusers+=1
                                        except Error as e:
                                            logger.error(f"Error --> {e}", exc_info=True)
                                            await event.respond(f'متاسفانه مشکلی در ارسال پام ها پیش اومد!,{e}')
                                        finally:
                                            percent = int(user_succes) / int(users) * 100
                                            un_succes = un_succes + blocked + deletedusers
                                            jdate = jdatetime.date.fromgregorian(date=time)
                                            time = jdate.strftime("%Y/%m/%d ")
                                            cur.execute(f'UPDATE users_update SET active = "{user_succes}",deactive ="{un_succes}",time = "{time}" WHERE id = "1"')
                                            con.commit()
                                            await client.send_message(event.chat_id,f'آمار کل ربات : {users} \nتعداد نفراتی که ربات را بلاک کرده اند: {blocked}\nتعداد اکانت هایی که حسابشان حذف شده است: {deletedusers} \nآمار ارسال پیام موفق : {user_succes} \nآمار ارسال ناموفق : {un_succes} \nدرصد موفقیت : {percent}%')
                                    except Error as e:
                                        logger.error(f"Error --> {e}", exc_info=True)
                                    finally:
                                        con.close()
                                else:
                                    await event.reply('به خانه برگشتید',buttons = go_admin_pan)
                        except Error as e:
                            logger.error(f"Error --> {e}", exc_info=True)
            except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
            except Exception as e:
                await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')                
            finally:
                await asyncio.sleep(1)
                if int(vaziat)==0:
                    x = await directfile(edit='onn')
        elif text == 'روشن/خاموش کردن بخش ها':
            onnoff_button = [
                [Button.text('لینک مستقیم',resize=True),Button.text('ویو و لایک')],
                [Button.text('برگشت')]
            ]
            await event.reply('لطفا از منوی پایین انتخاب کنید!',buttons=onnoff_button)
        elif text == 'لینک مستقیم':
            direct = await directfile(select=True)
            if int(direct) == 0:
                x = '✅'
            else:
                x = '❌'
            await client.send_message(int(id),f'وضعیت تبدیل مستقیم فایل ارسالی به لینک: {x} \nلطفا برای روشن یا خاموش کردن آن از دکمه زیر استفاده کنید!\nتوضیحات این آپشن: اگر این گزینه فعال باشد هر فایلی برای ربات بفرستید درجا لینک آن را دریافت میکنید اما اگر این گزینه غیر فعال باشد این امکان وجود ندارد و برای آپلود هر فایل باید قمت مد نظر را انتخاب کنید!',buttons=[[Button.inline('خاموش کردن',data='off'),Button.inline('روشن کردن',data='onn')]])
        elif text== 'تنظیم تبلیغ':
            vaziat = await directfile(select=True)
            try:
                if int(vaziat)==0:
                    x = await directfile(edit='off')
                async with client.conversation(event.chat_id,timeout=600) as conv:
                    try:
                        await conv.send_message('انتخاب کن',buttons=tab_button)
                        response = await conv.get_response()
                        if response.text == 'ثبت تبلیغ جدید':
                            await conv.send_message('لطفا پیامی که میخواهید به عنوان تبلیغ ثبت شود را بفرستید ')
                            response = await conv.get_response()
                            if response.text == 'برگشت' or response.text == '/start':
                                pass
                            else:
                                message=response
                                try:
                                    con = sqlite3.connect('data.db')
                                    cur = con.cursor()
                                    msg_id = response.id
                                    cur.execute(f"UPDATE tabligh SET user_id = '{event.chat_id}', message_id = {msg_id} WHERE id = 0") #آپدیت
                                    con.commit()
                                    await conv.send_message('پیام شما به عنوان تبلیغ ثبت شد!')
                                except Error as e:
                                    await event.reply('متاسفانه مشکلی زخ داد!')
                                finally:
                                    con.close()
                        elif response.text == 'حذف تبلیغ':
                            yes=[
                                [Button.text('بله',resize=True),Button.text('نه')],
                                [Button.text('برگشت')]
                                ]
                            await conv.send_message('آیا از حذف تبلیغات اطمینان داری؟',buttons=yes)
                            response = await conv.get_response()
                            if response.text == 'بله':
                                try:
                                    con = sqlite3.connect('data.db')
                                    cur = con.cursor()
                                    cur.execute(f"UPDATE tabligh SET user_id = 0, message_id = 0 WHERE id = 0") #آپدیت
                                    con.commit()
                                    await client.send_message(event.chat_id,'تبلیغ ها حذف شدن!')
                                except Error as e:
                                    await event.reply('متاسفانه مشکلی زخ داد!')
                                finally:
                                    con.close()
                            else:
                                await event.reply('به خانه برگشتید',buttons = main_markup)
                        else:
                            await event.reply('به خانه برگشتید',buttons = main_markup)
                    except asyncio.TimeoutError:
                        await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                    except Exception as e:
                        await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')
            finally:
                await asyncio.sleep(1)
                if int(vaziat)==0:
                    x = await directfile(edit='onn')
        elif text == 'تصدیق آمار':
            add_button = [
                [Button.text('افزودن بازدید',resize= True),Button.text('افزودن لایک')],
                [Button.text('برگشت'),Button.text('تنظیم رندوم لایک و بازدید')]
            ]                       
            await event.reply('لطفا انتخاب کنید!',buttons = add_button)
        elif text == 'تنظیم رندوم لایک و بازدید':
            baz_like = [
                [Button.text('وضعیت',resize=True),Button.text('تنظیم')],
                [Button.text('برگشت')]
            ]
            await event.reply('لطفا انتخاب کنید!',buttons = baz_like)
        elif text == 'تنظیم':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    #وضعیت - زمان - تعداد انتخاب فایل - تعداد لایک - تعداد بازدید
                    await conv.send_message('لطفا زمان هایی که میخواهید به طور مداوم انجام شود به دقیقه وارد کنید برای مثال: 10 یعنی هر 10 دقیقه یک بار')
                    response = await conv.get_response()
                    if response.text == 'برگشت' or response.text == '/start':
                        pass
                    else:
                        time = int(response.text)
                        await conv.send_message('لطفا تعداد رکورد هایی که میخواهید به انها لایک و بازدید اضافه شود وارد کنید\nمثال: 5 یعنی در هر دفعه 5 فایل انتخاب شوند')
                        response = await conv.get_response()
                        if response.text == 'برگشت' or response.text == '/start':
                            pass
                        else:
                            count = int(response.text)
                            await conv.send_message('لطفا  حد اکثر تعداد لایک هایی که میخواهید به پست ها اضافه شود وارد کنید!\nدر این بخش به صورت خودکار عددی بین 1 تا عدد مورد نظر شما به صورت رندوم انتخاب میشود')
                            response = await conv.get_response()
                            if response.text == 'برگشت' or response.text == '/start':
                                pass
                            else:
                                likes = int(response.text)                                    
                                await conv.send_message('لطفا حداکثر تعداد بازدید هایی که میخواهید به پست اضافه شود وارد کنید\nدر این بخش به صورت خودکار عددی بین 1 تا عدد مورد نظر شما به صورت رندوم انتخاب میشود!')
                                response = await conv.get_response()
                                if response.text == 'برگشت' or response.text == '/start':
                                    pass
                                else:
                                    views = int(response.text)
                                    try:
                                        con = sqlite3.connect('data.db')
                                        cur = con.cursor()
                                        cur.execute('SELECT * FROM setfiles')
                                        data = cur.fetchone()
                                        x = data[0]
                                        cur.execute(f"UPDATE setfiles SET vaziat ='ONN' , time = '{time}' , counts = '{count}' , likes = '{likes}' , views = '{views}' WHERE vaziat = '{x}'") #آپدیت
                                        con.commit()
                                        await conv.send_message(f'تنظیم موفقیت آمیز بود\nزمان هایی که عملیات تکرار میشود : {time} min\nتعداد پستی که هر بارانتخاب می شوند: {count}\nتعداد لایکی که به پست ها اضافه میشود: {likes}\nتعداد بازدیدی که هر پست میخورد: {views} ')
                                    except Error as e:
                                        await event.reply('متاسفانه مشکلی زخ داد!')
                                    finally:
                                        con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')

        elif text=='افزودن بازدید':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message("لطفا تعداد بازدید هایی که میخواهید به همه ی فیلم ها اضافه شود وارد نمایید!",buttons=can_murkup)
                    response = await conv.get_response()
                    if response.text == 'برگشت' or response.text == '/start':
                        pass
                    else:
                        see = response.text
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            cur.execute('SELECT id,views FROM files')
                            data = cur.fetchall()
                            tak_file = len(data)
                            for data in enumerate(data):
                                new_data=int(data[1][1])+int(see)
                                cur.execute(f"UPDATE files SET views ='{new_data}' WHERE id = '{data[1][0]}'") #آپدیت
                                con.commit()
                            cur.execute('SELECT id,views FROM grfiles')
                            grdata = cur.fetchall()
                            jam_file = len(grdata)
                            for data in enumerate(grdata):
                                new_data=int(data[1][1])+int(see)
                                cur.execute(f"UPDATE grfiles SET views ='{new_data}' WHERE id = '{data[1][0]}'") #آپدیت
                                con.commit()
                            all_file=tak_file+jam_file
                            await conv.send_message(f'افزودن بازدید با موفقیت انجام شد!\nتعداد کل فایلایی که اضافه شد: {all_file}\nفایلای گروههی: {jam_file}\nفایلای تکی: {tak_file}')
                        except Error as e:
                            await event.reply('متاسفانه مشکلی زخ داد!')
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')
        elif text=='افزودن لایک':
            async with client.conversation(event.chat_id, timeout=600) as conv:
                try:
                    await conv.send_message("لطفا تعداد لایک هایی که میخواهید به همه ی فیلم ها اضافه شود وارد نمایید!",buttons=can_murkup)
                    response = await conv.get_response()
                    if response.text == 'برگشت' or response.text == '/start':
                        pass
                    else:
                        like = response.text
                        try:
                            con = sqlite3.connect('data.db')
                            cur = con.cursor()
                            cur.execute('SELECT id,likes FROM files')
                            data = cur.fetchall()
                            tak_file = len(data)                            
                            for data in enumerate(data):
                                new_data=int(data[1][1])+int(like)
                                cur.execute(f"UPDATE files SET likes ='{new_data}' WHERE id = '{data[1][0]}'")
                                con.commit()
                            cur.execute('SELECT id,views FROM grfiles')
                            grdata = cur.fetchall()
                            jam_file = len(grdata)
                            for data in enumerate(grdata):
                                new_data=int(data[1][1])+int(like)
                                cur.execute(f"UPDATE grfiles SET likes ='{new_data}' WHERE id = '{data[1][0]}'")
                                con.commit()
                            
                            all_file=tak_file+jam_file
                            await conv.send_message(f'افزودن لایک با موفقیت انجام شد!\nتعداد کل فایلایی که اضافه شد: {all_file}\nفایلای گروههی: {jam_file}\nفایلای تکی: {tak_file}')
                        except Error as e:
                            await event.reply('متاسفانه مشکلی زخ داد!')
                        finally:
                            con.close()
                except asyncio.TimeoutError:
                    await client.send_message(id, 'زمان انتظار به پایان رسید\nو توسط سیستم جهت جلوگیری خطا به صفحه اصلی برگشتید\nزمان انتظار 10 دقیقه می باشد!', buttons=go_admin_pan)
                except Exception as e:
                    await conv.send_message(f'متاسفانه مشکلی پیش آمد\n{e}')            
        else:
            message = event.raw_text
            if is_only_link(message):
                pass
            else:
                sending = await directfile(select=True)
                if event.media and sending == 0:
                    msg_id = event.id
                    user_id = event.sender_id
                    #print(int(size),'MB')
                    id = str(uuid.uuid4().hex[:15].upper())
                    media = await add_media(id,user_id,int(msg_id))
                    if media:
                        await event.reply(f'فایل شمابا موفقیت آپلود شد!\n\nلینک:\nhttps://t.me/{bot_name}?start=get-{id}',buttons = go_admin_pan)
                    else:
                        await event.reply('آپلود شما موفقیت آمیز نبود لطفا مجددا تلاش نمایید',buttons = go_admin_pan)

@client.on(events.ChatAction)
async def handler(event):
    user_id = event.original_update.user_id
    if user_id is None:
        return
    # chanel_id = event.original_update.channel_id
    if event.user_left:
        try:
            gofl = addlocks()
            name = await username(user_id)
            client.parse_mode = 'html'
            await client.send_message(user_id,f'چرا لفت میدی قلبمو شکوندی 💔\nعشقم لطفا دوباره عضو کانال ها شو❤️‍🩹 دمدم گرم\n<a href="tg://user?id={id}">{name}</a>',buttons=gofl)
        except Exception as e:
            pass
        except AttributeError:
            pass


@client.on(events.NewMessage(func=lambda e: e.is_private))
async def starthndr(event): 
    text = event.raw_text
    x =await ckekuser(event.chat_id)
    ban = await check_ban_user(event.chat_id)
    time = event.date
    id = event.chat_id
    admin = addmins(id)
    if not ban :
        if not admin: 
            if not x and 'get' not in text and 'album' not in text:
                gofl = addlocks()
                gofl =gofl+taiid
                await client.send_message(event.chat_id,'لطفا برای حمایت ما در کانال اسپانسر عضو بشید❤️',buttons=gofl)
            elif x == 'Bot Admin Error':
                try :
                    await client.send_message(owner,f'#اطلاعیه باگ \nربات داخل همه کانال ها عضو نیست \nلطفا برای جلوگیری از باگ زدن ربات برای کاربران ربات را داخل همه ی کانال های جوین اجباری ادمین کنید!\nاین باگ در موقع استفاده کاربر با ایدی {event.chat_id} رخ داد!')
                except ValueError:
                    await client.send_message(event.chat_id,'مشکلی در جوین های ربات رخ داده است \nلطفا بعدا مجددا تلاش کنید!')
            else:
                if text == 'برگشت':
                    await event.reply('به صفحه اصلی برگشتید!',buttons = main_markup)
                elif text == '/start':
                    start_text = await update_text('START')
                    add_data = await add_userdata(event.chat_id,time)
                    await event.reply(f"{start_text}",buttons=main_markup)
    else :
        await event.reply('شما از ربات بن شده اید و اجازه استفاده از آن را ندارید!')


@client.on(events.CallbackQuery())
async def callhndler(event):
    data = event.data.decode()
    user_id = event.sender_id
    if 'Mess' in data:
        await event.answer()
        karbar_id = int(data.split('-Mess-')[0])
        messageid =data.split('Mess-')[1]
        message_id =int(messageid.split('-')[1].split('+')[0])
        karbar_message_id = int(messageid.split('-')[0])
        counter = int(messageid.split('+')[1]) + 1
        sup_butoon=[
                [Button.inline('پاسخ مجدد',data=f'{karbar_id}-Mess-{karbar_message_id}-{message_id}+{counter}')],
                [Button.inline('خوانده شده✔',data=f'isreded')]
            ]
        client.parse_mode = 'html' 
        name = await username(karbar_id)
        await event.edit(f"پیام جدید از کاربر با ایدی {karbar_id} | <a href='tg://user?id={karbar_id}'>{name}</a>\n تعدا پاسخ های ارسال شده: {counter}",buttons=sup_butoon)
        name = await username(user_id)
        support_channel = await client.get_entity(support_channel_id)
        text = f"لطفا جوابتون رو در ربات ارسال کنید\n<a href='tg://user?id={user_id}'>{name}</a>"
        pm = await client.send_message(entity=support_channel , reply_to = message_id,message= text,buttons=[[Button.inline('کنسل',data=f'cancel')]])
        async with client.conversation(user_id, timeout=600) as conv:
            try:
                await conv.send_message(message='لطفا پیامتو برای پاسخ به کاربر بفرست',buttons=[[Button.text('برگشت',resize = True)]])
                response = await conv.get_response()
                file=None
                if re.search(r'http[s]?://', response.text):
                    file = None 
                elif response.media:
                    file=response.media
                text=str(response.text)
                if text=='برگشت' or text == '/start':
                    pass
                else:
                    await response.reply('پیامت ارسال شد!',buttons = go_admin_pan)
                    await client.send_message(entity = karbar_id , reply_to = karbar_message_id,message='پاسخ ادمین:\n'+text,file=file,buttons=main_markup,link_preview=False)
                    await client.send_message(entity = support_channel , reply_to = message_id ,message=f"پاسخ جدید توسط  {user_id} ارسال شد! | <a href='tg://user?id={user_id}'>{name}</a>")                  
                    await pm.edit(buttons= Button.clear())
            except asyncio.TimeoutError:
                await client.send_message(user_id,'خیلی منتظرت موندم متاسفانه پیامتو نفرستادی😢', buttons = go_admin_pan)
            except Exception as e:
                await conv.send_message(f'متاسفانه خطایی رخ داد!')
    elif 'isreded' == data:
        await event.answer(f'این پیام قبلا خوانده شده!',alert=True)
    elif 'read' in data:
        await event.answer(f'این پیام خوانده شد!',alert=True)
        karbar_id = int(data.split('-read-')[0])
        messageid =data.split('read-')[1]
        message_id =int(messageid.split('-')[1].split('+')[0])
        karbar_message_id = int(messageid.split('-')[0])
        counter = int(messageid.split('+')[1])
        sup_butoon=[
                    [Button.inline('پاسخ',data=f'{karbar_id}-Mess-{karbar_message_id}-{message_id}+{counter}')],
                    [Button.inline('خوانده شده✔',data=f'isreded')]
                ]
        await event.edit(buttons = sup_butoon)
    elif 'cancel' == data:
        await event.answer(f'عملیات کنسل شد!',alert=True)
        await event.edit(buttons=Button.clear())
        await client.send_message(entity = user_id,message='عملیات کنسل شد!',buttons = go_admin_pan)
@client.on(events.NewMessage(func=lambda e: e.is_private))
async def starthndr(event): 
    text = event.raw_text
    x =await ckekuser(event.chat_id)
    ban = await check_ban_user(event.chat_id)
    id = event.chat_id
    admin = addmins(id)
    if not ban :
        if not x:
            pass
        else:
            if text == 'دریافت جدید ترین ها':
                try:
                    con = sqlite3.connect('data.db')
                    cur = con.cursor()
                    cur.execute('SELECT id FROM grfiles ORDER BY created_at DESC LIMIT 10;')
                    data = cur.fetchall()
                    text = 'جدید ترین فیلم های اپلود شده:\n'
                    num = 1
                    for x in data:
                        text+=f'{num} ) https://t.me/{bot_name}?start=album-{x[0]}\n'
                        num += 1
                    text+='𝐉𝐨𝐢𝐧☞ @LensMovie'
                    await event.reply(text,link_preview=False)
                except Error as e:
                    await event.reply('متاسفانه مشکلی زخ داد!')
                finally:
                    con.close()                
            elif text == 'درخواست یا پیشنهاد فیلم':
                async with client.conversation(event.chat_id, timeout=600) as conv:
                    client.parse_mode = 'md'
                    try:
                        text = '''**
در این بخش می تونید با ادمبن ها ارتباط برقرار کنید یا فیلم یا سریالی رو پیشنهاد یا درخواست بدید که در چنل قرار بگیره
اگر که دنبال فیلم یا سریالی هستید و قسمتی یا سکانسی از فیلم رو دارید یا حتی داستان فیلم رو می دونید ولی اسم فیلم رو پیدا نمی کنید می تونید از این بخش استفاده کنید
ادمین ها پیام شما را دریافت و در اولین فرصت به آن پاسخ خواهند داد!
در این بخش ارسال فایل / ویدیو / استیکر/ گیف / موزیک / عکس و متن مجاز است**
مثال:
__لطفا فیلم tenet را با دوبله فارسی در کانال قرار بدید__
〰〰〰〰〰〰〰〰〰〰
__من چند وقته دنبال فیلمی در ژانر درام و جنایی می گردم که اسمشو نمیدونم
فیلم بر اساس داستان واقعی در مورد قتل های سریالی که در بین سال های 1986 تا 1991 در کره اتفاق افتاد است__
〰〰〰〰〰〰〰〰〰〰
__یا ارسال سکانسی از فیلم__

𝐉𝐨𝐢𝐧☞ @LensMovie
                    '''
                        await conv.send_message(text,buttons=[[Button.text('برگشت',resize = True)]])
                        response = await conv.get_response()
                        file=None
                        if response.media:
                            file=response.media
                        text=str(response.text)
                        if text=='برگشت' or text == '/start':
                            pass
                        else:
                            await client.send_message(entity = event.chat_id , reply_to = response.id,message='پیام شما با موفقیت دریافت شد\nپاسخ ادمین همینجا برایتان ارسال خواهد شد\nممنون از شکیباییتون🥰',buttons=main_markup)
                            client.parse_mode = 'html'
                            name =await username(event.chat_id)
                            support_channel = await client.get_entity(support_channel_id)                    
                            msg = await response.forward_to(support_channel)
                            sup_butoon=[
                                            [Button.inline('پاسخ',data=f'{event.chat_id}-Mess-{response.id}-{msg.id}+0')],
                                            [Button.inline('خوانده نشده❌',data=f'{event.chat_id}-read-{response.id}-{msg.id}')]
                                     ]
                            counter = 0
                            await msg.reply(f"پیام جدید از کاربر با ایدی {event.chat_id} | <a href='tg://user?id={event.chat_id}'>{name}</a>\n تعدا پاسخ های ارسال شده: {counter}",buttons=sup_butoon)                  
                    except asyncio.TimeoutError:
                        await client.send_message(event.chat_id,'خیلی منتظرت موندم متاسفانه پیامتو نفرستادی😢', buttons=main_markup)
                    except Exception as e:
                        await conv.send_message(f'متاسفانه خطایی رخ داد!')

    else :
        await event.reply('شما از ربات بن شده اید و اجازه استفاده از آن را ندارید!')

can_murkup = [
    [Button.text('برگشت',resize=True)]
]
@client.on(events.CallbackQuery(func=lambda e: e.is_private))
async def callhndler(event):
    data = event.data.decode()
    user_id= event.sender_id
    x =await ckekuser(user_id)
    ban = await check_ban_user(event.chat_id)
    if 'ckekjoin' in data and not ban:
        if x:
            await event.answer('عضویت شما تایید شد!')
            await event.delete()
        else:
            await event.answer('لطفا اول در کانال ها جوین شوید سپس این دکمه را بزنید',alert=True)

    if 'get' in data and not ban:
        await event.answer(f'SENDING...!')
        x =await ckekuser(user_id)
        if x:
            id = data.split('get-')[1]
            get = await check_media(id,haw = 'get')
            if get:
                await add_seen(id,haw='get')
                user_id = get[1]
                views = get[3]
                likes = get[4]
                date = 60
                likesbutton = []
                try:
                    con = sqlite3.connect('data.db')
                    cur = con.cursor()
                    cur.execute(f'SELECT * FROM likeandviewsettings')
                    settings = cur.fetchall()
                    view_status = settings[0][1]
                    like_status = settings[1][1]
                    if view_status == 0:
                        likesbutton.append([Button.inline(f'🤍 {likes}',data=f'like={id}-{event.chat_id}')])
                    if like_status == 0:
                        likesbutton.append([Button.inline(f'👀 {views}',data='seen')])
                    
                except Error as e:
                    logger.error(f"Error --> {e}", exc_info=True)
                finally:
                    con.close()  
                likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
                msg_id = int(get[2])
                message = await client.get_messages(user_id, ids=msg_id)
                msg = await client.send_message(event.chat_id, message, buttons=likesbutton)
                id = data.split('get-')[1]
                await client.send_message(event.chat_id,'فایل بالا تا یک دقیقه دیگر پاک میشود \nلطفا آن را در سیو مسیجتان ذخیره کنید!',buttons =[Button.inline('دانلود مجدد♻️',data =f'get-{id}')] )
                x =await get_tab()
                if x[1]!=0:
                    mess = await client.get_messages(x[1], ids=x[2])
                    await mess.forward_to(event.chat_id)
                await asyncio.sleep(date)
                await msg.delete()
            else:
                await event.answer('لطفا اول در کانال ها جوین شوید سپس این دکمه را بزنید',alert=True)



    if 'album' in data and not ban:
        await event.answer(f'SENDING...!')
        x =await ckekuser(user_id)
        if x:
            id = data.split('album-')[1]
            get = await check_media(id,haw='album')
            if get:
                await add_seen(id,haw='album')
                user_id = get[1]
                views = get[3]
                likes = get[4]
                date = 60
                likesbutton = []
                try:
                    con = sqlite3.connect('data.db')
                    cur = con.cursor()
                    cur.execute(f'SELECT * FROM likeandviewsettings')
                    settings = cur.fetchall()
                    view_status = settings[1][1]
                    like_status = settings[0][1]
                    if view_status == 0:
                        likesbutton.append([Button.inline(f'🤍 {likes}',data=f'alke={id}-{event.chat_id}')])
                    if like_status == 0:
                        likesbutton.append([Button.inline(f'👀 {views}',data='seen')])

                except Error as e:
                    logger.error(f"Error --> {e}", exc_info=True)
                finally:
                    con.close()  
                likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
                msg_id = get[2]
                ids = eval(msg_id)
                messages =[]
                for id in ids:
                    message = await client.get_messages(user_id, ids=id)
                    msg = await client.send_message(event.chat_id, message, buttons=likesbutton)
                    messages.append(msg)
                id = data.split('album-')[1]
                await client.send_message(event.chat_id,'فایل بالا تا یک دقیقه دیگر پاک میشود \nلطفا آن را در سیو مسیجتان ذخیره کنید!',buttons =[Button.inline('دانلود مجدد♻️',data =f'album-{id}')] )
                x =await get_tab()
                if x[1]!=0:
                    mess = await client.get_messages(x[1], ids=x[2])
                    await mess.forward_to(event.chat_id)
                await asyncio.sleep(date)
                for msg in messages:
                    await msg.delete()
            else:
                await event.reply('دیتای مورد نظر شما موجود نمی باشد!')
        else:
            await event.answer('لطفا اول در کانال ها جوین شوید سپس این دکمه را بزنید',alert=True)

    if 'like' in data and not ban:
        user_id = int(data.split('-')[1])
        id = data.split('=')[1].split('-')[0]
        like = await add_like(str(id),user_id,haw = 'get')
        name =await username(user_id)
        if like:
            await event.answer(f'{name} این پست لایک شد!',alert=True)
            get = await check_media(id,haw = 'get')
            if get:
                await add_seen(id,haw='get')
                views = get[3]
                likes = get[4]
                date = 60
                likesbutton = []
                try:
                    con = sqlite3.connect('data.db')
                    cur = con.cursor()
                    cur.execute(f'SELECT * FROM likeandviewsettings')
                    settings = cur.fetchall()
                    view_status = settings[1][1]
                    like_status = settings[0][1]
                    if view_status == 0:
                        likesbutton.append([Button.inline(f'🤍 {likes}',data=f'like={id}-{event.chat_id}')])
                    if like_status == 0:
                        likesbutton.append([Button.inline(f'👀 {views}',data='seen')])
                    
                except Error as e:
                    logger.error(f"Error --> {e}", exc_info=True)
                finally:
                    con.close()  
                likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
                msg = await event.edit(buttons=likesbutton)
                await asyncio.sleep(date)
                await msg.delete()
        elif not like:
            await event.answer(f'{name} شما قبلا این پست را لایک کرده اید!',alert=True)
    if 'alke' in data and not ban:
        user_id = int(data.split('-')[1])
        id = data.split('=')[1].split('-')[0]
        like = await add_like(str(id),user_id,haw = 'album')
        name =await username(user_id)
        if like:
            await event.answer(f'{name} این پست لایک شد!',alert=True)
            get = await check_media(id,haw = 'album')
            if get:
                await add_seen(id,haw='album')
                views = get[3]
                likes = get[4]
                date = 60
                likesbutton = []
                try:
                    con = sqlite3.connect('data.db')
                    cur = con.cursor()
                    cur.execute(f'SELECT * FROM likeandviewsettings')
                    settings = cur.fetchall()
                    view_status = settings[1][1]
                    like_status = settings[0][1]
                    if view_status == 0:
                        likesbutton.append([Button.inline(f'🤍 {likes}',data=f'alke={id}-{event.chat_id}')])
                    if like_status == 0:
                        likesbutton.append([Button.inline(f'👀 {views}',data='seen')])
                except Error as e:
                    logger.error(f"Error --> {e}", exc_info=True)
                finally:
                    con.close()  
                likesbutton.append([Button.inline(f'DEL {date} s❌',data='del')])
                msg = await event.edit(buttons=likesbutton)
                await asyncio.sleep(date)
                await msg.delete()
        elif not like:
            await event.answer(f'{name} شما قبلا این پست را لایک کرده اید!',alert=True)        

    elif data =='seen' and not ban:
        user_name= event.sender_id
        name =await username(user_name)
        await event.answer(f'{name} این دکمه فقط جهت نمایش است!',alert=True)
    elif data == 'del' and not ban:
        await event.answer(f'فایل مد نظر حذف شد!',alert=True)
        await event.delete()
    
    elif 'ban' in data and not ban:
        id = data.split('-')[1]
        ban = await edit_user(id,1)
        if not ban:
            await event.respond('کاربر از قبل بن شده است')
        else:
            await event.respond('کاربر مورد نظر بن شد و دیگر اجازه استفاده از ربات را ندارد!')
    elif 'unbaan' in data and not ban:
        id = data.split('-')[1]
        ban = await edit_user(id,0)
        if not ban:
            await event.respond('کاربر آزاد بود')
        else:
            await event.respond('کاربر مورد نظر آن بن شد و اجازه استفاده از ربات را دارد!')
    elif 'onn' in data :
        x = await directfile(select=True)
        if int(x) == 0:
            await event.respond('این امکان از قبل فعال بود!!!')
        else:
            x = await directfile(edit='onn')
            await event.respond('این امکان فعال شد!')
    elif 'off' in data :
        x = await directfile(select=True)
        if int(x) == 1:
            await event.respond('این امکان از قبل غیر فعال بود!!!')
        else:
            x = await directfile(edit='off')
            await event.respond('این امکان  غیر فعال شد!')
    if 'SET' in data:
        try:
            con = sqlite3.connect('data.db')
            cur = con.cursor()
            if 'SETVIOFF' == data:
                await event.answer('نمایش ویو های فیلم خاموش شد')
                cur.execute("UPDATE likeandviewsettings SET status = ? WHERE part = 'VIEW'", (1,))
                con.commit()
            elif 'SETVIONN' == data:
                await event.answer('نمایش ویو های فیلم روشن شد')
                cur.execute("UPDATE likeandviewsettings SET status = ? WHERE part = 'VIEW'", (0,))
                con.commit()   
            elif 'SETLIOFF' == data:
                await event.answer('نمایش لایک های فیلم خاموش شد')
                cur.execute("UPDATE likeandviewsettings SET status = ? WHERE part = 'LIKE'", (1,))
                con.commit()
            elif 'SETLIONN' == data:
                await event.answer('نمایش لایک های فیلم روشن شد')
                cur.execute("UPDATE likeandviewsettings SET status = ? WHERE part = 'LIKE'", (0,))
                con.commit()
            cur.execute(f'SELECT * FROM likeandviewsettings')
            data = cur.fetchall()
            view_like_pan=[]
            for x in data:
                if x[0]=='VIEW':
                    if x[1] == 0:
                        view_like_pan.append([Button.inline('✔ ویو',data = f'SETVIOFF')])
                    else :
                        view_like_pan.append([Button.inline('❌ ویو',data = f'SETVIONN')])
                else:
                    if x[1] == 0:
                        view_like_pan.append([Button.inline('✔ لایک',data = f'SETLIOFF')])
                    else :
                        view_like_pan.append([Button.inline('❌ لایک',data = f'SETLIONN')])    
            await event.edit(buttons=view_like_pan)    
        except Error as e:
            logger.error(f"Error --> {e}", exc_info=True)
        finally:
            con.close()  
            
#------------------------------------
if __name__=="__main__":
    print("<<BOT IS RUNNING...>>")
    asyncio.get_event_loop().run_forever()
    client.run_until_disconnected()