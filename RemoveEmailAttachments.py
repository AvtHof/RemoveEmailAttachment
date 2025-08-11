import sys
import os
from datetime import datetime, timedelta, date, time
import time
import json
from inspect import getsourcefile
from pathlib import Path
import platform
import imaplib
from email import message_from_bytes #, utils as email_utils
from imap_tools.message import MailMessage
# import imapclient


def get_thread_id(uid, imap_conn):
	"""Geef de X-GM-THRID terug van een bericht met een gegeven UID (bytes of str)"""
	if isinstance(uid, str):
		uid = uid.encode()
	typ, data = imap_conn.uid('fetch', uid, '(X-GM-THRID)')
	if typ != 'OK':
		logger.warning(f'Could not fetch thread id for UID {uid}')
		return None
	for line in data:
		if isinstance(line, tuple):
			parts = line[1].decode().split()
			for i, p in enumerate(parts):
				if p == 'X-GM-THRID':
					return parts[i + 1]
	return None


def get_messages_by_thread_id(thread_id, imap_conn):
	"""Haalt alle berichten op die tot een Gmail thread behoren"""
	typ, data = imap_conn.uid('search', None, f'X-GM-THRID {thread_id}')
	if typ != 'OK':
		logger.warning(f'Could not search messages for thread ID {thread_id}')
		return []

	uids = data[0].split()
	messages = []

	for uid in uids:
		typ, msg_data = imap_conn.uid('fetch', uid, '(RFC822)')
		if typ != 'OK':
			continue
		raw_msg = msg_data[0][1]
		msg = message_from_bytes(raw_msg)
		messages.append((uid.decode(), msg))

	return messages


def SaveAttachment(pFilePath, pAtt, pDate, pNotify):

	Success = False
	try:
		with open(pFilePath, 'wb') as f:
			f.write(pAtt.payload)		
			f.close()
		os.utime(pFilePath, (datetime.timestamp(pDate), datetime.timestamp(pDate)))
	
	except Exception as Ex:
			logger.exception ('Exception during saving attachment ' + pFilePath + ', exception: {}'.format(Ex))

	else:
		Success = True
		if pNotify:
			logger.info('SaveAttachment: %s written to %s' % (pAtt.filename, pFilePath))
		else:
			logger.debug('SaveAttachment: %s written to %s' % (pAtt.filename, pFilePath))
		
	return Success
	
def StripMessage(pMsg, pMailbox, pFolder, pString):

	logger.debug('Stripping attachments from message with UID %s' % pMsg.uid)
	pString += "<<Original message is: >>\r\n\r\n"
	logger.debug('Text added: %s' % pString)
	logger.debug('StripMessage: copying message')
	MsgText = pMsg.text
	new_message = email.message.EmailMessage()
	new_message["From"]    = pMsg.from_
	new_message["To"]      = pMsg.to
	new_message["Cc"]      = pMsg.cc
	new_message["Bcc"]     = pMsg.bcc
	new_message["Subject"] = pMsg.subject.replace('\r\n', '')
	new_message.set_payload(pString + MsgText)
	new_message.set_charset(email.charset.Charset("utf-8"))
	encoded_message = str(new_message).encode("utf-8")
	pMailbox.client.append(pFolder, imap_tools.MailMessageFlags.SEEN, pMsg.date, encoded_message)
	
	logger.debug('StripMessage: moving original message')
	pMailbox.move(pMsg.uid, 'Save')
	
	return

	
def Check(pFile, pTempFile, pMsg, pMailbox, pAtt, pStr, pFoldername, pRemoveLog, pIteratie = 0, pSuccess = True):

	sender_name, sender_email = email.utils.parseaddr(pMsg.from_)

	logger.debug('Check : Iteratie %d' % pIteratie)
	if not os.path.isfile(pFile):
		# file does not exist, save it
		logger.debug('Saving file %s' % pFile)
		
		if SaveAttachment(pFile, pAtt, pMsg.date, True):
			pStr += '<<Attachment %s is saved as %s>>\r\n' % (pAtt.filename, pFile)
			try:
				with open(pRemoveLog, 'a') as f:
					FirstLine = True
					logger.debug ('Msg.UID = %s' % pMsg.uid)
					logger.debug ('FirstLine = True')
					for recipient in pMsg.to:
						recipient_name, recipient_email = email.utils.parseaddr(recipient)
						logger.debug('Handling mail from %s' % recipient_email)
						if FirstLine:
							logger.debug ('Msg.UID = %s, first line' % pMsg.uid)
							logger.debug ('FirstLine = False')
							f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % (pMsg.uid, sender_name, sender_email, recipient_name, recipient_email, pMsg.subject.replace('\r\n',''), pMsg.date.strftime("%d-%m-%Y %H:%M:%S"), pFoldername, pAtt.filename.replace('\r\n',''), pFile.replace('\r\n',''), str(pAtt.size / 1e3),''))		
							FirstLine = False
						else:
							logger.debug ('Msg.UID = %s, not first line' % pMsg.uid)
							f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % ('', '', '', recipient_name, recipient_email, '', '', '', '', '', '', ''))		
					f.close()
			
			except Exception as Ex:
				logger.exception ('Exception during logging the saved file, exception: {}'.format(Ex))
				pSuccess = False
				
		else:
			pSuccess = False 

		logger.debug('pSuccess = %s' % str(pSuccess))
	
	else:
		# A file with the same name already exists
		# Check whether it is the same file or not. If not, save it with a different name
		filecmp.clear_cache()
		logger.debug ('Check : Iteratie %d: Comparing pTempFile = %s and pFile = %s' % (pIteratie, pTempFile, pFile))
		logger.debug ('Check : Iteratie %d: Files are equal = %s' % (pIteratie, str(filecmp.cmp(pTempFile, pFile, shallow=False))))
		if not filecmp.cmp(pTempFile, pFile, shallow=False):
		
			# save the path
			HeadTail = os.path.split(pFile)
			logger.debug('Head = %s' % HeadTail[0])
			logger.debug('Tail = %s' % HeadTail[1])
			
			# different file with the same name already exists, so change the name of the file to store
			pIteratie += 1
			# only split if an file extension is present
			if att.filename.find('.') != -1:
				FileName  = att.filename.split('.')[0]
				Extension = att.filename.split('.')[1]
				FileName = FileName + '_' + str(pIteratie) + '.' + Extension
				logger.debug('FileName = %s' % FileName)
			else:
				FileName = pFile + '_' + str(pIteratie)
				logger.debug('FileName = %s' % FileName)
			
			pFile = os.path.join(HeadTail[0], FileName)
			logger.debug('Check : Iteratie %d: Filename changed to %s, check again' % (pIteratie, pFile))
			logger.debug('')
			pStr, pSuccess = Check(pFile, pTempFile, pMsg, pMailbox, pAtt, pStr, pFoldername, pRemoveLog, pIteratie, pSuccess)
		
		else:
			logger.info('%s is not saved, because it already existed' % pAtt.filename)
			pStr += '<<Attachment %s is not saved, because it already existed>>\r\n' % pAtt.filename
			try:
				with open(pRemoveLog, 'a') as f:
					FirstLine = True
					logger.debug ('Msg.UID = %s' % pMsg.uid)
					logger.debug ('FirstLine = True')

					for recipient in pMsg.to:
						recipient_name, recipient_email = email.utils.parseaddr(recipient)
						logger.debug('Handling mail from %s' % recipient_email)
						if FirstLine:
							logger.debug ('Msg.UID = %s, first line' % pMsg.uid)
							logger.debug ('FirstLine = False')
							f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % (pMsg.uid, sender_name, sender_email, recipient_name, recipient_email, pMsg.subject.replace('\r\n',''), pMsg.date.strftime("%d-%m-%Y %H:%M:%S"), pFoldername, pAtt.filename.replace('\r\n',''), '' , str(pAtt.size / 1e3),'Already existed'))		
							FirstLine = False
						else:
							logger.debug ('Msg.UID = %s, not first line' % pMsg.uid)
							f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % ('', '', '', recipient_name, recipient_email, '', '', '', '', '', '', 'Already existed'))		
					f.close()
			
			except Exception as Ex:
				logger.exception ('Exception during logging the saved file, exception: {}'.format(Ex))
				pSuccess = False
			
	return pStr, pSuccess

	
# ************ Init program ********************************
# *                                                        *
# * Date: 16-07-2023                                       *
# *                                                        *
# * ConfigFileName is generated (x.py -> xConf.json )      *
# * where x.py = program name                              *
# *                                                        *
# * Disable imports/sections when not used                 *
# *                                                        *
# * 09-01-2024 AvtH: Added import of MyUtils.GetTimeStamp  *
# * 17-01-2024 AvtH: Added start delay and startup mail    *
# * 14-02-2024 AvtH: Added access to sun and moon info     *
# *                  Added exception handling for import   *
# *                  of non standard libraries             *
# *                                                        *
# **********************************************************

def AddPathToSysPath (PathToAdd):

	# Add a path to sys.path, so we can find our own standard modules

	current_path = os.path.abspath(getsourcefile(lambda:0))
	current_dir = os.path.dirname(current_path)
	parent_dir = current_dir[:current_dir.rfind(os.path.sep)]
	parent_dir = parent_dir + PathToAdd
	try:
		sys.path.insert(0, parent_dir)
	except:
		print ('Error adding path to syspath, aborting')
		time.sleep (30) # time to see the message
		sys.exit ('Error adding path to syspath')	
	return parent_dir

FileName = sys.argv[0]
ConfigFileName = Path(FileName).stem + 'Conf.json'

# Getting location of running program
pathname = os.path.dirname(sys.argv[0])
AbsolutePath = os.path.abspath(pathname)
print ('AbsolutePath = ' + AbsolutePath)

# Get the path to the config-file
AbsConfigFile = os.path.join(AbsolutePath, ConfigFileName)

if not os.path.exists(AbsConfigFile):
	raise Exception('Path to config file not found: %s' % AbsConfigFile)
	
# try to open the config-file
try:
	ConfigFile = open(AbsConfigFile,"r")
	conf = json.load(ConfigFile)
	ConfigFile.close()

except Exception as ex:
	print ('\n\nError loading configuration ' + AbsConfigFile + '\nException: \n\n'.format(ex))
	time.sleep(10) # time to see the message
	raise
	
# add the path to MyUtils to sys.path
parent_dir = AddPathToSysPath ('/MyUtils')

# and import MyLog
try:
	import MyLog
except: 
	print ('Error during import of MyLog from %s ' % parent_dir)
	sys.path.pop(0)
	time.sleep(30) # time to see the message
	sys.exit ('Error importing MyLog from %s ' % parent_dir )	

# Define where to store the logfiles
LogFilePath = conf["LogFilePath"]
# print 'LogFilePath uit config = ' + LogFilePath
if LogFilePath[:1] == '.':
	LogFilePath = os.path.join(AbsolutePath,LogFilePath[2:])
	# print '1. LogFilePath = ' + LogFilePath
else:
	if LogFilePath.lower() == 'current':
		LogFilePath = AbsolutePath
	
if not os.path.exists(LogFilePath):
	print ('Path to logfile does not exist: ' + LogFilePath + ' Changing path to ' + AbsolutePath)
	LogFilePath = AbsolutePath
	
LogFile = os.path.join(LogFilePath, conf["LogFileName"])
	
# first initialize logging of upper level before importing modules
# default levels are DEBUG for file and INFO for screen
# default behaviour is Timed Turn around. When TurnAroundInterval = 0, turn around is logfile size based on MaxBytes.
logger, ProgramName, FileDate = MyLog.InitLog(conf["AppName"], LogFile, conf["LogLevelFile"], conf["LogLevelScreen"], conf["TurnAroundInterval"], conf["TurnAroundMagnitude"], conf["BackupCount"], conf["MaxBytes"], conf["Mode"]) 
ConfigInfo = 'using configuration from ' + AbsConfigFile + ', created on ' + MyLog.ModificationDate(AbsConfigFile)
logger.info(ConfigInfo)

LogFileInfo = 'logging to ' + LogFile
logger.info(LogFileInfo)

# ***********************************************
# * comment out the following lines if not used *
# ***********************************************

try:
	# from MyUtils import jlogDebug
	# from MyUtils import jprint
	from MyUtils import CreatePath
	from MyUtils import GetSysInfo
	from MyUtils import GetTimeStamp
	from MyUtils import ZipLogFiles
	from MyUtils import DeleteFile
	# from MyAstral import GetSunInfo
	# from MyAstral import GetMoonInfo

except Exception as Ex: 
	logger.exception ('Exception during import of MyUtils from ' + parent_dir + ', exception: {}'.format(Ex))
	MyLog.StopLogging(logger)
	time.sleep(30) # time to see the message
	sys.exit ('Exception importing modules of MyUtils from % s' % parent_dir)

try:
	import MySendmail
	
except Exception as Ex: 
	logger.exception ('Error during import of MySendmail from ' + parent_dir + ', exception: {}'.format(Ex))
	MyLog.StopLogging(logger)
	time.sleep(30) # time to see the message
	sys.exit ('Error importing modules of MySendmail from % s' % parent_dir)

PowerBI_url = conf["PowerBI_url"]

# Parameter to delay the start to prevent all programs will start simultanuous after reboot or after waiting for the next day
StartDelay = conf["StartDelay"]

if not isinstance(StartDelay,int):
	StartDelay = 15
	logger.warning ('Type of StartDelay = ' + str(type(StartDelay)) + ' not int. Setting StartDelay to 15' )

OneShot = False
LoopType = conf["LoopType"]
if not isinstance(LoopType,int):
	logger.warning ('Type of LoopType = ' + str(type(LoopType)) + ' not int. Setting OneShot to False' )
else:
	if LoopType == 1:
		OneShot = True
		logger.debug ('Loop is only run once' )
	else:
		logger.debug ('Loop is run infinitely' )
		
CycleType = conf["CycleType"]
if CycleType != 'Absolute' and CycleType != 'Relative':
	logger.warning('CycleType parameter not correct, setting CycleType to Absolute')
	CycleType = 'Absolute'

logger.debug ('Giving the system %d seconds to start' % StartDelay)
time.sleep(StartDelay)
logger.debug ('And running!')

# getting system info
HostName, MyIPAddress = GetSysInfo()

# Getting timestamp
timestamp = datetime.now()
ts = timestamp.strftime("%d %b %Y %H:%M:%S")

if conf["StartupMail"] == 'True':
	# Creating and sending startup message
	logger.info('Sending startup mail')
	emailSubject = conf["AppName"] + ': [' + ts + '] ' + ProgramName + ' started on ' + HostName
	emailMessage = 'On ' + ts + ' programfile ' + ProgramName + ' with creation date ' + FileDate + ' is started on ' + HostName + ' (IP-addres ' + MyIPAddress + '), running on ' + platform.system() + ', '
	emailMessage = emailMessage + '\n' + ConfigInfo + ',\n' + LogFileInfo 

	MySendmail.SendMail(emailSubject, emailMessage)

LoopInfinitely = True

logger.debug ('End init')
# ************ End Init *********************************	

########################################
# import non standard modules          #
########################################
try:
	logger.debug('Importing non-standard modules')
	import email
	import imap_tools
	import filecmp
	
except: 
	logger.exception ('Error during import of non standard module')

	try:
		# try sending the last logfiles
		print ("Trying to send the logfiles")
		MyLog.StopLogging(logger)
		print ("Logger stopped, zipping logfiles")
		Success, Result, ZipFileName = ZipLogFiles(conf["LogFileName"], LogFilePath)
		print (Result)
		
		if Success == True:
			TSEpoch, TSStr, TSDT, TSUTC = GetTimeStamp()	
			emailSubject = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception'
			emailMessage = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception, sending zipfile ' + ZipFileName 

			try:
				MySendmail.SendMail(emailSubject, emailMessage, ZipFileName)
			except Exception as ex:
				print ('Exception raised while sending the zipfile with logfiles, exception {}'.format(ex))
			else:
				print ('Logfiles successfully sent')
			
			Success, Result = DeleteFile(ZipFileName)
			print (Result)

	except Exception as ex:
		print ('Exception raised while sending zipfile, exception: {}'.format(ex))
		pass
	
	time.sleep(30) # time to see the message
	raise


########################################
# initialize local variables           #
########################################


########################################
# start loop				           #
########################################

try:
	while LoopInfinitely:
		logger.info ('')
		
		# if OneShot, then only run once
		if OneShot == True:
			LoopInfinitely = False
		else:
			logger.info ('****** Start loop **************************************')
			logger.info ('')
		
		# Get start time of this loop
		StartLoopEpoch, StartLoopStr, StartLoopDT, StartLoopUTC = GetTimeStamp()

		# Adjust local variables according to config changes
		# Parameter for the time to wait for the next run
		TimeToWait = conf["WaitingTime"]
		if isinstance(TimeToWait, int):
			logger.debug('Time to wait = %d' % TimeToWait)
		else:
			logger.debug ('Type of TimeToWait = ' + str(type(TimeToWait)) + ' not int. Setting TimeToWait to 600')
			TimeToWait = 600

		#############################################
		# Read other parameters from config-file    #
		#############################################
		
		mailserver   = conf["Mailserver"] 
		user         = conf["E-mailAddress"]
		password     = conf["Password"]
		SaveLocation = conf["SaveLocation"]
		RemoveLog    = conf["RemoveLog"]

		#############################################
		# Do something                              #
		#############################################

		with imap_tools.MailBox(mailserver).login(user, password) as mailbox:
			logger.debug('Getting folderlist')
			folder_list = mailbox.folder.list()

			for f in folder_list:
				foldername = str(f).split('FolderInfo(name=')[1].split(',')[0]
				foldername = foldername.replace("'", "")
				logger.debug('Foldername = %s' % foldername)
				if foldername.find('[Gmail]') == -1 and foldername != 'INBOX':
					mailbox.folder.set(foldername)
					logger.debug ('Fetch messages from folder %s' % foldername)

					# Open raw IMAP-verbinding voor toegang tot X-GM-THRID
					imap_conn = imaplib.IMAP4_SSL(mailserver)
					imap_conn.login(user, password)
					# imap_utf7 = imapclient.imap_utf7.encode(foldername)
					# imap_conn.select(f'"{imap_utf7}"')
					imap_conn.select(f'"{foldername}"')

					TryToFetch = True
					FetchNr = 0

					while TryToFetch:
						TryToFetch = False
						FetchNr += 1
						logger.debug('FetchNr = %d' % FetchNr)

						msgs = mailbox.fetch(imap_tools.A(seen=False), limit=1)
						for msg in msgs:
							TryToFetch = True
							logger.debug(f'Processing message UID {msg.uid} from thread')

							try:
								thread_id = get_thread_id(msg.uid, imap_conn)
							except Exception as ex:
								logger.warning(f'Unable to get thread ID for UID {msg.uid}: {ex}')
								continue

							if not thread_id:
								logger.debug(f'No thread ID found for UID {msg.uid}, processing only this message')
								msgs_to_process = [msg]
							else:
								logger.debug(f'Fetching all messages for thread ID {thread_id}')
								thread_msgs_raw = get_messages_by_thread_id(thread_id, imap_conn)
								msgs_to_process = []

								for uid_str, raw_msg in thread_msgs_raw:
									try:
										msg_obj = MailMessage.from_email_message(raw_msg)
										msgs_to_process.append(msg_obj)
									except Exception as ex:
										logger.warning(f'Error converting raw email to MailMessage for UID {uid_str}: {ex}')

							for thread_msg in msgs_to_process:
								AttachmentFound = False
								logger.debug('UID = ' + thread_msg.uid + ', Subject = ' + thread_msg.subject + ', Date = ' + str(thread_msg.date) + ', Size =  {:.2f} MB'.format(thread_msg.size_rfc822 / 1e6))

								Str = "<<This message contained followed attachments that have been stripped out:>>\r\n"
								AttachmentNr = 0
								for att in thread_msg.attachments:

									AttachmentNr += 1
									if att.filename != '':
										AttachmentFound = True
										Str += "<<Attachment " + str(AttachmentNr) + "; Filename " + att.filename + "; Size: " + str(att.size / 1e3) + " kB; Date: " + thread_msg.date.strftime("%d-%m-%Y %H:%M:%S") + ">>\r\n"
										logger.debug('MessageID %s, AttachmentNr %d, Filename = %s' % (thread_msg.uid, AttachmentNr, att.filename))

										FilePathAttachment = os.path.join(SaveLocation, foldername, att.filename)

										if CreatePath(os.path.join(SaveLocation, foldername)):
											logger.debug('Storing attachments to %s' % FilePathAttachment)
										else: 
											logger.warning('Error creating path to %s, storing attachments to current folder' % FilePathAttachment)
											FilePathAttachment = os.path.join('.', att.filename)

										TempFile = os.path.join('.', 'temp.txt')
										SaveAttachment(TempFile, att, thread_msg.date, False)

										Str, AttachmentFound = Check(FilePathAttachment, TempFile, thread_msg, mailbox, att, Str, foldername, RemoveLog)

										try: 
											logger.debug('Deleting %s' % TempFile)
											os.remove(TempFile)
										except FileNotFoundError:
											logger.exception ('Trying to delete %s, but file was not found')
										except Exception as ex:
											logger.exception('Unhandled exception occurred while deleting temporary file, Caught exception {}'.format(ex))
										else:
											logger.debug('%s successfully deleted' % TempFile)

								if AttachmentFound:
									StripMessage(thread_msg, mailbox, foldername, Str)
								else:
									logger.debug('No attachment found in message with UID %s, or failed to save attachment. Leaving message as it was' % thread_msg.uid)

					imap_conn.logout()




		# #############################################
		# # Do something                              #
		# #############################################

		# with imap_tools.MailBox(mailserver).login(user, password) as mailbox:
			# logger.debug('Getting folderlist')
			# folder_list = mailbox.folder.list()

			# for f in mailbox.folder.list():
				# foldername = str(f).split('FolderInfo(name=')[1].split(',')[0]
				# foldername = foldername.replace("'", "")
				# logger.debug('Foldername = %s' % foldername)
				# if foldername.find('[Gmail]') == -1 and foldername != 'INBOX':
					# mailbox.folder.set(foldername)
					# logger.debug ('Fetch messages from folder %s' % foldername)
					
					# TryToFetch = True
					# FetchNr = 0

					# while TryToFetch:
						# TryToFetch = False
						# FetchNr += 1
						# logger.debug('FetchNr = %d' % FetchNr)
						
						# # Due to possible errors at server side, the number of messages within the fetch is limited to 1. 
						# # All messages are read through the while construction though
						# msgs = mailbox.fetch(imap_tools.A(seen = False), limit=1) 
						# for msg in msgs:
							# TryToFetch      = True
							# AttachmentFound = False

							# logger.debug('UID = ' + msg.uid + ', Subject = ' + msg.subject + ', Date = ' + str(msg.date) + ', Size =  {:.2f} MB'.format(msg.size_rfc822 / 1e6))

							# Str = "<<This message contained followed attachments that have been stripped out:>>\r\n"
							# AttachmentNr = 0
							# for att in msg.attachments:
			
								# AttachmentNr += 1
								# if att.filename != '':
									# AttachmentFound = True
									# Str += "<<Attachment " + str(AttachmentNr) + "; Filename " + att.filename + "; Size: " + str(att.size / 1e3) + " kB; Date: " + msg.date.strftime("%d-%m-%Y %H:%M:%S") + ">>\r\n"
									# logger.debug('MessageID %s, AttachmentNr %d, Filename = %s' % (msg.uid, AttachmentNr, att.filename))
									# Attempts = 0
									
									# FilePathAttachment = os.path.join(SaveLocation, foldername, att.filename)
									
									# if CreatePath(os.path.join(SaveLocation, foldername)):
										# logger.debug('Storing attachments to %s' % FilePathAttachment)
									# else: 
										# logger.warning('Error creating path to %s, storing attachments to current folder' % FilePathAttachment)
										# FilePathAttachment = os.path.join('.', att.filename)
									
									# # To be able to compare later, save it with a temporary name first
									# TempFile = os.path.join('.', 'temp.txt')
									# SaveAttachment(TempFile, att, msg.date, False)
									
									# Str, AttachmentFound = Check(FilePathAttachment, TempFile, msg, mailbox, att, Str, foldername, RemoveLog)
									
									# try: 
										# logger.debug('Deleting %s' % TempFile)
										# os.remove(TempFile)
										
									# except FileNotFoundError:
										# logger.exception ('Trying to delete %s, but file was not found')
										
									# except Exception as ex:
										# logger.exception('Unhandled exception occurred while deleting temporary file, Caught exception {}'.format(ex))
										
									# else:
										# logger.debug('%s successfully deleted' % TempFile)

							
							# if AttachmentFound:
								# StripMessage(msg, mailbox, foldername, Str)
							# else:
								# logger.debug('No attachment found in message with UID %s, or failed to save attachment. Leaving message as it was' % msg.uid)



		#############################################
		# Finish loop or program                    #
		#############################################
		
		if LoopInfinitely:

			# Determine how long the loop lasted and how long to wait
			EndLoopEpoch, EndLoopStr, EndLoopDT, EndLoopUTC = GetTimeStamp()
			WaitTime = TimeToWait - (EndLoopEpoch - StartLoopEpoch)

			if TimeToWait == 0:
				logger.debug('Loop lasted %d seconds' % (EndLoopEpoch - StartLoopEpoch))
				logger.debug('Starting again immediately')
			
			else:
				if CycleType == 'Absolute':
					logger.debug('TimeToWait = %d, but compensated for loop time it is %d' % (TimeToWait,WaitTime))
					logger.debug('WaitTime       = %d' % WaitTime)
					
					if WaitTime > 0:
						logger.info ("waiting until " + str(datetime.fromtimestamp(StartLoopEpoch + TimeToWait).strftime('%d-%m-%Y %H:%M:%S')) + '\n')

					else:
						logger.warning ('Loop lasted longer than WaitTime. Wait a second and restart loop')
						emailSubject = conf["AppName"] + ': Loop lasted too long'
						emailMessage = 'Loop lasted longer than or equal to %d seconds. It lasted %d seconds' % (TimeToWait, TimeToWait - WaitTime)
						MySendmail.SendMail(emailSubject, emailMessage)
						WaitTime = 1
				else:
					WaitTime = TimeToWait
					logger.info ("waiting until " + str(datetime.fromtimestamp(EndLoopEpoch + TimeToWait).strftime('%d-%m-%Y %H:%M:%S')) + '\n')
				
				time.sleep(WaitTime)
			
			logger.debug('Start again')

			# Read the configfile again to be able to change parameters (NOT the file-locations!)
			try:
				logger.debug('Read configfile again')
				ConfigFile = open(AbsConfigFile,"r")
				conf = json.load(ConfigFile)
				ConfigFile.close()
				logger.info ('Config file read again')

			except:
				logger.exception ('\n\nError loading configuration %s \n\n\n' % AbsConfigFile )

		else:
			logger.info ('Finished successfully')

# ************ End Program *********************************
			
#############################################
# Handling keyboard interrupt	            #
#############################################

except KeyboardInterrupt:
	logger.info (conf["AppName"] + ' ended manually')
	try:
		sys.exit(130)
	except SystemExit:
		os._exit(130)

#############################################
# Last resort exception handling            #
#############################################

except Exception as ex:		
	try:
		logger.exception("Caught exception {} at outermost level".format(ex))
	except:
		pass

	try:
		print ("trying to send an email")
		emailMessage = "Caught exception {}".format(ex)
		if conf["AutoReboot"]:
			emailSubject = conf["AppName"] + ': Unhandled exception occurred, rebooting in 1 minute'
		else:
			emailSubject = conf["AppName"] + ': Unhandled exception occurred'

		MySendmail.SendMail(emailSubject, emailMessage)

	except Exception as ex:
		# sending an email went wrong. Could be because of conf being unknown
		try:
			print ("Trying to send an email again, without AppName")
			emailSubject = 'Unhandled exception occurred'
			emailMessage = "Caught exception {}".format(ex)
			MySendmail.SendMail(emailSubject, emailMessage)
			
		except:
			# sending message failed. Still try to finish program properly
			pass

	try:
		# try sending the last logfiles
		print ("Trying to send the logfiles")
		MyLog.StopLogging(logger)
		print ("Logger stopped, zipping logfiles")
		Success, Result, ZipFileName = ZipLogFiles(conf["LogFileName"], LogFilePath)
		print (Result)
		
		if Success == True:
			TSEpoch, TSStr, TSDT, TSUTC = GetTimeStamp()	
			emailSubject = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception'
			emailMessage = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception, sending zipfile ' + ZipFileName 

			try:
				MySendmail.SendMail(emailSubject, emailMessage, ZipFileName)
			except Exception as ex:
				print ('Exception raised while sending the zipfile with logfiles, exception {}'.format(ex))
			else:
				print ('Logfiles successfully sent')
			
			Success, Result = DeleteFile(ZipFileName)
			print (Result)

	except Exception as ex:
		print ('Exception raised while sending zipfile, exception: {}'.format(ex))
		pass
		
	time.sleep(30)
	if conf["AutoReboot"]:
		os.system("sudo reboot")
	else:
		raise
