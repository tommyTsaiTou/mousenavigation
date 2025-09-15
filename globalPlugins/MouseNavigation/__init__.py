# coding: utf-8

# globalPlugins MouseNavigation
# version 3.9.1
# add save browser cursor position
# author: chenfu
#A part of NonVisual Desktop Access (NVDA)
#Copyright (C) 2014-2016 NVDA Contributors <http://www.nvda-project.org/>
# release date: 2016-07-25
# test by nvda test group in China

import wx, api, gui, queueHandler, characterProcessing, speech, os, winUser, ui, mouseHandler, ConfigParser, scriptHandler, config, tones, win32api, codecs, glob, winsound, threading, textInfos, cPickle, NVDAObjects
from NVDAObjects import NVDAObject, NVDAObjectTextInfo
from threading import Timer
import globalPluginHandler
import addonHandler
addonHandler.initTranslation()
filesPath = os.path.join(os.path.dirname(__file__), 'landmarks')
isFind = 0
isMoniter = 0
tooltipText = None
isField = 0
oldobj = None
oldMouseObjectName = None
firstShow = 0
isTimer = 0
isTimer_looking = 0
isTimer_stare = 0isAddList = 0
isOpened = 0
j = 0
CurPath = os.path.join(os.path.dirname(__file__), r"config.ini")
conf = ConfigParser.ConfigParser()
conf.read(CurPath)
step = int(conf.get('mouse', 'step'))
isPercent = int(conf.get('mouse', 'isPercent'))
MoveAudio = int(conf.get('mouse', 'MoveAudio'))
MoveInfo = int(conf.get('mouse', 'MoveInfo'))
isSayLandmarkName = int(conf.get('mouse', 'isSayLandmarkName'))
isMouseFollowObject = int(conf.get('mouse', 'isMouseFollow'))
isMouseRestriction = int(conf.get('mouse', 'isMouseRestriction'))
isFocus = int(conf.get('mouse', 'isFocus'))
isBrowser = int(conf.get('mouse', 'isBrowser'))MouseMoveSettings = None
desktopObject = api.getDesktopObject()
screenLeft, screenTop, screenWidth, screenHeight = desktopObject.location

import time

class schemesList(wx.Dialog):

	def __init__(self,parent):
		global isOpened
		super(schemesList,self).__init__(parent,title=_(u"solution manage", "mbcs"), size =(420,300))
		appName = api.getForegroundObject().appModule.appName
		self.pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		global schemesPathFolder, isAddList, firstShow
		schemesPathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		self.path = os.path.join(self.pathFolder, 'scheme.ini')
		if os.path.exists(self.path) == False:
			isOpened = 0
			basic_savePoint(0, api.getMouseObject().name)
		fileList = os.listdir(self.pathFolder)
		if len(fileList) == 1:
			isOpened = 0
			basic_savePoint(0, api.getMouseObject().name)
		with codecs.open(self.path,'r','utf-8') as f:
			self.data = f.read().strip()
		li = []
		for i in fileList:
			(shortName, extension) = os.path.splitext(i)
			if extension == '.lm':
				li.append(shortName)
		self.listIndex = len(li) - 1
		schemeListSizer = wx.BoxSizer(wx.HORIZONTAL)
		schemeListLabel = wx.StaticText(self,-1,label=_(u"方案：", "mbcs"))
		schemeListID = wx.NewId()
		schemeNames= li
		self.schemeList = wx.Choice(self,schemeListID,choices=schemeNames)
		try:
			selection = schemeNames.index(self.data)
		except ValueError:
			selection = 0
		self.schemeList.SetSelection(selection)
		schemeListSizer.Add(schemeListLabel)
		schemeListSizer.Add(self.schemeList)

		buttonsSizer = wx.BoxSizer(wx.VERTICAL)
		b_create = wx.Button(self, -1,_(u'新建方案&n', "mbcs"))
		buttonsSizer.Add(b_create,0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		buttonsSizer = wx.BoxSizer(wx.VERTICAL)
		b_rename = wx.Button(self, -1,_(u'重命名&r', "mbcs"))
		buttonsSizer.Add(b_rename,0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		b_delete = wx.Button(self, -1,_(u'删除&d', "mbcs"))
		buttonsSizer.Add(b_delete, 0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		b_clear = wx.Button(self, -1,_(u'清除&l', "mbcs"))
		buttonsSizer.Add(b_clear, 0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		buttonsSizer.Add(self.CreateButtonSizer(wx.OK), wx.ALL| wx.CENTER|wx.EXPAND,10)
		buttonsSizer.Add(self.CreateButtonSizer(wx.CANCEL), wx.ALL| wx.CENTER|wx.EXPAND,10)
		b_create.Bind(wx.EVT_BUTTON, self.onCreate)
		b_rename.Bind(wx.EVT_BUTTON, self.onRename)
		b_delete.Bind(wx.EVT_BUTTON, self.onDelete)
		b_clear.Bind(wx.EVT_BUTTON, self.onClear)
		self.Bind(wx.EVT_BUTTON, self.onOk, id=wx.ID_OK)
		self.Bind(wx.EVT_BUTTON, self.onCancel, id=wx.ID_CANCEL)
		self.schemeList.SetFocus()
		self.CenterOnScreen()
#		self.SetSizer(h)
		self.Show()

	def onRename(self, event):
		oldName = self.schemeList.GetStringSelection()
		name = wx.GetTextFromUser(_(u'Please input a new solution name', "mbcs"),_(u'rename', "mbcs"), self.schemeList.GetStringSelection())
		# When escape is pressed, an empty string is returned.
		if name == "" or name == oldName:
			return
		os.rename(os.path.join(self.pathFolder, self.schemeList.GetStringSelection()+'.lm'), os.path.join(self.pathFolder, name+'.lm'))
		if oldName == self.data:
			with codecs.open(self.path,'w','utf-8') as conf:
				conf.write(name)
		i = self.schemeList.GetSelection()
		self.schemeList.Delete(i)
		self.schemeList.Insert(name,i)
		self.schemeList.SetSelection(i)


	def onDelete(self,event):
		oldName = self.schemeList.GetStringSelection()
		os.remove(os.path.join(self.pathFolder, self.schemeList.GetStringSelection()+'.lm'))
		i = self.schemeList.GetSelection()
		self.schemeList.Delete(i)
		ui.message(oldName + _(u"Solution deleted", "mbcs"))
		wav = os.path.join(os.path.dirname(__file__), 'delete.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
		if self.schemeList.IsEmpty():
			os.remove(self.path)
			os.rmdir(self.pathFolder)
			wav = os.path.join(os.path.dirname(__file__), 'delete.wav')
			winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			t1 = Timer(0.2,speech.cancelSpeech)
			t2 = Timer(0.4,ui.message,[_(u"方案全部删除", "mbcs")])
			t1.start()
			t2.start()
			self.Close()
		else:
			if i > 0:
				self.schemeList.SetSelection(i-1)
			else:
				self.schemeList.SetSelection(0)
			if oldName == self.data:
				name = self.schemeList.GetStringSelection()
				with codecs.open(self.path,'w','utf-8') as conf:
					conf.write(name)

	def onClear(self, event):
		fl = glob.glob(os.path.join(self.pathFolder, '*.*'))
		for item in fl:
			os.remove(item)
		os.rmdir(self.pathFolder)
		wav = os.path.join(os.path.dirname(__file__), 'clear.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
		t1 = Timer(0.2,speech.cancelSpeech)
		t2 = Timer(0.4,ui.message,[_(u"Land mark list has been cleared", "mbcs")])
		t1.start()
		t2.start()
		self.Close()

	def onCreate(self, event):
		global isAddList
		isAddList = 0
		d = wx.TextEntryDialog(gui.mainFrame, _(u"Solution name", "mbcs"), _(u"add new solution", "mbcs"))
		def callback(result):
			if result == wx.ID_OK:
				wx.CallLater(100, self.savingScheme, d.GetValue())
		gui.runScriptModalDialog(d, callback)
#		t1 = Timer(0.2,speech.cancelSpeech)
#		t1.start()
#		self.Close()
	def savingScheme(self, name):
			name = name.rstrip()
			speech.cancelSpeech()
			if name == u'':
				wx.CallAfter(gui.messageBox, _(u"Solution name can not be empty!", "mbcs"), _("Error"), wx.OK|wx.ICON_ERROR)
				return
			if name.find(u":") > 0:
				name = "".join(name.split(u":"))
			if name.find(u">") > 0:
				name = "".join(name.split(u">"))
			if name.find(u"<") > 0:
				name = "".join(name.split(u"<"))
			if name.find(u"?") > 0:
				name = "".join(name.split(u"?"))
			if name.find(u"\\") > 0:
				name = "".join(name.split(u"\\"))
			if name.find(u"|") > 0:
				name = "".join(name.split(u"|"))
			if name.find(u"\"") > 0:
				name = "".join(name.split(u"\""))
			if name.find(u"*") > 0:
				name = "".join(name.split(u"*"))
			if name.find(u"/") > 0:
				name = "".join(name.split(u"/"))
			if isAddList == 0:
				self.schemeList.Append(name)
				self.listIndex = self.listIndex +1
				self.schemeList.SetSelection(self.listIndex)
			currentSchemeName = name
			name = os.path.join(self.pathFolder, name+'.lm')
			iniFile = os.path.join(self.pathFolder, 'scheme.ini')
			if not os.path.exists(self.pathFolder):
				os.mkdir(self.pathFolder)
			x, y = win32api.GetCursorPos()
			if isPercent == 1:
				x = xPixelToPercent(x)
				y = yPixelToPercent(y)
			landMarkName = '['+ api.getMouseObject().name +']'
			p = landMarkName + '\n'+str(x)+','+str(y)+','+str(isPercent) + ',' + str(isMouseRestriction)
			with codecs.open(name, 'w','utf-8') as f:
				f.write(p)
			with codecs.open(iniFile,'w','utf-8') as conf:
				conf.write(currentSchemeName)
				ui.message(_(u'solution saved', "mbcs"))

	def onOk(self, event):
		name = self.schemeList.GetStringSelection()
		with codecs.open(self.path,'w','utf-8') as conf:
			conf.write(name)
		wav = os.path.join(os.path.dirname(__file__), 'schemeChange.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
		t1 = Timer(0.2,speech.cancelSpeech)
		t2 = Timer(0.4,ui.message,[_(u"Switch to:", "mbcs") + name])
		t1.start()
		t2.start()
		self.Close()

	def onCancel(self,evt):
		self.Destroy()

	def __del__(self):
		global isOpened
		isOpened = 0

class positionsList(wx.Dialog):
	def __init__(self,parent):
		global isOpened, firstShow
		self.xx, self.yy, self.ww, self.hh = api.getForegroundObject().parent.location
		super(positionsList,self).__init__(parent,title=_(u"Landmark list", "mbcs"), size =(420,300))
		appName = api.getForegroundObject().appModule.appName
		self.pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		self.iniPath = os.path.join(self.pathFolder, 'scheme.ini')
		if os.path.exists(self.iniPath) == False:
			isOpened = 0
			basic_savePoint(0, api.getMouseObject().name)
		fileList = os.listdir(self.pathFolder)
		if len(fileList) == 1:
			isOpened = 0
			basic_savePoint(0, api.getMouseObject().name)
		with codecs.open(self.iniPath,'r','utf-8') as f:
			self.iniData = f.read().strip()
		self.path = os.path.join(self.pathFolder, self.iniData+'.lm')
		try:
			with codecs.open(self.path,'r','utf-8') as f:
				self.data = f.read().strip()
		except:
			isOpened = 0
			ui.message(_(u"Can not find any saved solution about this application", "mbcs"))
			return

		self.data = self.data.split(u'\n')
		listBoxSizer = wx.BoxSizer(wx.VERTICAL)
		st = wx.StaticText(self,-1,_(u'solution', "mbcs"))
		listBoxSizer.Add(st,0.5, wx.ALL, 10)
		self.listBox = wx.ListBox(self,-1)
		listBoxSizer.Add(self.listBox,0,wx.ALL| wx.EXPAND,10)
		for i in self.data:
			if i [0] == u'[':
				self.listBox.Append(i[1:-1], self.data [self.data.index(i)+1])
		buttonsSizer = wx.BoxSizer(wx.VERTICAL)
		b_rename = wx.Button(self, -1,_(u'rename&r', "mbcs"))
		buttonsSizer.Add(b_rename,0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		b_delete = wx.Button(self, -1,_(u'删除&d', "mbcs"))
		buttonsSizer.Add(b_delete, 0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		b_clear = wx.Button(self, -1,_(u'清除&l', "mbcs"))
		buttonsSizer.Add(b_clear, 0, wx.ALL| wx.CENTER| wx.EXPAND,10)
		self.sayLandmarkNameCheckBox = wx.CheckBox(self,wx.NewId(),label=_(u"When move to land makr, read landmark name&S", "mbcs"))
		self.focusCheckBox = wx.CheckBox(self,wx.NewId(),label=_(u"Follow landmark with focus&f", "mbcs"))
		self.browserCheckBox = wx.CheckBox(self,wx.NewId(),label=_(u"navigation cursor follows solution&b", "mbcs"))
		global isSayLandmarkName, isFocus, isBrowser
		self.sayLandmarkNameCheckBox.SetValue(isSayLandmarkName)
		self.focusCheckBox.SetValue(isFocus)
		self.browserCheckBox.SetValue(isBrowser)
		buttonsSizer.Add(self.CreateButtonSizer(wx.OK), wx.ALL| wx.CENTER|wx.EXPAND,10)
		buttonsSizer.Add(self.CreateButtonSizer(wx.CANCEL), wx.ALL| wx.CENTER|wx.EXPAND,10)
		b_rename.Bind(wx.EVT_BUTTON, self.onRename)
		b_delete.Bind(wx.EVT_BUTTON, self.onDelete)
		b_clear.Bind(wx.EVT_BUTTON, self.onClear)
		self.Bind(wx.EVT_BUTTON, self.onOk, id=wx.ID_OK)
		self.Bind(wx.EVT_BUTTON, self.onCancel, id=wx.ID_CANCEL)
		h = wx.BoxSizer(wx.HORIZONTAL)
		h.Add(listBoxSizer,1,wx.ALL|wx.EXPAND,20)
		h.Add(buttonsSizer)
		self.listBox.SetFocus()
		self.listBox.SetSelection(0)
		self.CenterOnScreen()
		self.SetSizer(h)
		self.Show()

	def onRename(self, event):
		try:
			index = self.data.index(u'['+self.listBox.GetStringSelection()+u']')
		except:
			ui.message(_(u"No item selected", "mbcs"))
			return
		oldName = self.listBox.StringSelection
		name = wx.GetTextFromUser(_(u'Please input solution name', "mbcs"),_(u'重命名', "mbcs"),self.listBox.StringSelection)
		# When escape is pressed, an empty string is returned.
		if name == "" or name == oldName:
			return
		self.listBox.SetFocus()
		x_y = self.listBox.GetClientData(self.listBox.GetSelection())
		del self.data [index]
		self.data.insert(index, u'['+name+u']')
		data = u'\n'.join(self.data)
		with codecs.open(self.path,'w','utf-8') as f:
			f.write(data)
		i = self.listBox.GetSelection()
		self.listBox.Delete(i)
		self.listBox.Insert(name,i)
		self.listBox.SetClientData(i,x_y)
		self.listBox.SetSelection(i)

	def onDelete(self,event):
		try:
			index = self.data.index(u'['+self.listBox.GetStringSelection()+u']')
		except:
			ui.message(_(u"No selected item", "mbcs"))
			return
		del self.data [index]
		del self.data [index]
		ui.message(_(u"Landmark has been deleted", "mbcs"))
		data = u'\n'.join(self.data)
		with codecs.open(self.path,'w','utf-8') as f:
			f.write(data)
		self.listBox.Delete(self.listBox.GetSelection())
		wav = os.path.join(os.path.dirname(__file__), 'delete.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
		if self.listBox.IsEmpty():
			os.remove(self.path)
			fl = os.listdir(self.pathFolder)
			if len(fl) == 1:				os.remove(self.iniPath)
				os.rmdir(self.pathFolder)
				wav = os.path.join(os.path.dirname(__file__), 'clear.wav')
				winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			else:
				fl.remove("scheme.ini")
				(shortName, extension) = os.path.splitext(fl[0])
				with codecs.open(self.iniPath,'w','utf-8') as f:
					f.write(shortName)
			t1 = Timer(0.2,speech.cancelSpeech)
			t2 = Timer(0.4,ui.message,[_(u"landmark list cleared", "mbcs")])
			t1.start()
			t2.start()
			self.Close()

	def onClear(self, event):
		os.remove(self.path)
		fl = os.listdir(self.pathFolder)
		if len(fl) == 1:
			os.remove(self.iniPath)
			os.rmdir(self.pathFolder)
		else:
			fl.remove("scheme.ini")
			(shortName, extension) = os.path.splitext(fl[0])
			with codecs.open(self.iniPath,'w','utf-8') as f:
				f.write(shortName)
		wav = os.path.join(os.path.dirname(__file__), 'clear.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
		t1 = Timer(0.2,speech.cancelSpeech)
		t2 = Timer(0.4,ui.message,[_(u"Landmark has been deleted", "mbcs")])
		t1.start()
		t2.start()
		self.Close()

	def onOk(self, event):
		global isSayLandmarkName, isFocus, isBrowser
		isSayLandmarkName = self.sayLandmarkNameCheckBox.IsChecked()
		isFocus = self.focusCheckBox.IsChecked()
		isBrowser = self.browserCheckBox.IsChecked()
		if self.sayLandmarkNameCheckBox.IsChecked():
			conf.set("mouse", "isSayLandmarkName", "1")
		else:
			conf.set("mouse", "isSayLandmarkName", "0")
		if self.focusCheckBox.IsChecked():			conf.set("mouse", "isFocus", "1")
		else:			conf.set("mouse", "isFocus", "0")
		if self.browserCheckBox.IsChecked():			conf.set("mouse", "isBrowser", "1")		else:			conf.set("mouse", "isBrowser", "0")
		conf.write(open(CurPath, "w"))
		try:
			x, y, p, r = self.listBox.GetClientData(self.listBox.GetSelection()).split(u',')
		except:
			return
		x =int(x)
		y = int(y)
		global isPercent, isMouseRestriction
		if int(r) == 1:
			isMouseRestriction = 1
		else:
			isMouseRestriction = 0
		if int(p) == 1:
			isPercent = 1
			x = xPercentToPixel(x)
			y = yPercentToPixel(y)
		else:
			isPercent = 0
		if isMouseRestriction and isPercent == 0:
#			xx,yy, ww, hh = api.getForegroundObject().parent.location
			x = x + self.xx
			y = y + self.yy
		win32api.SetCursorPos((x,y))
		if isFocus:
			tf = Timer(0.5, executeIsFocus)
			tf.start()
		if isBrowser:
			tb = Timer(0.5, executeIsBrowser)			tb.start()
		t = Timer(0.5, mouseHandler.executeMouseMoveEvent,[x, y])
		t.start()
		self.Close()

	def onCancel(self,evt):
		self.Destroy()

	def __del__(self):
		global isOpened
		isOpened = 0

class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	global isMouseRestriction
	def __init__(self):
		super(globalPluginHandler.GlobalPlugin, self).__init__()
		self.getAppRestriction = None

	def terminate(self):
		global isTimer, isTimer_stare, isTimer_looking
		isTimer = 0
		isTimer_stare = 0
		isTimer_looking = 0
	def script_changeMode(self, nextHandler):
		if isPercent == 1:
			global isPercent
			isPercent = 0
			conf.set("mouse", "isPercent", "0")
			conf.write(open(CurPath, "w"))
			queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"pixel", "mbcs"))
		else:
			global isPercent
			isPercent = 1
			conf.set("mouse", "isPercent", "1")
			conf.write(open(CurPath, "w"))
			queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"perscend", "mbcs"))

	def script_MouseUp(self, nextHandler):
		p = winUser.getCursorPos()
		if isPercent ==1:
			y = yPixelToPercent(p[1]) - step
			y = yPercentToPixel(y)
		else:
			y = p[1] - step
		oldX = p[0]
		oldY = p[1]
		winUser.setCursorPos(p[0], y)
		if isMouseRestriction == 1 and api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
			wav = os.path.join(os.path.dirname(__file__), 'edge.wav')
			winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			win32api.SetCursorPos((oldX,oldY))
			if api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
				x,y, w, h = api.getForegroundObject().parent.location
				win32api.SetCursorPos((x,y))

		p = winUser.getCursorPos()
		mouseHandler.executeMouseMoveEvent(p[0], p[1])
		ui.message(api.getMouseObject().name)
		if isPercent == 1:
			p[1] =yPixelToPercent(p[1])
		ui.message(str(p[1]))

	def script_MouseDown(self, nextHandler):
		p = winUser.getCursorPos()
		if isPercent ==1:
			y = yPixelToPercent(p[1]) + step
			y = yPercentToPixel(y)
		else:
			y = p[1] + step
		oldX = p[0]
		oldY = p[1]
		winUser.setCursorPos(p[0], y)
		if isMouseRestriction == 1 and api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
			wav = os.path.join(os.path.dirname(__file__), 'edge.wav')
			winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			win32api.SetCursorPos((oldX,oldY))
			if api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
				x,y, w, h = api.getForegroundObject().parent.location
				win32api.SetCursorPos((x,y))
		p = winUser.getCursorPos()
		mouseHandler.executeMouseMoveEvent(p[0], p[1])
		ui.message(api.getMouseObject().name)
		if isPercent == 1:
			p[1] =yPixelToPercent(p[1])
		ui.message(str(p[1]))

	def script_MouseLeft(self, nextHandler):
		p = winUser.getCursorPos()
		if isPercent ==1:
			x = xPixelToPercent(p[0]) - step
			x = xPercentToPixel(x)
		else:
			x = p[0] - step
		oldX = p[0]
		oldY = p[1]
		winUser.setCursorPos(x, p[1])
		if isMouseRestriction == 1 and api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
			wav = os.path.join(os.path.dirname(__file__), 'edge.wav')
			winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			win32api.SetCursorPos((oldX,oldY))
			if api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
				x,y, w, h = api.getForegroundObject().parent.location
				win32api.SetCursorPos((x,y))
		p = winUser.getCursorPos()
		mouseHandler.executeMouseMoveEvent(p[0], p[1])
		ui.message(api.getMouseObject().name)
		if isPercent == 1:
			p[0] =xPixelToPercent(p[0])
		ui.message(str(p[0]))

	def script_MouseRight(self, nextHandler):
		p = winUser.getCursorPos()
		if isPercent ==1:
			x = xPixelToPercent(p[0]) + step
			x = xPercentToPixel(x)
		else:
			x = p[0] + step
		oldX = p[0]
		oldY = p[1]
		winUser.setCursorPos(x, p[1])
		if isMouseRestriction == 1 and api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
			wav = os.path.join(os.path.dirname(__file__), 'edge.wav')
			winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			win32api.SetCursorPos((oldX,oldY))
			if api.getForegroundObject().appModule.appName != self.getMouse().appModule.appName:
				x,y, w, h = api.getForegroundObject().parent.location
				win32api.SetCursorPos((x,y))
		p = winUser.getCursorPos()
		mouseHandler.executeMouseMoveEvent(p[0], p[1])		ui.message(api.getMouseObject().name)
		if isPercent == 1:
			p[0] =xPixelToPercent(p[0])
		ui.message(str(p[0]))

	def script_MouseMoveSettings(self, nextHandler):
		scriptCount=scriptHandler.getLastScriptRepeatCount()
		if scriptCount ==0:
			p = winUser.getCursorPos()
			mouseHandler.executeMouseMoveEvent(p[0], p[1])
			ui.message(api.getMouseObject().name)
			if isPercent ==1:
				p[0] = xPixelToPercent(p[0])
				p[1] = yPixelToPercent(p[1])
			sp = str(p[1]) + u"colum" + str(p[0]) + u"row"
			queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,unicode(sp, "mbcs"))
		else:
			activate()

	def script_landMark1(self, nextHandler):
		global isPercent
		isPercent = int(conf.get("lm1", 'p'))
		x = int(conf.get("lm1", 'x'))
		y = int(conf.get("lm1", 'y'))
		if isPercent ==1:
			x = xPercentToPixel(x)
			y = yPercentToPixel(y)
		winUser.setCursorPos(x, y)
		mouseHandler.executeMouseMoveEvent(x, y)

	def script_landMark2(self, nextHandler):
		global isPercent
		isPercent = int(conf.get("lm2", 'p'))
		x = int(conf.get("lm2", 'x'))
		y = int(conf.get("lm2", 'y'))
		if isPercent ==1:
			x = xPercentToPixel(x)
			y = yPercentToPixel(y)
		winUser.setCursorPos(x, y)
		mouseHandler.executeMouseMoveEvent(x, y)

	def script_landMark3(self, nextHandler):
		global isPercent
		isPercent = int(conf.get("lm3", 'p'))
		x = int(conf.get("lm3", 'x'))
		y = int(conf.get("lm3", 'y'))
		if isPercent ==1:
			x = xPercentToPixel(x)
			y = yPercentToPixel(y)
		winUser.setCursorPos(x, y)
		mouseHandler.executeMouseMoveEvent(x, y)

	def script_savedPositionsList(self, gesture):
		global isOpened
		if isOpened == 0:
			isOpened = 1
			s = positionsList(gui.mainFrame)
			s.Raise()
			s.Maximize()
			s.Show()
		else:
			ui.message(_(u"There is a nvda dialog has been opened, please close it first.", "mbcs"))

	def script_schemesListManager(self, gesture):
		global isOpened, firstShow
		if isOpened == 0:
			isOpened = 1
			s = schemesList(gui.mainFrame)
			s.Raise()
			s.Maximize()
			s.Show()
		else:
			ui.message(_(u"There is a nvda dialog has been opened, please close it first.", "mbcs"))

	def script_savePosition(self, gesture):
		d = wx.TextEntryDialog(gui.mainFrame, _(u"Please enter solution name.", "mbcs"), _(u"保存路标", "mbcs"))
		def callback(result):
			if result == wx.ID_OK:
				wx.CallLater(100,self.saving, d.GetValue())
		gui.runScriptModalDialog(d, callback)

	def saving(self,name):
		name = name.rstrip()
		speech.cancelSpeech()
		if name == u'':
			wx.CallAfter(gui.messageBox, _(u"landmark name can not be blank.", "mbcs"), _("Error"), wx.OK|wx.ICON_ERROR)
			return
		basic_savePoint(1, name)

	def getMouse(self):
		x , y= win32api.GetCursorPos()
		o = api.getDesktopObject().objectFromPoint(x,y)
		return o

	def script_findMouseObject(self, gesture):
		d = wx.TextEntryDialog(gui.mainFrame, _(u"请输入过虑字符", "mbcs"), _(u"过虑监视字符", "mbcs"))
		def callback(result):
			if result == wx.ID_OK:
				wx.CallLater(100, self.findPosition, d.GetValue())
		gui.runScriptModalDialog(d, callback)

	def findPosition(self, name):
		global sliceText, isFind, isField
		if name == u'':
			wx.CallAfter(gui.messageBox, _(u"text can not be blank.", "mbcs"), _("Error"), wx.OK|wx.ICON_ERROR)
			return
		sliceText = name
		isField = 1

	def script_nextLandmark(self, gesture):
		global isOpened, j, isSayLandmarkName, MoveInfo, MoveAudio, isMouseRestriction
		appName = api.getForegroundObject().appModule.appName
		self.pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		self.iniPath = os.path.join(self.pathFolder, 'scheme.ini')
		try:
			with codecs.open(self.iniPath,'r','utf-8') as f:
				self.iniData = f.read().strip()
		except:
			ui.message(_(u"no landmark.", "mbcs"))
			return
 		self.path = os.path.join(self.pathFolder, self.iniData+'.lm')
		try:
			with codecs.open(self.path,'r','utf-8') as f:
				data = f.read().strip()
		except:
			ui.message(_(u"Can  not find landmark with this application.", "mbcs"))
			return
		data = data.split(u'\n')
		j = j+1
		k = 0
		for i in data:
			if i [0] == u'[':
				k = k+1
				if j == k:
					ui.message(i[1:-1])
					x, y, p, r = data[data.index(i)+1].split(u',')
					x =int(x)
					y = int(y)
					global isPercent, isMouseRestriction
					if int(r) == 1:
						isMouseRestriction = 1
					else:
						isMouseRestriction = 0
					if int(p) ==1:
						isPercent = 1
						x = xPercentToPixel(x)
						y = yPercentToPixel(y)
					else:
						isPercent = 0
					if isSayLandmarkName == True:
						if isMouseRestriction and isPercent == 0:
							xx,yy, ww, hh = api.getForegroundObject().parent.location
							x = x + xx
							y = y + yy
						win32api.SetCursorPos((x,y))
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()
						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						wav = os.path.join(os.path.dirname(__file__), 'itemChange.wav')
						winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
					else:
						if isMouseRestriction and isPercent == 0:							xx,yy, ww, hh = api.getForegroundObject().parent.location
							x = x + xx
							y = y + yy
						winUser.setCursorPos(x, y)
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()
						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						speech.cancelSpeech()						ui.message(api.getMouseObject().name)
#						if MoveAudio == 1:
#							config.conf["mouse"]["audioCoordinatesOnMouseMove"] = True
						mouseHandler.executeMouseMoveEvent(x, y)
					break
		if j > k:
			j = 1
			k = 0
		for i in data:
			if i [0] == u'[':
				k = k+1
				if j == k:
					ui.message(i[1:-1])
					x, y, p, r = data[data.index(i)+1].split(u',')
					x =int(x)
					y = int(y)
					global isPercent, isMouseRestriction
					if int(r) == 1:
						isMouseRestriction = 1
					else:
						isMouseRestriction = 0
					if int(p) == 1:
						isPercent = 1
						x = xPercentToPixel(x)
						y = yPercentToPixel(y)
					else:
						isPercent = 0
					if isSayLandmarkName == True:
						if isMouseRestriction and isPercent == 0:
							xx,yy, ww, hh = api.getForegroundObject().parent.location
							x = x + xx
							y = y + yy
						win32api.SetCursorPos((x,y))
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()

						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						wav = os.path.join(os.path.dirname(__file__), 'itemChange.wav')
						winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
					else:
#						config.conf["mouse"]["audioCoordinatesOnMouseMove"] = False
#						if MoveInfo == 1:
#							mouseHandler.executeMouseMoveEvent(0, 0)
						if isMouseRestriction and isPercent == 0:
							xx,yy, ww, hh = api.getForegroundObject().parent.location							x = x + xx
							y = y + yy
						winUser.setCursorPos(x, y)
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()
						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						speech.cancelSpeech()						ui.message(api.getMouseObject().name)
#						if MoveAudio == 1:
#							config.conf["mouse"]["audioCoordinatesOnMouseMove"] = True
						mouseHandler.executeMouseMoveEvent(x, y)					break

	def script_priorLandmark(self, gesture):		global isOpened, j, isSayLandmarkName, MoveInfo, MoveAudio
		appName = api.getForegroundObject().appModule.appName
		self.pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		self.iniPath = os.path.join(self.pathFolder, 'scheme.ini')
		try:
			with codecs.open(self.iniPath,'r','utf-8') as f:
				self.iniData = f.read().strip()
		except:
			ui.message(_(u"no landmark", "mbcs"))
			return
 		self.path = os.path.join(self.pathFolder, self.iniData+'.lm')
		try:
			with codecs.open(self.path,'r','utf-8') as f:
				data = f.read().strip()
		except:
			ui.message(_(u"Doesn't found any solution with this application.", "mbcs"))
			return
		data = data.split(u'\n')
		if j <= 1:
			j = 1
			for i in data:
				if i [0] == u'[':
					j = j+1
		j = j-1
		k = 0
		for i in data:
			if i [0] == u'[':
				k = k+1
				if j == k:

					ui.message(i[1:-1])
					x, y, p, r= data[data.index(i)+1].split(u',')
					x =int(x)
					y = int(y)
					global isPercent, isMouseRestriction
					if int(r) == 1:
						isMouseRestriction = 1
					else:
						isMouseRestriction = 0
					if int(p) == 1:
						isPercent = 1
						x = xPercentToPixel(x)
						y = yPercentToPixel(y)
					else:
						isPercent = 0
					if isSayLandmarkName == True:
						if isMouseRestriction and isPercent == 0:
							xx,yy, ww, hh = api.getForegroundObject().parent.location							x = x + xx
							y = y + yy

						win32api.SetCursorPos((x,y))
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()
						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						wav = os.path.join(os.path.dirname(__file__), 'itemChange.wav')
						winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
					else:
#						config.conf["mouse"]["audioCoordinatesOnMouseMove"] = False
#						if MoveInfo == 1:
#							mouseHandler.executeMouseMoveEvent(0, 0)
						if isMouseRestriction and isPercent == 0:
							xx,yy, ww, hh = api.getForegroundObject().parent.location							x = x + xx
							y = y + yy

						winUser.setCursorPos(x, y)
						if isFocus:
							obj=api.getMouseObject()
							if not isinstance(obj,NVDAObject):
								wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
								winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
							obj.setFocus()

						if isBrowser:
							obj=api.getMouseObject()
							api.setNavigatorObject(obj)
						speech.cancelSpeech()						ui.message(api.getMouseObject().name)
#						if MoveAudio == 1:
#							config.conf["mouse"]["audioCoordinatesOnMouseMove"] = True
						mouseHandler.executeMouseMoveEvent(x, y)
					break

	def script_priorScheme(self, gesture):		global isOpened
		appName = api.getForegroundObject().appModule.appName
		pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		iniPath = os.path.join(pathFolder, 'scheme.ini')
		try:
			with codecs.open(iniPath,'r','utf-8') as f:
				iniData = f.read().strip()
		except:
			isOpened = 0
			ui.message(_(u"no landmark", "mbcs"))
			return
		fileList = os.listdir(pathFolder)
		if len(fileList) == 1:
			ui.message(_(u"no solution", "mbcs"))
			return
		fileList.remove('scheme.ini')
		i = fileList.index(iniData+'.lm')
		if i > 0:
			i = i-1
		else:
			i =len(fileList) -1
		(shortName, extension) = os.path.splitext(fileList[i])
		with codecs.open(iniPath,'w','utf-8') as f:
			f.write(shortName)
		ui.message(shortName)
		wav = os.path.join(os.path.dirname(__file__), 'schemeChange.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)

	def script_nextScheme(self, gesture):
		global isOpened
		appName = api.getForegroundObject().appModule.appName
		pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		iniPath = os.path.join(pathFolder, 'scheme.ini')
		try:
			with codecs.open(iniPath,'r','utf-8') as f:
				iniData = f.read().strip()
		except:
			isOpened = 0
			ui.message(_(u"no solution", "mbcs"))
			return
		fileList = os.listdir(pathFolder)
		if len(fileList) == 1:
			ui.message(_(u"no solution", "mbcs"))
			return
		fileList.remove('scheme.ini')
		i = fileList.index(iniData+'.lm')		
		if i < len(fileList) -1:
			i = i+1
		else:
			i = 0
		(shortName, extension) = os.path.splitext(fileList[i])
		with codecs.open(iniPath,'w','utf-8') as f:
			f.write(shortName)
		ui.message(shortName)
		wav = os.path.join(os.path.dirname(__file__), 'schemeChange.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)

	def script_savePoint(self, gesture):
		basic_savePoint(1, api.getMouseObject().name)

	def script_startLooking(self, gesture):
		global isTimer_looking, oldobj, isField
		n = 0
		scriptCount=scriptHandler.getLastScriptRepeatCount()
		if scriptCount == 0:
			if isTimer_looking == 0:
				isTimer_looking = 1
				if not oldobj:
					oldobj = api.getMouseObject()
					n = 1
				tl1 = threading.Timer(0.5, looking1)
				tl1.start()
				if n == 1:
					ui.message(_(u"start monitoring", "mbcs"))
				else:
					ui.message(_(u"continue monitoring", "mbcs"))
			else:
				isTimer_looking = 0
				ui.message(_(u"pause monitoring", "mbcs"))
		else:
			isTimer_looking = 0
			oldobj = None
			isField = 0
			ui.message(_(u"stop monitoring", "mbcs"))	def script_toggleMouseRestriction(self,gesture):
		global isMouseRestriction
		self.getAppRestriction = self.getMouse()
		if isMouseRestriction == 0:
			isMouseRestriction = 1 
			conf.set("mouse", "isMouseRestriction", "1")
			conf.write(open(CurPath, "w"))
			ui.message(_(u"open mouse restriction", "mbcs"))
		else:
			isMouseRestriction = 0
			conf.set("mouse", "isMouseRestriction", "0")
			conf.write(open(CurPath, "w"))
			ui.message(_(u"close mouse restriction", "mbcs"))

	def script_copyMouseObjectName(self, gesture):
		global tooltipText
		mouseText = api.getMouseObject().name
		if mouseText:
			if api.copyToClip(mouseText):
				ui.message(mouseText+_(u"copyed", "mbcs"))
		else:			if tooltipText:
				if api.copyToClip(tooltipText):
					ui.message(tooltipText+_(u"copyed", "mbcs"))
			else:
				ui.message(_(u"Doesn get test", "mbcs"))
	def script_moniterObjectName(self, gesture):
		global isMoniter, isField
		if isMoniter == 0:
			isMoniter = 1
			ui.message(_(u"start normal monitoring", "mbcs"))
		else:
			isMoniter = 0
			isField = 0
			ui.message(_(u"stop normal monitoring", "mbcs"))

	def script_toggleMouseFollowObject(self, gesture):
		global isMouseFollowObject
		if isMouseFollowObject:
			isMouseFollowObject = False
			conf.set("mouse", "isMouseFollow", "0")			ui.message(_(u"stop cursor follows mouse", "mbcs"))
		else:
			isMouseFollowObject = True
			conf.set("mouse", "isMouseFollow", "1")			ui.message(_(u"start mouse follows cursor", "mbcs"))
		conf.write(open(CurPath, "w"))
	def script_stare(self, gesture):
		appName = api.getForegroundObject().appModule.appName		obj=api.getForegroundObject()
		title=obj.name
		if not isinstance(title,basestring) or not title or title.isspace():
			title=obj.appModule.appName  if obj.appModule else None
		if not isinstance(title,basestring) or not title or title.isspace():
			title=_("No title")
		if title.find(":") > 0:
			title = "".join(title.split(u":"))
		if title.find(u">") > 0:
			title = "".join(title.split(u">"))
		if title.find(u"<") > 0:
			title = "".join(title.split(u"<"))
		if title.find(u"?") > 0:
			title = "".join(title.split(u"?"))
		if title.find(u"\\") > 0:
			title = "".join(title.split(u"\\"))
		if title.find(u"|") > 0:
			title = "".join(title.split(u"|"))
		if title.find(u"\"") > 0:
			title = "".join(title.split(u"\""))
		if title.find(u"*") > 0:
			title = "".join(title.split(u"*"))
		if title.find(u"/") > 0:
			title = "".join(title.split(u"/"))
		pathFolder = os.path.join(os.path.dirname(__file__), 'bookmarks\\' + appName)
		if not os.path.exists(pathFolder):
			os.mkdir(pathFolder)
		bookmarkFile = os.path.join(pathFolder, title + '.bm')
		iniFile = os.path.join(pathFolder, title + '.ini')
		formatConfig = {
			"detectFormatAfterCursor":False,
			"reportFontName":False,"reportFontSize":False,"reportFontAttributes":False,"reportColor":False,"reportRevisions":False,"reportEmphasis":False,
			"reportStyle":False,"reportAlignment":False,"reportSpellingErrors":False,"reportGrammarErrors":False,
			"reportPage":False,"reportLineNumber":True,"reportParagraphIndentation":False,"reportTables":False,
			"reportLinks":False,"reportHeadings":False,"reportLists":False,
			"reportBlockQuotes":False,"reportComments":False,
			"reportLineSpacing":False,
		}
		textList = []
		info=api.getReviewPosition()
		info.expand(textInfos.UNIT_CHARACTER)
		formatField=textInfos.FormatField()
		for field in info.getTextWithFields(formatConfig):
			if isinstance(field,textInfos.FieldCommand) and isinstance(field.field,textInfos.FormatField):
				formatField.update(field.field)

		repeats=scriptHandler.getLastScriptRepeatCount()
		if repeats==0:
			text = speech.getFormatFieldSpeech(formatField,formatConfig=formatConfig) if formatField else None
			if text:
				textList.append(text)
			if not textList:
#				ui.message(_("No formatting information"))
				pass
				return
				
			t = "".join(textList)
			lineNumber = int(''.join(t.split(_(u"行", "mbcs"))))
			try:
				bmList = cPickle.load(open(bookmarkFile,"rb"))
			except IOError:
				bmList = []
			for n in bmList:
				if lineNumber == n:
					ui.message(_(u"", "mbcs") + str(bmList.index(n)+1) + unicode("bookmark", "mbcs"))					return			bmList.append(lineNumber)
			bmAcount = [len(bmList)-1]
			cPickle.dump(bmList,open(bookmarkFile,"wb"))
			cPickle.dump(bmAcount, open(iniFile,"wb"))
			ui.message(_(u"add", "mbcs") + str(len(bmList)) + unicode("bookmark", "mbcs"))
		else:
			os.remove(bookmarkFile)
			os.remove(iniFile)
			ui.message(_(u"clear bookmark", "mbcs"))
	def script_moveToBookmark(self, gesture):
		appName = api.getForegroundObject().appModule.appName
		obj = api.getForegroundObject()
		title=obj.name
		if not isinstance(title,basestring) or not title or title.isspace():
			title=obj.appModule.appName  if obj.appModule else None
			if not isinstance(title,basestring) or not title or title.isspace():
				title=_("No title")
		if title.find(":") > 0:
			title = "".join(title.split(u":"))
		if title.find(u">") > 0:
			title = "".join(title.split(u">"))
		if title.find(u"<") > 0:
			title = "".join(title.split(u"<"))
		if title.find(u"?") > 0:
			title = "".join(title.split(u"?"))
		if title.find(u"\\") > 0:
			title = "".join(title.split(u"\\"))
		if title.find(u"|") > 0:
			title = "".join(title.split(u"|"))
		if title.find(u"\"") > 0:
			title = "".join(title.split(u"\""))
		if title.find(u"*") > 0:
			title = "".join(title.split(u"*"))
		if title.find(u"/") > 0:
			title = "".join(title.split(u"/"))
		pathFolder = os.path.join(os.path.dirname(__file__), 'bookmarks\\' + appName)
		bookmarkFile = os.path.join(pathFolder, title + '.bm')
		iniFile = os.path.join(pathFolder, title + '.ini')
		bl = []
		try:
			bl = cPickle.load(open(iniFile,"rb"))
		except IOError:
			ui.message(_(u"no bookmark", "mbcs"))
			return
		bmAcount =  bl[0]
		bmList = cPickle.load(open(bookmarkFile,"rb"))
		if bmAcount == len(bmList):
			bmAcount = 0
		lineNumber = bmList[bmAcount] - 1
		obj=api.getFocusObject()
		treeInterceptor=obj.treeInterceptor
		if hasattr(treeInterceptor,'TextInfo') and not treeInterceptor.passThrough:
			obj=treeInterceptor
		try:
			self.start =obj.makeTextInfo(textInfos.POSITION_ALL)
		except (NotImplementedError, RuntimeError):
			return
		try:
			self.start.move(textInfos.UNIT_LINE, lineNumber, "start")
			self.start.expand(textInfos.UNIT_LINE)
			self.start.updateCaret()
			self.start.expand(textInfos.UNIT_LINE)
			speech.cancelSpeech()
		except NotImplementedError:
			pass
		if bmAcount < len(bmList):
			bmAcountList = [bmAcount+1]
			cPickle.dump(bmAcountList, open(iniFile,"wb"))
		ui.message(_(u"", "mbcs") + str(bmAcount+1) + _(u"bookmarks", "mbcs"))	def script_saveBrowserCursor(self, gesture):
		x=0
		y=0
		obj = api.getNavigatorObject()
		try:
			p=api.getReviewPosition().pointAtStart
		except (NotImplementedError, LookupError):
			p=None
		if p:
			x=p.x
			y=p.y
		else:
			try:
				(left,top,width,height)=obj.location
			except:
				# Translators: Reported when the object has no location for the mouse to move to it.
				ui.message(_("Object has no location"))
				return
			x=left+(width/2)
			y=top+(height/2)
		basic_savePoint(1, obj.name, x,y)

	def script_pointActivate(self, gesture):

		obj=api.getNavigatorObject() 
		try:
			p=api.getReviewPosition().pointAtStart
		except (NotImplementedError, LookupError):
			p=None
		if p:
			x=p.x
			y=p.y
#		api.copyToClip(str(y))
		conf.set("mouse", "point", str(y))		conf.write(open(CurPath, "w"))
	def event_nameChange(self, obj, nextHandler):
		global isMoniter, isField
		if isMoniter == 1:
			newMouseObjectName = obj.name
			try:
				speech.cancelSpeech()
			except:
				pass
			if isField == 1:
				tl = sliceText.split(u';')
				for item in tl:
					newMouseObjectName = ''.join(newMouseObjectName.split(item))
			tones.beep(700,5)
			ui.message(newMouseObjectName)
		nextHandler()
	def event_mouseMove(self, obj, nextHandler, x, y):
		global tooltipText
		tooltipText = None
		nextHandler()

	def event_becomeNavigatorObject(self, obj, nextHandler, isFocus = False):
		if isMouseFollowObject and 11 != obj.role and 10 != obj.role and 12 != obj.role and 121 != obj.role:
			try:
				p=api.getReviewPosition().pointAtStart
			except (NotImplementedError, LookupError):
				p=None
			if p:
				x=p.x
				y=p.y
			else:
				try:
					(left, top, width, height) = obj.location
				except:
#					ui.message(_("Object has no location"))
#					wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
#					winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
					pass
					return
				x=left+(width/2)
				y=top+(height/2)
			winUser.setCursorPos(x,y)
#			mouseHandler.executeMouseMoveEvent(x,y)
		nextHandler()
	def event_show(self, obj, nextHandler):
		global tooltipText
		tooltipText = obj.name
		nextHandler()

	script_savePosition.__doc__ = _(u"save current location as landmark", "mbcs")
	script_savePosition.category = unicode("mouse navigation","mbcs")
	script_MouseMoveSettings.__doc__ = _(u"open mouse cursor navigation setup interface", "mbcs")
	script_MouseMoveSettings.category = unicode("mouse navigation","mbcs")
	script_MouseUp.__doc__ = _(u"move mouse up", "mbcs")
	script_MouseUp.category = unicode("mouse navigation","mbcs")
	script_MouseDown.__doc__ = _(u"move mouse down", "mbcs")
	script_MouseDown.category = unicode("mous navigation","mbcs")
	script_MouseLeft.__doc__ = _(u"move mouse left", "mbcs")
	script_MouseLeft.category = unicode("mouse navigation","mbcs")
	script_MouseRight.__doc__ = _(u"move mouse right", "mbcs")
	script_MouseRight.category = unicode("mouse navigation","mbcs")
	script_changeMode.__doc__ = _(u"pixel and percentage switch", "mbcs")
	script_changeMode.category = unicode("mouse navigation","mbcs")
	script_savedPositionsList.__doc__ = _(u"open solution list", "mbcs")
	script_savedPositionsList.category = unicode("mouse navigation","mbcs")
	script_nextLandmark.__doc__ = _(u"next landmark", "mbcs")
	script_nextLandmark.category = unicode("mous navigation","mbcs")
	script_priorLandmark.__doc__ = _(u"previous landmark", "mbcs")
	script_priorLandmark.category = unicode("mouse navigation","mbcs")
	script_priorScheme.__doc__ = _(u"previous solution", "mbcs")
	script_priorScheme.category = unicode("mouse navigation","mbcs")
	script_nextScheme.__doc__ = _(u"next scheme", "mbcs")
	script_nextScheme.category = unicode("mouse navigation","mbcs")
	script_savePoint.__doc__ = _(u"save landmark with current object name", "mbcs")
	script_savePoint.category = _(u"mouse navigation","mbcs")
	script_schemesListManager.__doc__ = _(u"open solution manager dialog", "mbcs")
	script_schemesListManager.category = _(u"mouse navigation","mbcs")
	script_startLooking.__doc__ = _(u"start monitoring", "mbcs")
	script_startLooking.category = _(u"mouse navigation","mbcs")
	script_toggleMouseRestriction.__doc__ = _(u"mouse restriction switch", "mbcs")
	script_toggleMouseRestriction.category = _(u"mouse navigation","mbcs")
	script_toggleMouseRestriction.__doc__ = _(u"mouse restriction switch", "mbcs")
	script_toggleMouseRestriction.category = _(u"mouse navigation","mbcs")
	script_toggleMouseFollowObject.__doc__ = _(u"mouse follows navigation cursor", "mbcs")
	script_toggleMouseFollowObject.category = _(u"mouse navigation","mbcs")	script_findMouseObject.__doc__ = unicode("set monitoring character", "mbcs")
	script_findMouseObject.category = _(u"mouse navigation","mbcs")

	script_copyMouseObjectName.__doc__ = _(u"copy character under mouse cursor", "mbcs")
	script_copyMouseObjectName.category = unicode("mouse navigation","mbcs")
	script_moniterObjectName.__doc__ = _(u"start nomal monitoring", "mbcs")
	script_moniterObjectName.category = unicode("mouse navigation","mbcs")

	script_stare.__doc__ = _(u"add bookmark", "mbcs")
	script_stare.category = unicode("mouse navigation","mbcs")
	script_moveToBookmark.__doc__ = _(u"move to bookmark", "mbcs")	script_moveToBookmark.category = _(u"鼠标导航","mbcs")	__gestures = {
	"kb(desktop):nvda+Control+numpad8" : "MouseUp",
	"kb(laptop):Windows+Control+upArrow" : "MouseUp",
	"kb(desktop):nvda+Control+numpad2" : "MouseDown",
	"kb(laptop):Windows+Control+downArrow" : "MouseDown",
	"kb(desktop):nvda+Control+numpad5" : "MouseMoveSettings",
	"kb(laptop):Windows+Control+enter" : "MouseMoveSettings",
	"kb(desktop):nvda+Control+numpad4" : "MouseLeft",
	"kb(laptop):Windows+Control+leftArrow" : "MouseLeft",
	"kb(desktop):nvda+Control+numpad6" : "MouseRight",
	"kb(laptop):Windows+Control+rightArrow" : "MouseRight",
	"kb(desktop):nvda+Control+numpad1" : "changeMode",
	"kb(laptop):Windows+Control+f12" : "changeMode",
	"kb(desktop):nvda+Control+numpad7" : "savePosition",	"kb(laptop):Windows+Control+f11" : "savePosition",
	"kb(desktop):nvda+Control+numpad9" : "savedPositionsList",	"kb(laptop):Windows+Control+f10" : "savedPositionsList",
	"kb(desktop):nvda+Control+numpad3" : "schemesListManager",	"kb(laptop):Windows+Control+f9" : "schemesListManager",
	"kb(desktop):nvda+control+numpadPlus" : "nextLandmark",	"kb(laptop):Windows+alt+rightArrow" : "nextLandmark",
	"kb(desktop):nvda+control+numpadMinus" : "priorLandmark",	"kb(laptop):Windows+alt+leftArrow" : "priorLandmark",
	"kb(desktop):nvda+control+numpadMultiply" : "nextScheme",
	"kb(laptop):Windows+alt+downArrow" : "nextScheme",
	"kb(desktop):nvda+control+numpadDivide" : "priorScheme",
	"kb(laptop):Windows+alt+upArrow" : "priorScheme",
	"kb(desktop):nvda+control+numpadDelete" : "savePoint",
	"kb(laptop):Windows+alt+delete" : "savePoint",
	"kb(desktop):nvda+control+numpadEnter" : "startLooking",
	"kb(laptop):Windows+alt+f8" : "startLooking",
	"kb(desktop):nvda+windows+numpadDelete" : "findMouseObject",
	"kb(laptop):Windows+alt+f" : "findMouseObject",
	"kb(desktop):nvda+alt+numpadMinus" : "toggleMouseRestriction",
	"kb(laptop):Windows+alt+e" : "toggleMouseRestriction",
	"kb(desktop):nvda+windows+numpadPlus" : "saveBrowserCursor",
	"kb(laptop):Windows+alt+6" : "saveBrowserCursor",	"kb(desktop):nvda+windows+numpad7" : "stare",	"kb(laptop):Windows+alt+4" : "stare",
	"kb(desktop):nvda+windows+numpadMinus" : "toggleMouseFollowObject",
	"kb(laptop):Windows+alt+x" : "toggleMouseFollowObject",
	"kb(desktop):numpadDelete" : "copyMouseObjectName",	"kb(laptop):windows+alt+c" : "copyMouseObjectName",
	"kb(desktop):nvda+windows+numpadEnter" : "moniterObjectName",	"kb(laptop):windows+alt+m" : "moniterObjectName",	"kb(desktop):nvda+windows+numpad9" : "moveToBookmark",	"kb(laptop):windows+alt+5" : "moveToBookmark",	"kb(desktop):nvda+Control+1" : "landMark1",
	"kb(laptop):Windows+Control+1" : "landMark1",
	"kb(desktop):nvda+Control+2" : "landMark2",
	"kb(laptop):Windows+Control+2" : "landMark2",
	"kb(desktop):nvda+Control+3" : "landMark3",
	"kb(laptop):Windows+Control+3" : "landMark3",
#	"kb(desktop):nvda+windows+numpadDivide" : "pointActivate",}

class MouseMove(wx.Frame):
	def __init__(self, parent):
		super(MouseMove, self).__init__(parent, wx.ID_ANY, _("MouseMove Settings"))
		self.Bind(wx.EVT_ACTIVATE, self.onActivate)
		self.Bind(wx.EVT_CLOSE, self.onClose)
		mainSizer = wx.BoxSizer(wx.VERTICAL)
		self.outputCtrl = wx.TextCtrl(self, wx.ID_ANY, size=(500, 500))
		self.outputCtrl.Bind(wx.EVT_CHAR, self.onOutputChar)
#		self.outputCtrl.Bind(wx.EVT_KEY_DOWN, self.onKeyDown)

		mainSizer.Add(self.outputCtrl, proportion=1, flag=wx.EXPAND)
		self.SetSizer(mainSizer)
		mainSizer.Fit(self)
		self.outputCtrl.SetFocus()

	def onActivate(self, evt):
		if evt.GetActive():
			self.outputCtrl.SetFocus()

	def onClose(self, evt):
		self.Destroy()
	"""
	def onKeyDown(self, evt):
		key = evt.GetKeyCode()
		if key == wx.WXK_ESCAPE:
			self.Close()
		ui.message(str(key))
	"""
	def onOutputChar(self, evt):
		key = evt.GetKeyCode()
		if key == wx.WXK_ESCAPE:
			self.Close()
		if key == 13:
			MouseStep = MouseMoveSettings.outputCtrl.GetValue()
			try:
				global step
				step = int(MouseStep)
			except ValueError:
				try:
					global isPercent
					isPercent = int(conf.get(MouseStep, 'p'))
					x = int(conf.get(MouseStep, 'x'))
					y = int(conf.get(MouseStep, 'y'))
				except ConfigParser.NoSectionError:
					MouseMoveSettings.outputCtrl.SetValue('')
					queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"input error, Please input digits or solution name", "mbcs"))
					return
#				mouseHandler.executeMouseMoveEvent(0, 0)
				if isPercent ==1:
					x = xPercentToPixel(x)
					y = yPercentToPixel(y)
				winUser.setCursorPos(x, y)
				mouseHandler.executeMouseMoveEvent(x, y)
				self.Close()
				return
			conf.set("mouse", "step", MouseStep)
			conf.write(open(CurPath, "w"))
			self.Close()
		if key == 341:
			if MoveAudio == 1:
				global MoveAudio
				MoveAudio = 0
				conf.set("mouse", "MoveAudio", "0")
				conf.write(open(CurPath, "w"))
				tones.beep(700, 10)
#				queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"close mouse moving sound", "mbcs"))
			else:
				global MoveAudio
				MoveAudio = 1
				conf.set("mouse", "MoveAudio", "1")
				conf.write(open(CurPath, "w"))
				tones.beep(100, 10)
#				queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"open mouse moving sound", "mbcs"))
			self.Close()

		if key ==342:
			if MoveInfo == 1:
				global MoveInfo
				MoveInfo = 0
				conf.set("mouse", "MoveInfo", "0")
				conf.write(open(CurPath, "w"))
				tones.beep(700, 10)
#				queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"close hint when moving mouse", "mbcs"))
			else:
				global MoveInfo
				MoveInfo = 1
				conf.set("mouse", "MoveInfo", "1")
				conf.write(open(CurPath, "w"))
#				queueHandler.queueFunction(queueHandler.eventQueue,speech.speakMessage,_(u"open mouse movement hint", "mbcs"))
				tones.beep(100, 10)
			self.Close()
		if key ==340:
			mark = MouseMoveSettings.outputCtrl.GetValue()
			try:
				conf.add_section(mark)
			except ConfigParser.DuplicateSectionError:
				pass
			p = winUser.getCursorPos()
			if isPercent == 1:
				conf.set(mark, "p", "1")
				p[0] = xPixelToPercent(p[0])
				p[1] = yPixelToPercent(p[1])
			else:
				conf.set(mark, "p", "0")
			conf.set(mark, "x", str(p[0]))
			conf.set(mark, "y", str(p[1]))
			conf.write(open(CurPath, "w"))
			self.Close()
		evt.Skip()

def activate():
	global MouseMoveSettings
	if not MouseMoveSettings:
		MouseMoveSettings = MouseMove(gui.mainFrame)
	MouseMoveSettings.Raise()
	MouseMoveSettings.Maximize()
	MouseMoveSettings.Show()

def basic_savePoint(flag, name=None, x=0, y=0):
		pointName = name
		if x == 0 and y == 0:
			x, y = win32api.GetCursorPos()
			if isMouseRestriction and isPercent == 0:
				xx,yy, ww, hh = api.getForegroundObject().parent.location				x = x - xx
				y = y - yy
		appName = api.getForegroundObject().appModule.appName
		pathFolder = os.path.join(os.path.dirname(__file__), 'landmarks\\' + appName)
		iniFile = os.path.join(pathFolder, 'scheme.ini')
		if not os.path.exists(pathFolder):
			os.mkdir(pathFolder)
			obj=api.getForegroundObject()
			title=obj.name
			if not isinstance(title,basestring) or not title or title.isspace():
				title=obj.appModule.appName  if obj.appModule else None
				if not isinstance(title,basestring) or not title or title.isspace():
					title=_("No title")
			if title.find(":") > 0:
				title = "".join(title.split(u":"))
			if title.find(u">") > 0:
				title = "".join(title.split(u">"))
			if title.find(u"<") > 0:
				title = "".join(title.split(u"<"))
			if title.find(u"?") > 0:
				title = "".join(title.split(u"?"))
			if title.find(u"\\") > 0:
				title = "".join(title.split(u"\\"))
			if title.find(u"|") > 0:
				title = "".join(title.split(u"|"))
			if title.find(u"\"") > 0:
				title = "".join(title.split(u"\""))
			if title.find(u"*") > 0:
				title = "".join(title.split(u"*"))
			if title.find(u"/") > 0:
				title = "".join(title.split(u"/"))
			with codecs.open(iniFile,'w','utf-8') as conf:
				conf.write(title)
		with codecs.open(iniFile,'r','utf-8') as conf:
			iniData = conf.read() + '.lm'
		path = os.path.join(pathFolder, iniData)
		global isPercent, isMouseRestriction
		if isPercent == 1:
			x = xPixelToPercent(x)
			y = yPixelToPercent(y)
		if name == api.getForegroundObject().name:
			name = None
		try:
			name = '['+name+']'
		except TypeError:
			global tooltipText
			if tooltipText:
				name = '[' + tooltipText + ']'
			else:
				name = '['+_(u"unamed", "mbcs")+str(x)+_(u"colum", "mbcs")+str(y)+_(u"row", "mbcs")+']'
		try:
			nameList = name.split(u'\n')
#			del nameList[nameList.index('\n')]
			name = ''.join(nameList)
		except:
			pass
		pointName = name
		p = name+'\n'+str(x)+','+str(y)+','+str(isPercent) + ',' + str(isMouseRestriction)
		try:
			with codecs.open(path,'r','utf-8') as f:
				data = f.read().strip()
		except Exception ,e:
			data = u''
		if name in data:
			data = data.split('\n')
			i = data.index(name)
			del data [i]
			del data [i]
			data = '\n'.join(data)
			p = data+u'\n'+p
		else:
			p = data+u'\n'+p
		with codecs.open(path,'w','utf-8') as f:
			f.write(p)
			if flag == 1:
				ui.message(pointName+_(u'save successful!', "mbcs"))
				wav = os.path.join(os.path.dirname(__file__), 'create.wav')
				winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
			tones.beep(300, 5)

def xPixelToPercent(CurrentValue):
	if isMouseRestriction:
		x,y, w, h = api.getForegroundObject().parent.location
		return int(round(float(CurrentValue-x) /(w-1) * 100))
	else:
		return int(round(float(CurrentValue) /screenWidth * 100))

def xPercentToPixel(CurrentPercent):
	if isMouseRestriction:
		x,y, w, h = api.getForegroundObject().parent.location
		return int(round(float(CurrentPercent) / 100 * (w-1) + x))
	else:
		return int(round(float(CurrentPercent) / 100 * screenWidth))

def yPixelToPercent(CurrentValue):
	if isMouseRestriction:
		x,y, w, h = api.getForegroundObject().parent.location
		return int(round(float(CurrentValue-y) /(h-1)* 100))
	else:
		return int(round(float(CurrentValue) /screenHeight* 100))

def yPercentToPixel(CurrentPercent):
	if isMouseRestriction:
		x,y, w, h = api.getForegroundObject().parent.location
		return int(round(float(CurrentPercent) / 100 * (h-1)+y))
	else:
		return int(round(float(CurrentPercent) / 100 * screenHeight))

def looking1():
	global isTimer_looking, oldMouseObjectName, oldobj, sliceText, isField
	if isTimer_looking == 1:
		newMouseObjectName = oldobj.name
		if newMouseObjectName != oldMouseObjectName:
			oldMouseObjectName = newMouseObjectName
			try:
				speech.cancelSpeech()
			except:
				pass
			if not newMouseObjectName:
				isTimer_looking = 0
				isField = 0
				ui.message(_(u"automaticly stop monitoring", "mbcs"))
				return
			if isField == 1:
				tl = sliceText.split(u';')
				for item in tl:
					newMouseObjectName = ''.join(newMouseObjectName.split(item))
			tones.beep(700,5)
			ui.message(newMouseObjectName)
		tl2 = Timer(0.5, looking2)
		tl2.start()

def looking2():
	tl1 = Timer(0.5, looking1)
	tl1.start()

def stare1():
	global isTimer_stare, oldMouseObjectName, oldobj, sliceText, isField
	if isTimer_stare == 1:
		newMouseObjectName = api.getMouseObject().name
		if newMouseObjectName != oldMouseObjectName:
			oldMouseObjectName = newMouseObjectName
			try:
				speech.cancelSpeech()
			except:
				pass
			if not newMouseObjectName:				isTimer_stare = 0
				isField = 0				ui.message(_(u"automaticly stop monitoring", "mbcs"))
				return
			if isField == 1:
				tl = sliceText.split(u';')
				for item in tl:
					newMouseObjectName = ''.join(newMouseObjectName.split(item))
			tones.beep(700,5)
			ui.message(newMouseObjectName)
		tl4 = Timer(0.5, stare2)
		tl4.start()

def stare2():
	tl3 = Timer(0.5, stare1)
	tl3.start()

def executeIsFocus():
	obj=api.getMouseObject()
	if not isinstance(obj,NVDAObject):
		wav = os.path.join(os.path.dirname(__file__), 'noLocation.wav')
		winsound.PlaySound(wav, winsound.SND_FILENAME|winsound.SND_ASYNC)
	obj.setFocus()

def executeIsBrowser():
	obj=api.getMouseObject()
	api.setNavigatorObject(obj)