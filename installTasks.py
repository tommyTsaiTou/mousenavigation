import addonHandler
import os
import shutil

def onInstall():
	"""Copy landmark and bookmark to new position"""
	oldLandmarkPosition = os.path.join(os.path.dirname(__file__), "..", "MouseNavigation", "globalPlugins", "MouseNavigation", "landmarks")
	newLandmarkPosition = os.path.join(os.path.dirname(__file__), "globalPlugins", "MouseNavigation", "landmarks")
	oldBookMarkPosition = os.path.join(os.path.dirname(__file__), "..", "MouseNavigation", "globalPlugins", "MouseNavigation", "bookmarks")
	newBookMarkPostiton = os.path.join(os.path.dirname(__file__), "globalPlugins", "MouseNavigation", "bookmarks") 
	if not os.path.exists(oldLandmarkPosition):
		if not os.path.exists(newLandmarkPosition):
			os.mkdir(newLandmarkPosition)
	else:
		try:
			shutil.copytree(oldLandmarkPosition, newLandmarkPosition)
		except IOError, WindowsError:
			pass

	if not os.path.exists(oldBookMarkPosition):
		if not os.path.exists(newBookMarkPostiton):
			os.mkdir(newBookMarkPostiton)
	else:
		try:
			shutil.copytree(oldBookMarkPosition, newBookMarkPostiton)
		except IOError, WindowsError:
			pass
