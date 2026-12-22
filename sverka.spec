a = Analysis(['sverka.py'], pathex=['.'], hiddenimports=['tkinter'], noarchive=False)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='Сверка топлива', console=False, upx=False)
