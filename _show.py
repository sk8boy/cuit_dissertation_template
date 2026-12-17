import io, re
with io.open('Source/VBAProject/CUITMacro.bas','rb') as f:
    txt=f.read().decode('gbk')
print('count "Sub BlindBuildDeclaration":', txt.count('Sub BlindBuildDeclaration'))
print('count "BlindBuildDeclaration blindDoc":', txt.count('BlindBuildDeclaration blindDoc'))
print('count "BlindBuildDeclaration decSec":', txt.count('BlindBuildDeclaration decSec'))
# show first 6 lines of the sub
a=txt.find('Private Sub BlindBuildDeclaration')
print('--- sub head ---')
print('\n'.join(txt[a:a+400].split('\n')[:6]))
# show call site region
c=txt.find('声明页:定位第2节')
print('--- call site ---')
print(txt[c-30:c+260])
