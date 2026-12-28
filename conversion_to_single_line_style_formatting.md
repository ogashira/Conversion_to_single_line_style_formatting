# conversion_to_single_line_style_formatting.md </br>(1行配合変換)

## クラス図
```mermaid
---
title: conversion_to_single_line_style_formatting
---
classDiagram
direction TB


class NewMixTable{
    - mixQtyCodes_:array~MixQtyCode~
    - newMaterialsCol_:array~String~
    + setMixQtyCodes(array~MixQtyCode~):None
    + setNewMaterialsCol(array~String~):None
    + getNewMaterialsCol():array~String~
    + getMixQtyCodesCnt():Int
    + getMixQtyCodes():array~MixQtyCode~
    + showStanderdMix():None
    + createNewMaterialsPercent(array~String~):None
    + fillIntoResultArr(array~Variant~, Int):None
    + arrayComparison(array~MixPercentCode~):None
    + arrayComparisonInNewMaterialsPercent():None
}
class SingleLineMixTable{
    - mixPercentCodes_:array~MixPercentCode~
    - materialsCol_:array~String~
    - mixStopCol:int
    - newMixTable_:NewMixTable
    - resultMaterialsCol:array~String~
    + setMixPercentCodes(array~MixPercentCode~):None
    + setMaterialsCol(array~String~):None
    + setNewMixTable(NewMixTable):None
    + setMixStopCol(Int):None
    + getMixPercentCodes():array~MixPercentCode~
    + getMaterialsCol():array~String~
    + addNewMaterials():None
    - getMissingMaterials_():array~String~
    + showStanderdMix():None
    + createNewMaterialsPercent():None
    + showMixPercent():None
    + drawBorders(int):None
    - setNumberDigitToSecond(int,int):None
    + arrayComparison():None
    + arrayComparisonInNewMaterialsPercent():None
}
class MixQtyCode{
    - testNo_:String
    - codeName_:String
    - totalQty_:Double
    - materialsQty_:Dict[String,Double]
    - materialsQtyPercent_:Dict[String,Double]
    - newMaterialsPercent_:array~Double~
    + setMaterialsQty(Dict[String,Double]):None
    + setTestNo(String):None
    + setCodeName(String):None
    + setTotalQty(Double):None
    + getMaterialsQty():Dict[String,Double]
    + getMaterialsPercent():Dict[String,Double]
    + fillInToMixMtx(array~Variant~, Int):None
    + createNewMaterialsPercent(array~String~):None
    + fillInToResultArr(array~Variant~, Int):None
    + arrayComparison(array~MixPercentCode~):None
    + arrayComparisonInNewMaterialsPercent(MixQtyCode):None
    + arrayComparisonMyself(array~Double~):String
}
class MixPercentCode{
    - materialsPercent_:array~Double~
    - codeName_:String
    - testNo_:String
    - testDate_:String
    + setMaterialsPercent(array~Double~):None
    + setCodeName(String):None
    + setTestNo(String):None
    + setTestDate(String):None
    + getMaterialsPercent():array~Double~
    + addNewMaterialsPercent(array~Strng~):None 
    + fillInToMixMtx(array~Variant~, Int):None
    + arrayComparison(array~Double~):String
}
NewMixTable o-- MixQtyCode
SingleLineMixTable o-- MixPercentCode
SingleLineMixTable o-- NewMixTable
```

## materials_percentとnew_materials_percentの比較ロジック(arrayComparison())
```mermaid
---
title: materials_percentとnew_materials_percentの比較(arrayComparison())
---
classDiagram
direction TB 


class SingleLineMixTable{
    - mixPercentCodes_①:array~MixPercentCode~
    - newMixTable_:NewMixTable
    + arrayComparison():None
       -> NewMixTable.arrayComparison(mixPercentCodes_①)
}
class NewMixTable{
    - mixQtyCodes_:array~MixQtyCode~
    + arrayComparison(mixPercentCodes_①):None
    -> For each MixQtyCode in mixQtyCodes_():
        -> MixQtyCode.arrayComparison(mixPercentCodes_①)
}
class MixQtyCode{
    - newMaterialsPercent_②:array~Double~
    + arrayComparison(mixPercentCodes_①):None
    -> For each MixPercentCode in mixPercentCodes_①():
       ->MixPercentCode.arrayComparison(newMaterialsPercent_②)
}
class MixPercentCode{
    - materialsPercent_③:array~Double~
    + arrayComparison(newMaterialsPercent_②):String
       -> Compare (materialsPercent_③ and newMaterialsPercent_②)
}
NewMixTable o-- MixQtyCode
SingleLineMixTable o-- MixPercentCode
SingleLineMixTable o-- NewMixTable
```
1. SingleLineMixTable.arrayComparison()が呼ばれると、メンバ変数のMixPercentCode①の配列をNewMixTable.arrayComparison()に渡す。
1. NewMixTable.arrayComparison()が呼ばれると、メンバ変数のMixQtyCodeの配列をループし、各MixQtyCodeに対してMixQtyCode.arrayComparison()を呼ぶ。その時、引数として受け取ったMixPercentCode①の配列を引数として渡す。
1. MixQtyCode.arrayComparison()が呼ばれると、MixPercentCodeの配列をループし、各MixPercentCodeに対してMixPercentCode.arrayComparison()を呼ぶ。その時、メンバ変数のnewMaterialsPercent_②を引数として渡す。
1. MixPercentCode.arrayComparison()が呼ばれると、メンバ変数のmaterialsPercent_③と引数として渡されたnewMaterialsPercent_②を比較する。両配列が同じであれば、MixPercentCodeのcodeNameを返す。異なれば、空文字を返す。
1. codeNameが返された場合、MixQtyCode.arrayComparison()はそのcodeNameを書き換える。
## new_materials_percentの比較ロジック(arrayComparisonInNewMaterialsPercent())
```mermaid
---
title: new_materials_percentの比較(arrayComparison())
---
classDiagram
direction TB 


class SingleLineMixTable{
    - newMixTable_:NewMixTable
    + arrayComparisonInNewMaterialsPercent():None
       -> NewMixTable.arrayComparisonInNewMaterialsPercent()
}
class NewMixTable{
    - mixQtyCodes_:array~MixQtyCode~
    + arrayComparisonInNewMaterialsPercent():None
    -> For i = UBound(mixQtyCodes_) To LBound(mixQtyCodes_) Step -1
        -> For j = i-1 To LBound(mixQtyCodes_) Step -1
            -> call mixQtyCodes_(i).arrayComparisonInNewMaterialsPercent(mixQtyCodes_(j)[-1]) 
}
class MixQtyCode{
    - newMaterialsPercent_:array~Double~
    + arrayComparisonInNewMaterialsPercent(mixQtyCodes_[-1]):None
    -> sameCodeName = mixQtyCodes[-1].arrayComparisonMyself(newMaterialsPercent_)
    + arrayComparisonMyself(newMaterialsPercent_):String
    -> Compare (newMaterialsPercent_ and newMaterialsPercent_[-1])
}
NewMixTable o-- MixQtyCode
SingleLineMixTable o-- NewMixTable
```
1. SingleLineMixTable.arrayComparisonInNewMaterialsPercent()が呼ばれると、NewMixTable.arrayComparisonInNewMaterialsPercent()を呼ぶ。
1. NewMixTable.arrayComparisonInNewMaterialsPercent()の中では、自身のメンバ変数であるmixQtyCodes_の配列を逆順でループし、mixQtyCodes_(i)のarrayComparisonInNewMaterialsPercent()を呼ぶが、その引数としてmixQtyCodes_(i)の1つ前の要素であるmixQtyCodes_(j)を渡す。
1. MixQtyCode.arrayComparisonInNewMaterialsPercent()の中では、引数として渡された一つ手前のインスタンスmixQtyCodes_(j)のarrayComparisonMyself()を呼ぶが、その引数として自身のメンバ変数であるnewMaterialsPercent_を渡す。
1. 一つ前のMixQtyCode.arrayComparisonMyself()の中で、一つ前のインスタンス(自身のメンバ変数newMaterialsPercent_）と引き数として渡された一つ後のMixQtyCodeインスタンスのnewMaterialsPercentを比較し、同じであればcodeNameを返す。異なれば空文字を返す。
1. codeNameが返された場合、MixQtyCode.arrayComparisonInNewMaterialsPercent()はそのcodeNameを書き換える。

