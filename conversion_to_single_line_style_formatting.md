# conversion_to_single_line_style_formatting.md </br>(1行配合変換)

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
    + getMixQtyCodes():array~MixQtyCode~
}
class SingleLineMixTable{
    - mixPercentCodes_:array~MixPercentCode~
    - materialsCol_:array~String~
    - sampleCreationConditionCodeCol_:Int
    - newMixTable_:NewMixTable
    + setMixPercentCodes(array~MixPercentCode~):None
    + setMaterialsCol(array~String~):None
    + setSampleCreationConditionCodeCol(Int):None
    + getMixPercentCodes():array~MixPercentCode~
    + getMaterialsCol():array~String~
    + addNewMaterials():None
}
class MixQtyCode{
    - codeName_:String
    - totalQty_:Float
    - materialsQty_:Dict[String,Float]
    - materialsQtyPercent_:Dict[String,Float]
    + setMaterialsQty(Dict[String,Float]):None
    + setCodeName(String):None
    + setTotalQty(Float):None
    + getMaterialsQty():Dict[String,Float]
    + getMaterialsPercent():Dict[String,Float]
}
class MixPercentCode{
    - materialsPercent_:array~Float~
    - codeName_:String
    - testNo_:String
    - testDate_:String
    + setMaterialsPercent(array~Float~):None
    + setCodeName(String):None
    + setTestNo(String):None
    + setTestDate(String):None
    + getMaterialsPercent():array~Float~
}
NewMixTable o-- MixQtyCode
SingleLineMixTable o-- MixPercentCode
SingleLineMixTable o-- NewMixTable

