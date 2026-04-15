# NCBI BLAST 歧義 ASV 審核報告

- 代表序列數: 29
- 分類統計:
  - `NO_TIER1_100%`: 9
  - `NO_MITOGENOME_DATA`: 2
  - `TIER1_AMBIGUOUS[Scomber_australasicus,Scomber_colias,Scomber_japonicus]`: 2
  - `TIER1_AMBIGUOUS[Collichthys_niveatus,Larimichthys_polyactis]`: 2
  - `TIER1_SINGLE_SPECIES→Sphyraena_putnamae`: 2
  - `TIER1_SINGLE_SPECIES→Sardinella_fijiensis`: 1
  - `TIER1_SINGLE_SPECIES→Decapterus_macrosoma`: 1
  - `TIER1_AMBIGUOUS[Paramonacanthus_choirocephalus,Paramonacanthus_sulcatus]`: 1
  - `TIER1_SINGLE_SPECIES→Alepes_kleinii`: 1
  - `TIER1_SINGLE_SPECIES→Decapterus_maruadsi`: 1
  - `TIER1_SINGLE_SPECIES→Scomberoides_tol`: 1
  - `TIER1_SINGLE_SPECIES→Scomberomorus_commerson`: 1
  - `TIER1_AMBIGUOUS[Drepane_longimana,Drepane_punctata]`: 1
  - `TIER1_AMBIGUOUS[Cobitis_takatsuensis,Niwaella_delicata,Stolephorus_insularis]`: 1
  - `TIER1_SINGLE_SPECIES→Stolephorus_insularis`: 1
  - `TIER1_UNEXPECTED→Siganus_sutor`: 1
  - `TIER1_SINGLE_SPECIES→Ambassis_gymnocephalus`: 1

## 詳細結果

### ambig_001|Encrasicholina_heteroloba_or_Encrasicholina_pseudoheteroloba|top_reads=1010274|from=FS1/A25|country=泰國
- **物種對**: `Encrasicholina_heteroloba_or_Encrasicholina_pseudoheteroloba`
- **最高 reads**: 1010274  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 0 hits  /  Tier 2: 9
- **結論**: `NO_MITOGENOME_DATA`

### ambig_002|Encrasicholina_heteroloba_or_Encrasicholina_pseudoheteroloba|top_reads=1311|from=FS2/B19|country=越南
- **物種對**: `Encrasicholina_heteroloba_or_Encrasicholina_pseudoheteroloba`
- **最高 reads**: 1311  /  **國別**: 越南
- **Tier 1 (mitogenome)**: 0 hits  /  Tier 2: 9
- **結論**: `NO_MITOGENOME_DATA`

### ambig_003|Sardinella_albella_or_Sardinella_fijiensis|top_reads=131712|from=FS1/A21|country=泰國
- **物種對**: `Sardinella_albella_or_Sardinella_fijiensis`
- **最高 reads**: 131712  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 20 hits  /  Tier 2: 30
- **結論**: `TIER1_SINGLE_SPECIES→Sardinella_fijiensis`
- **Tier 1 100% 物種**: Sardinella_fijiensis
- Top Tier 1 hits:
  - `Sardinella_fijiensis` id=100.0%, acc=NC_035874
  - `Sardinella_fijiensis` id=100.0%, acc=NC_044472
  - `Sardinella_fijiensis` id=100.0%, acc=MH011393

### ambig_004|Sardinella_albella_or_Sardinella_fijiensis|top_reads=1783|from=FS1/A12|country=越南
- **物種對**: `Sardinella_albella_or_Sardinella_fijiensis`
- **最高 reads**: 1783  /  **國別**: 越南
- **Tier 1 (mitogenome)**: 20 hits  /  Tier 2: 30
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Sardinella_fijiensis` id=99.4%, acc=NC_035874
  - `Sardinella_fijiensis` id=99.4%, acc=NC_044472
  - `Sardinella_fijiensis` id=99.4%, acc=MH011393

### ambig_005|Scomber_colias_or_Scomber_japonicus|top_reads=61907|from=FS1/A29|country=菲律賓
- **物種對**: `Scomber_colias_or_Scomber_japonicus`
- **最高 reads**: 61907  /  **國別**: 菲律賓
- **Tier 1 (mitogenome)**: 17 hits  /  Tier 2: 33
- **結論**: `TIER1_AMBIGUOUS[Scomber_australasicus,Scomber_colias,Scomber_japonicus]`
- **Tier 1 100% 物種**: Scomber_australasicus, Scomber_colias, Scomber_japonicus
- Top Tier 1 hits:
  - `Scomber_japonicus` id=100.0%, acc=PX804228
  - `Scomber_colias` id=100.0%, acc=OK501306
  - `Scomber_colias` id=100.0%, acc=PV720036

### ambig_006|Scomber_colias_or_Scomber_japonicus|top_reads=61116|from=FS1/A29|country=菲律賓
- **物種對**: `Scomber_colias_or_Scomber_japonicus`
- **最高 reads**: 61116  /  **國別**: 菲律賓
- **Tier 1 (mitogenome)**: 17 hits  /  Tier 2: 33
- **結論**: `TIER1_AMBIGUOUS[Scomber_australasicus,Scomber_colias,Scomber_japonicus]`
- **Tier 1 100% 物種**: Scomber_australasicus, Scomber_colias, Scomber_japonicus
- Top Tier 1 hits:
  - `Scomber_japonicus` id=100.0%, acc=PX804228
  - `Scomber_colias` id=100.0%, acc=OK501306
  - `Scomber_colias` id=100.0%, acc=PV720036

### ambig_007|Upeneus_guttatus_or_Upeneus_tragula|top_reads=38937|from=FS1/A25|country=泰國
- **物種對**: `Upeneus_guttatus_or_Upeneus_tragula`
- **最高 reads**: 38937  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 12 hits  /  Tier 2: 38
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Upeneus_tragula` id=99.4%, acc=PX904200
  - `Upeneus_tragula` id=99.4%, acc=PX904170
  - `Upeneus_tragula` id=99.4%, acc=PX904199

### ambig_008|Upeneus_guttatus_or_Upeneus_tragula|top_reads=37900|from=FS1/A25|country=泰國
- **物種對**: `Upeneus_guttatus_or_Upeneus_tragula`
- **最高 reads**: 37900  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 13 hits  /  Tier 2: 37
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Upeneus_tragula` id=98.8%, acc=PX904200
  - `Upeneus_tragula` id=98.8%, acc=PX904170
  - `Upeneus_japonicus` id=98.8%, acc=NC_063704

### ambig_009|Encrasicholina_devisi_or_Encrasicholina_heteroloba|top_reads=36857|from=FS1/A26|country=泰國
- **物種對**: `Encrasicholina_devisi_or_Encrasicholina_heteroloba`
- **最高 reads**: 36857  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 4 hits  /  Tier 2: 15
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Engraulis_eurystole` id=86.9%, acc=PV642270
  - `Engraulis_eurystole` id=86.9%, acc=PV642274
  - `Engraulis_eurystole` id=86.9%, acc=PV642276

### ambig_010|Decapterus_macrosoma_or_Decapterus_muroadsi|top_reads=42801|from=FS1/A12|country=越南
- **物種對**: `Decapterus_macrosoma_or_Decapterus_muroadsi`
- **最高 reads**: 42801  /  **國別**: 越南
- **Tier 1 (mitogenome)**: 14 hits  /  Tier 2: 36
- **結論**: `TIER1_SINGLE_SPECIES→Decapterus_macrosoma`
- **Tier 1 100% 物種**: Decapterus_macrosoma
- Top Tier 1 hits:
  - `Decapterus_macrosoma` id=100.0%, acc=PX804226
  - `Decapterus_macrosoma` id=100.0%, acc=NC_023458
  - `Decapterus_macrosoma` id=100.0%, acc=PX804224

### ambig_011|Collichthys_niveatus_or_Larimichthys_polyactis|top_reads=11502|from=FS1/A6|country=韓國
- **物種對**: `Collichthys_niveatus_or_Larimichthys_polyactis`
- **最高 reads**: 11502  /  **國別**: 韓國
- **Tier 1 (mitogenome)**: 22 hits  /  Tier 2: 28
- **結論**: `TIER1_AMBIGUOUS[Collichthys_niveatus,Larimichthys_polyactis]`
- **Tier 1 100% 物種**: Collichthys_niveatus, Larimichthys_polyactis
- Top Tier 1 hits:
  - `Larimichthys_polyactis` id=100.0%, acc=NC_013754
  - `Larimichthys_polyactis` id=100.0%, acc=GU586227
  - `Collichthys_niveatus` id=100.0%, acc=NC_014263

### ambig_012|Collichthys_niveatus_or_Larimichthys_polyactis|top_reads=11361|from=FS1/A6|country=韓國
- **物種對**: `Collichthys_niveatus_or_Larimichthys_polyactis`
- **最高 reads**: 11361  /  **國別**: 韓國
- **Tier 1 (mitogenome)**: 23 hits  /  Tier 2: 27
- **結論**: `TIER1_AMBIGUOUS[Collichthys_niveatus,Larimichthys_polyactis]`
- **Tier 1 100% 物種**: Collichthys_niveatus, Larimichthys_polyactis
- Top Tier 1 hits:
  - `Larimichthys_polyactis` id=100.0%, acc=NC_013754
  - `Larimichthys_polyactis` id=100.0%, acc=GU586227
  - `Collichthys_niveatus` id=100.0%, acc=NC_014263

### ambig_013|Paramonacanthus_choirocephalus_or_Paramonacanthus_oblongus|top_reads=8733|from=FS1/A28|country=泰國
- **物種對**: `Paramonacanthus_choirocephalus_or_Paramonacanthus_oblongus`
- **最高 reads**: 8733  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 20 hits  /  Tier 2: 30
- **結論**: `TIER1_AMBIGUOUS[Paramonacanthus_choirocephalus,Paramonacanthus_sulcatus]`
- **Tier 1 100% 物種**: Paramonacanthus_choirocephalus, Paramonacanthus_sulcatus
- Top Tier 1 hits:
  - `Paramonacanthus_sulcatus` id=100.0%, acc=PZ137022
  - `Paramonacanthus_choirocephalus` id=100.0%, acc=NC_011931
  - `Paramonacanthus_sulcatus` id=100.0%, acc=PZ137023

### ambig_014|Alepes_djedaba_or_Alepes_kleinii|top_reads=8993|from=FS2/B20|country=泰國
- **物種對**: `Alepes_djedaba_or_Alepes_kleinii`
- **最高 reads**: 8993  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 12 hits  /  Tier 2: 38
- **結論**: `TIER1_SINGLE_SPECIES→Alepes_kleinii`
- **Tier 1 100% 物種**: Alepes_kleinii
- Top Tier 1 hits:
  - `Alepes_kleinii` id=100.0%, acc=NC_023524
  - `Alepes_kleinii` id=100.0%, acc=OR668918
  - `Alepes_djedaba` id=99.4%, acc=NC_037049

### ambig_015|Decapterus_maruadsi_or_Decapterus_russelli|top_reads=2113|from=FS1/A28|country=泰國
- **物種對**: `Decapterus_maruadsi_or_Decapterus_russelli`
- **最高 reads**: 2113  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 10 hits  /  Tier 2: 40
- **結論**: `TIER1_SINGLE_SPECIES→Decapterus_maruadsi`
- **Tier 1 100% 物種**: Decapterus_maruadsi
- Top Tier 1 hits:
  - `Decapterus_maruadsi` id=100.0%, acc=NC_024556
  - `Decapterus_russelli` id=99.4%, acc=MN711693
  - `Decapterus_maruadsi` id=98.1%, acc=OP459436

### ambig_016|Sphyraena_putnamae_or_Sphyraena_qenie|top_reads=3652|from=FS1/A25|country=泰國
- **物種對**: `Sphyraena_putnamae_or_Sphyraena_qenie`
- **最高 reads**: 3652  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 18 hits  /  Tier 2: 32
- **結論**: `TIER1_SINGLE_SPECIES→Sphyraena_putnamae`
- **Tier 1 100% 物種**: Sphyraena_putnamae
- Top Tier 1 hits:
  - `Sphyraena_putnamae` id=100.0%, acc=PZ123358
  - `Sphyraena_guachancho` id=88.8%, acc=NC_088028
  - `Cheilinus_undulatus` id=78.8%, acc=MH688050

### ambig_017|Sphyraena_putnamae_or_Sphyraena_qenie|top_reads=6|from=FS1/A28|country=泰國
- **物種對**: `Sphyraena_putnamae_or_Sphyraena_qenie`
- **最高 reads**: 6  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 12 hits  /  Tier 2: 38
- **結論**: `TIER1_SINGLE_SPECIES→Sphyraena_putnamae`
- **Tier 1 100% 物種**: Sphyraena_putnamae
- Top Tier 1 hits:
  - `Sphyraena_putnamae` id=100.0%, acc=PZ123358
  - `Sphyraena_guachancho` id=89.0%, acc=NC_088028
  - `Apteronotus_albifrons` id=78.7%, acc=NC_004692

### ambig_018|Scomberoides_commersonnianus_or_Scomberoides_tol|top_reads=448|from=FS2/B29|country=泰國
- **物種對**: `Scomberoides_commersonnianus_or_Scomberoides_tol`
- **最高 reads**: 448  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 7 hits  /  Tier 2: 23
- **結論**: `TIER1_SINGLE_SPECIES→Scomberoides_tol`
- **Tier 1 100% 物種**: Scomberoides_tol
- Top Tier 1 hits:
  - `Scomberoides_tol` id=100.0%, acc=OR668917
  - `Scomberoides_commersonnianus` id=99.4%, acc=PZ210676
  - `Scomberoides_lysan` id=96.2%, acc=NC_063497

### ambig_019|Johnius_belangerii_or_Johnius_carouna|top_reads=1930|from=FS1/A21|country=泰國
- **物種對**: `Johnius_belangerii_or_Johnius_carouna`
- **最高 reads**: 1930  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 7 hits  /  Tier 2: 20
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Johnius_carouna` id=99.4%, acc=NC_035981
  - `Johnius_borneensis` id=83.3%, acc=NC_041308
  - `Channa_punctata` id=80.1%, acc=NC_042213

### ambig_020|Scomberomorus_commerson_or_Scomberomorus_sinensis|top_reads=461|from=FS2/B20|country=泰國
- **物種對**: `Scomberomorus_commerson_or_Scomberomorus_sinensis`
- **最高 reads**: 461  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 18 hits  /  Tier 2: 32
- **結論**: `TIER1_SINGLE_SPECIES→Scomberomorus_commerson`
- **Tier 1 100% 物種**: Scomberomorus_commerson
- Top Tier 1 hits:
  - `Scomberomorus_commerson` id=100.0%, acc=PZ210675
  - `Scomberomorus_commerson` id=99.4%, acc=PP437202
  - `Scomberomorus_commerson` id=99.4%, acc=PZ160644

### ambig_021|Rastrelliger_brachysoma_or_Rastrelliger_kanagurta|top_reads=730|from=FS2/B29|country=泰國
- **物種對**: `Rastrelliger_brachysoma_or_Rastrelliger_kanagurta`
- **最高 reads**: 730  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 18 hits  /  Tier 2: 32
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Rastrelliger_kanagurta` id=99.4%, acc=OM460829
  - `Rastrelliger_brachysoma` id=99.4%, acc=NC_013485
  - `Rastrelliger_brachysoma` id=99.4%, acc=OM460828

### ambig_022|Drepane_longimana_or_Drepane_punctata|top_reads=328|from=FS2/B17|country=泰國
- **物種對**: `Drepane_longimana_or_Drepane_punctata`
- **最高 reads**: 328  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 8 hits  /  Tier 2: 42
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Drepane_punctata` id=99.4%, acc=KM273123
  - `Drepane_longimana` id=99.4%, acc=KP164983
  - `Labracoglossa_argentiventris` id=88.8%, acc=NC_013139

### ambig_023|Drepane_longimana_or_Drepane_punctata|top_reads=121|from=FS2/B20|country=泰國
- **物種對**: `Drepane_longimana_or_Drepane_punctata`
- **最高 reads**: 121  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 9 hits  /  Tier 2: 41
- **結論**: `TIER1_AMBIGUOUS[Drepane_longimana,Drepane_punctata]`
- **Tier 1 100% 物種**: Drepane_longimana, Drepane_punctata
- Top Tier 1 hits:
  - `Drepane_punctata` id=100.0%, acc=KM273123
  - `Drepane_longimana` id=100.0%, acc=KP164983
  - `Labracoglossa_argentiventris` id=89.4%, acc=NC_013139

### ambig_024|Stolephorus_chinensis_or_Stolephorus_insularis|top_reads=210|from=FS2/B21|country=泰國
- **物種對**: `Stolephorus_chinensis_or_Stolephorus_insularis`
- **最高 reads**: 210  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 5 hits  /  Tier 2: 45
- **結論**: `TIER1_AMBIGUOUS[Cobitis_takatsuensis,Niwaella_delicata,Stolephorus_insularis]`
- **Tier 1 100% 物種**: Cobitis_takatsuensis, Niwaella_delicata, Stolephorus_insularis
- Top Tier 1 hits:
  - `Stolephorus_insularis` id=100.0%, acc=NC_042729
  - `Chirocentrus_dorab` id=95.3%, acc=PX904198
  - `Niwaella_delicata` id=100.0%, acc=NC_015307

### ambig_025|Stolephorus_chinensis_or_Stolephorus_insularis|top_reads=207|from=FS2/B21|country=泰國
- **物種對**: `Stolephorus_chinensis_or_Stolephorus_insularis`
- **最高 reads**: 207  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 8 hits  /  Tier 2: 42
- **結論**: `TIER1_SINGLE_SPECIES→Stolephorus_insularis`
- **Tier 1 100% 物種**: Stolephorus_insularis
- Top Tier 1 hits:
  - `Stolephorus_insularis` id=100.0%, acc=NC_042729
  - `Niwaella_delicata` id=95.9%, acc=NC_015307
  - `Cobitis_takatsuensis` id=95.9%, acc=NC_015306

### ambig_026|Jaydia_smithi_or_Jaydia_truncata|top_reads=246|from=FS1/A28|country=泰國
- **物種對**: `Jaydia_smithi_or_Jaydia_truncata`
- **最高 reads**: 246  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 5 hits  /  Tier 2: 45
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Jaydia_lineata` id=96.2%, acc=NC_041647
  - `Jaydia_lineata` id=96.2%, acc=MT363638
  - `Jaydia_lineata` id=95.6%, acc=MK537324

### ambig_027|Ostracion_meleagris_or_Ostracion_nasus|top_reads=135|from=FS1/A28|country=泰國
- **物種對**: `Ostracion_meleagris_or_Ostracion_nasus`
- **最高 reads**: 135  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 18 hits  /  Tier 2: 32
- **結論**: `NO_TIER1_100%`
- Top Tier 1 hits:
  - `Ostracion_meleagris` id=99.4%, acc=OP035246
  - `Ostracion_whitleyi` id=99.4%, acc=OP035189
  - `Ostracion_immaculatus` id=98.8%, acc=NC_009865

### ambig_028|Siganus_canaliculatus_or_Siganus_fuscescens|top_reads=35|from=FS1/A25|country=泰國
- **物種對**: `Siganus_canaliculatus_or_Siganus_fuscescens`
- **最高 reads**: 35  /  **國別**: 泰國
- **Tier 1 (mitogenome)**: 10 hits  /  Tier 2: 40
- **結論**: `TIER1_UNEXPECTED→Siganus_sutor`
- **Tier 1 100% 物種**: Siganus_sutor
- Top Tier 1 hits:
  - `Siganus_sutor` id=100.0%, acc=MG677546
  - `Siganus_fuscescens` id=99.3%, acc=NC_009572
  - `Siganus_canaliculatus` id=99.3%, acc=NC_024881

### ambig_029|Ambassidae_sp_or_Ambassis_gymnocephalus|top_reads=5|from=FS1/A12|country=越南
- **物種對**: `Ambassidae_sp_or_Ambassis_gymnocephalus`
- **最高 reads**: 5  /  **國別**: 越南
- **Tier 1 (mitogenome)**: 8 hits  /  Tier 2: 42
- **結論**: `TIER1_SINGLE_SPECIES→Ambassis_gymnocephalus`
- **Tier 1 100% 物種**: Ambassis_gymnocephalus
- Top Tier 1 hits:
  - `Ambassis_gymnocephalus` id=100.0%, acc=NC_033497
  - `Sillago_ingenuua` id=84.3%, acc=MF958503
  - `Sillago_ingenuua` id=84.3%, acc=MF958502

