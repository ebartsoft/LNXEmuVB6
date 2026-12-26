Attribute VB_Name = "modLnxBios"
Option Explicit
Option Base 0

' ============================================================================
' Module: modLnxBios
' Purpose: Embedded clean-room boot ROM and automatic boot ROM selection.
' Resolution order: explicit BootImage (caller), official Atari dump,
' Orion replacement, embedded clean ROM.
' ============================================================================

Private mCleanBios(0 To 511) As Byte
Private mCleanBiosReady      As Boolean

'================================================
' InitCleanBiosData
'================================================
Private Sub InitCleanBiosData()
    mCleanBios(0) = &H5A
    mCleanBios(1) = &HA0
    mCleanBios(2) = &H8
    mCleanBios(3) = &HA
    mCleanBios(4) = &HA2
    mCleanBios(5) = &H0
    mCleanBios(6) = &H90
    mCleanBios(7) = &H2
    mCleanBios(8) = &HA2
    mCleanBios(9) = &H2
    mCleanBios(10) = &H8E
    mCleanBios(11) = &H8B
    mCleanBios(12) = &HFD
    mCleanBios(13) = &HA2
    mCleanBios(14) = &H3
    mCleanBios(15) = &H8E
    mCleanBios(16) = &H87
    mCleanBios(17) = &HFD
    mCleanBios(18) = &HA2
    mCleanBios(19) = &H2
    mCleanBios(20) = &H8E
    mCleanBios(21) = &H87
    mCleanBios(22) = &HFD
    mCleanBios(23) = &H88
    mCleanBios(24) = &HD0
    mCleanBios(25) = &HE9
    mCleanBios(26) = &H7A
    mCleanBios(27) = &HA9
    mCleanBios(28) = &H0
    mCleanBios(29) = &H38
    mCleanBios(30) = &H60
    mCleanBios(31) = &H18
    mCleanBios(32) = &HA2
    mCleanBios(33) = &H32
    mCleanBios(34) = &H36
    mCleanBios(35) = &H11
    mCleanBios(36) = &HCA
    mCleanBios(37) = &H36
    mCleanBios(38) = &H11
    mCleanBios(39) = &HCA
    mCleanBios(40) = &H36
    mCleanBios(41) = &H11
    mCleanBios(42) = &HCA
    mCleanBios(43) = &H36
    mCleanBios(44) = &H11
    mCleanBios(45) = &HCA
    mCleanBios(46) = &H36
    mCleanBios(47) = &H11
    mCleanBios(48) = &HCA
    mCleanBios(49) = &H36
    mCleanBios(50) = &H11
    mCleanBios(51) = &HCA
    mCleanBios(52) = &H36
    mCleanBios(53) = &H11
    mCleanBios(54) = &HCA
    mCleanBios(55) = &H10
    mCleanBios(56) = &HF2
    mCleanBios(57) = &H4C
    mCleanBios(58) = &HFF
    mCleanBios(59) = &HFE
    mCleanBios(60) = &H0
    mCleanBios(61) = &H0
    mCleanBios(62) = &H0
    mCleanBios(63) = &H0
    mCleanBios(64) = &H0
    mCleanBios(65) = &H0
    mCleanBios(66) = &H0
    mCleanBios(67) = &H0
    mCleanBios(68) = &H0
    mCleanBios(69) = &H0
    mCleanBios(70) = &H0
    mCleanBios(71) = &H0
    mCleanBios(72) = &H0
    mCleanBios(73) = &H0
    mCleanBios(74) = &HAD
    mCleanBios(75) = &HB2
    mCleanBios(76) = &HFC
    mCleanBios(77) = &HC9
    mCleanBios(78) = &HFB
    mCleanBios(79) = &H90
    mCleanBios(80) = &H4A
    mCleanBios(81) = &H85
    mCleanBios(82) = &H7
    mCleanBios(83) = &HA2
    mCleanBios(84) = &H32
    mCleanBios(85) = &HAD
    mCleanBios(86) = &HB2
    mCleanBios(87) = &HFC
    mCleanBios(88) = &H95
    mCleanBios(89) = &H77
    mCleanBios(90) = &HCA
    mCleanBios(91) = &H10
    mCleanBios(92) = &HF8
    mCleanBios(93) = &HA9
    mCleanBios(94) = &H77
    mCleanBios(95) = &H85
    mCleanBios(96) = &H8
    mCleanBios(97) = &HA9
    mCleanBios(98) = &H0
    mCleanBios(99) = &H85
    mCleanBios(100) = &H9
    mCleanBios(101) = &H20
    mCleanBios(102) = &H9D
    mCleanBios(103) = &HFE
    mCleanBios(104) = &HA2
    mCleanBios(105) = &H32
    mCleanBios(106) = &HB5
    mCleanBios(107) = &H11
    mCleanBios(108) = &H95
    mCleanBios(109) = &H44
    mCleanBios(110) = &HCA
    mCleanBios(111) = &H10
    mCleanBios(112) = &HF9
    mCleanBios(113) = &HA9
    mCleanBios(114) = &H44
    mCleanBios(115) = &H85
    mCleanBios(116) = &H8
    mCleanBios(117) = &HA9
    mCleanBios(118) = &H0
    mCleanBios(119) = &H85
    mCleanBios(120) = &H9
    mCleanBios(121) = &H20
    mCleanBios(122) = &H9D
    mCleanBios(123) = &HFE
    mCleanBios(124) = &HA5
    mCleanBios(125) = &H2
    mCleanBios(126) = &HA2
    mCleanBios(127) = &H32
    mCleanBios(128) = &H18
    mCleanBios(129) = &H75
    mCleanBios(130) = &H11
    mCleanBios(131) = &H85
    mCleanBios(132) = &H2
    mCleanBios(133) = &H92
    mCleanBios(134) = &H5
    mCleanBios(135) = &HE6
    mCleanBios(136) = &H5
    mCleanBios(137) = &HCA
    mCleanBios(138) = &HD0
    mCleanBios(139) = &HF4
    mCleanBios(140) = &HE6
    mCleanBios(141) = &H7
    mCleanBios(142) = &HD0
    mCleanBios(143) = &HC3
    mCleanBios(144) = &HA0
    mCleanBios(145) = &H2
    mCleanBios(146) = &H8C
    mCleanBios(147) = &H8B
    mCleanBios(148) = &HFD
    mCleanBios(149) = &HA9
    mCleanBios(150) = &H0
    mCleanBios(151) = &HAA
    mCleanBios(152) = &H4C
    mCleanBios(153) = &H0
    mCleanBios(154) = &H2
    mCleanBios(155) = &H80
    mCleanBios(156) = &HFE
    mCleanBios(157) = &HA9
    mCleanBios(158) = &H0
    mCleanBios(159) = &HA2
    mCleanBios(160) = &H32
    mCleanBios(161) = &H95
    mCleanBios(162) = &H11
    mCleanBios(163) = &HCA
    mCleanBios(164) = &H10
    mCleanBios(165) = &HFB
    mCleanBios(166) = &HA0
    mCleanBios(167) = &H0
    mCleanBios(168) = &HB1
    mCleanBios(169) = &H8
    mCleanBios(170) = &H85
    mCleanBios(171) = &HA
    mCleanBios(172) = &HA2
    mCleanBios(173) = &H8
    mCleanBios(174) = &H86
    mCleanBios(175) = &HB
    mCleanBios(176) = &H6
    mCleanBios(177) = &HA
    mCleanBios(178) = &H8
    mCleanBios(179) = &H20
    mCleanBios(180) = &H1F
    mCleanBios(181) = &HFE
    mCleanBios(182) = &H28
    mCleanBios(183) = &H90
    mCleanBios(184) = &H3
    mCleanBios(185) = &H20
    mCleanBios(186) = &HC6
    mCleanBios(187) = &HFE
    mCleanBios(188) = &HC6
    mCleanBios(189) = &HB
    mCleanBios(190) = &HD0
    mCleanBios(191) = &HF0
    mCleanBios(192) = &HC8
    mCleanBios(193) = &HC0
    mCleanBios(194) = &H33
    mCleanBios(195) = &HD0
    mCleanBios(196) = &HE3
    mCleanBios(197) = &H60
    mCleanBios(198) = &H18
    mCleanBios(199) = &HA2
    mCleanBios(200) = &H32
    mCleanBios(201) = &HB5
    mCleanBios(202) = &H11
    mCleanBios(203) = &H75
    mCleanBios(204) = &H77
    mCleanBios(205) = &H95
    mCleanBios(206) = &H11
    mCleanBios(207) = &HCA
    mCleanBios(208) = &HB5
    mCleanBios(209) = &H11
    mCleanBios(210) = &H75
    mCleanBios(211) = &H77
    mCleanBios(212) = &H95
    mCleanBios(213) = &H11
    mCleanBios(214) = &HCA
    mCleanBios(215) = &HB5
    mCleanBios(216) = &H11
    mCleanBios(217) = &H75
    mCleanBios(218) = &H77
    mCleanBios(219) = &H95
    mCleanBios(220) = &H11
    mCleanBios(221) = &HCA
    mCleanBios(222) = &HB5
    mCleanBios(223) = &H11
    mCleanBios(224) = &H75
    mCleanBios(225) = &H77
    mCleanBios(226) = &H95
    mCleanBios(227) = &H11
    mCleanBios(228) = &HCA
    mCleanBios(229) = &HB5
    mCleanBios(230) = &H11
    mCleanBios(231) = &H75
    mCleanBios(232) = &H77
    mCleanBios(233) = &H95
    mCleanBios(234) = &H11
    mCleanBios(235) = &HCA
    mCleanBios(236) = &HB5
    mCleanBios(237) = &H11
    mCleanBios(238) = &H75
    mCleanBios(239) = &H77
    mCleanBios(240) = &H95
    mCleanBios(241) = &H11
    mCleanBios(242) = &HCA
    mCleanBios(243) = &HB5
    mCleanBios(244) = &H11
    mCleanBios(245) = &H75
    mCleanBios(246) = &H77
    mCleanBios(247) = &H95
    mCleanBios(248) = &H11
    mCleanBios(249) = &HCA
    mCleanBios(250) = &H10
    mCleanBios(251) = &HE2
    mCleanBios(252) = &H4C
    mCleanBios(253) = &HFF
    mCleanBios(254) = &HFE
    mCleanBios(255) = &HA2
    mCleanBios(256) = &H0
    mCleanBios(257) = &HB5
    mCleanBios(258) = &H11
    mCleanBios(259) = &HDD
    mCleanBios(260) = &H4D
    mCleanBios(261) = &HFF
    mCleanBios(262) = &HD0
    mCleanBios(263) = &H5
    mCleanBios(264) = &HE8
    mCleanBios(265) = &HE0
    mCleanBios(266) = &H33
    mCleanBios(267) = &HD0
    mCleanBios(268) = &HF4
    mCleanBios(269) = &H90
    mCleanBios(270) = &H3D
    mCleanBios(271) = &H38
    mCleanBios(272) = &HA2
    mCleanBios(273) = &H32
    mCleanBios(274) = &HB5
    mCleanBios(275) = &H11
    mCleanBios(276) = &HFD
    mCleanBios(277) = &H4D
    mCleanBios(278) = &HFF
    mCleanBios(279) = &H95
    mCleanBios(280) = &H11
    mCleanBios(281) = &HCA
    mCleanBios(282) = &HB5
    mCleanBios(283) = &H11
    mCleanBios(284) = &HFD
    mCleanBios(285) = &H4D
    mCleanBios(286) = &HFF
    mCleanBios(287) = &H95
    mCleanBios(288) = &H11
    mCleanBios(289) = &HCA
    mCleanBios(290) = &HB5
    mCleanBios(291) = &H11
    mCleanBios(292) = &HFD
    mCleanBios(293) = &H4D
    mCleanBios(294) = &HFF
    mCleanBios(295) = &H95
    mCleanBios(296) = &H11
    mCleanBios(297) = &HCA
    mCleanBios(298) = &HB5
    mCleanBios(299) = &H11
    mCleanBios(300) = &HFD
    mCleanBios(301) = &H4D
    mCleanBios(302) = &HFF
    mCleanBios(303) = &H95
    mCleanBios(304) = &H11
    mCleanBios(305) = &HCA
    mCleanBios(306) = &HB5
    mCleanBios(307) = &H11
    mCleanBios(308) = &HFD
    mCleanBios(309) = &H4D
    mCleanBios(310) = &HFF
    mCleanBios(311) = &H95
    mCleanBios(312) = &H11
    mCleanBios(313) = &HCA
    mCleanBios(314) = &HB5
    mCleanBios(315) = &H11
    mCleanBios(316) = &HFD
    mCleanBios(317) = &H4D
    mCleanBios(318) = &HFF
    mCleanBios(319) = &H95
    mCleanBios(320) = &H11
    mCleanBios(321) = &HCA
    mCleanBios(322) = &HB5
    mCleanBios(323) = &H11
    mCleanBios(324) = &HFD
    mCleanBios(325) = &H4D
    mCleanBios(326) = &HFF
    mCleanBios(327) = &H95
    mCleanBios(328) = &H11
    mCleanBios(329) = &HCA
    mCleanBios(330) = &H10
    mCleanBios(331) = &HDE
    mCleanBios(332) = &H60
    mCleanBios(333) = &H35
    mCleanBios(334) = &HB5
    mCleanBios(335) = &HA3
    mCleanBios(336) = &H94
    mCleanBios(337) = &H28
    mCleanBios(338) = &H6
    mCleanBios(339) = &HD8
    mCleanBios(340) = &HA2
    mCleanBios(341) = &H26
    mCleanBios(342) = &H95
    mCleanBios(343) = &HD7
    mCleanBios(344) = &H71
    mCleanBios(345) = &HB2
    mCleanBios(346) = &H3C
    mCleanBios(347) = &HFD
    mCleanBios(348) = &H56
    mCleanBios(349) = &H1C
    mCleanBios(350) = &H4A
    mCleanBios(351) = &H19
    mCleanBios(352) = &HB6
    mCleanBios(353) = &HA3
    mCleanBios(354) = &HB0
    mCleanBios(355) = &H26
    mCleanBios(356) = &H0
    mCleanBios(357) = &H36
    mCleanBios(358) = &H5A
    mCleanBios(359) = &H30
    mCleanBios(360) = &H6E
    mCleanBios(361) = &H3C
    mCleanBios(362) = &H4D
    mCleanBios(363) = &H63
    mCleanBios(364) = &H38
    mCleanBios(365) = &H1B
    mCleanBios(366) = &HD4
    mCleanBios(367) = &H1C
    mCleanBios(368) = &H13
    mCleanBios(369) = &H64
    mCleanBios(370) = &H89
    mCleanBios(371) = &H36
    mCleanBios(372) = &H4C
    mCleanBios(373) = &HF2
    mCleanBios(374) = &HBA
    mCleanBios(375) = &H2A
    mCleanBios(376) = &H58
    mCleanBios(377) = &HF4
    mCleanBios(378) = &HFE
    mCleanBios(379) = &HE1
    mCleanBios(380) = &HFD
    mCleanBios(381) = &HAC
    mCleanBios(382) = &H7E
    mCleanBios(383) = &H79
    mCleanBios(384) = &HD8
    mCleanBios(385) = &HA2
    mCleanBios(386) = &HFF
    mCleanBios(387) = &H9A
    mCleanBios(388) = &HA0
    mCleanBios(389) = &H2
    mCleanBios(390) = &H8C
    mCleanBios(391) = &H8B
    mCleanBios(392) = &HFD
    mCleanBios(393) = &HC8
    mCleanBios(394) = &H8C
    mCleanBios(395) = &H8A
    mCleanBios(396) = &HFD
    mCleanBios(397) = &H8C
    mCleanBios(398) = &HF9
    mCleanBios(399) = &HFF
    mCleanBios(400) = &HA9
    mCleanBios(401) = &H0
    mCleanBios(402) = &H85
    mCleanBios(403) = &H0
    mCleanBios(404) = &H85
    mCleanBios(405) = &H1
    mCleanBios(406) = &HA0
    mCleanBios(407) = &H0
    mCleanBios(408) = &HA2
    mCleanBios(409) = &H0
    mCleanBios(410) = &H91
    mCleanBios(411) = &H0
    mCleanBios(412) = &HC8
    mCleanBios(413) = &HD0
    mCleanBios(414) = &HFB
    mCleanBios(415) = &HE6
    mCleanBios(416) = &H1
    mCleanBios(417) = &HE8
    mCleanBios(418) = &HD0
    mCleanBios(419) = &HF6
    mCleanBios(420) = &HA9
    mCleanBios(421) = &H9E
    mCleanBios(422) = &H8D
    mCleanBios(423) = &H0
    mCleanBios(424) = &HFD
    mCleanBios(425) = &HA9
    mCleanBios(426) = &H18
    mCleanBios(427) = &H8D
    mCleanBios(428) = &H1
    mCleanBios(429) = &HFD
    mCleanBios(430) = &HA9
    mCleanBios(431) = &H68
    mCleanBios(432) = &H8D
    mCleanBios(433) = &H8
    mCleanBios(434) = &HFD
    mCleanBios(435) = &HA9
    mCleanBios(436) = &H1F
    mCleanBios(437) = &H8D
    mCleanBios(438) = &H9
    mCleanBios(439) = &HFD
    mCleanBios(440) = &HA9
    mCleanBios(441) = &H29
    mCleanBios(442) = &H8D
    mCleanBios(443) = &H93
    mCleanBios(444) = &HFD
    mCleanBios(445) = &HA9
    mCleanBios(446) = &H0
    mCleanBios(447) = &H8D
    mCleanBios(448) = &HA0
    mCleanBios(449) = &HFD
    mCleanBios(450) = &H8D
    mCleanBios(451) = &H94
    mCleanBios(452) = &HFD
    mCleanBios(453) = &H8D
    mCleanBios(454) = &HB0
    mCleanBios(455) = &HFD
    mCleanBios(456) = &HA9
    mCleanBios(457) = &H20
    mCleanBios(458) = &H8D
    mCleanBios(459) = &H95
    mCleanBios(460) = &HFD
    mCleanBios(461) = &HA9
    mCleanBios(462) = &HD
    mCleanBios(463) = &H8D
    mCleanBios(464) = &H92
    mCleanBios(465) = &HFD
    mCleanBios(466) = &HA9
    mCleanBios(467) = &HE
    mCleanBios(468) = &H8D
    mCleanBios(469) = &HAF
    mCleanBios(470) = &HFD
    mCleanBios(471) = &HA9
    mCleanBios(472) = &H3E
    mCleanBios(473) = &H8D
    mCleanBios(474) = &HBF
    mCleanBios(475) = &HFD
    mCleanBios(476) = &H9C
    mCleanBios(477) = &H90
    mCleanBios(478) = &HFD
    mCleanBios(479) = &HA9
    mCleanBios(480) = &H0
    mCleanBios(481) = &H20
    mCleanBios(482) = &H0
    mCleanBios(483) = &HFE
    mCleanBios(484) = &HA9
    mCleanBios(485) = &H0
    mCleanBios(486) = &H85
    mCleanBios(487) = &H5
    mCleanBios(488) = &H85
    mCleanBios(489) = &H2
    mCleanBios(490) = &HA9
    mCleanBios(491) = &H2
    mCleanBios(492) = &H85
    mCleanBios(493) = &H6
    mCleanBios(494) = &H4C
    mCleanBios(495) = &H4A
    mCleanBios(496) = &HFE
    mCleanBios(497) = &H40
    mCleanBios(498) = &H0
    mCleanBios(499) = &H0
    mCleanBios(500) = &H0
    mCleanBios(501) = &H0
    mCleanBios(502) = &H0
    mCleanBios(503) = &H0
    mCleanBios(504) = &H0
    mCleanBios(505) = &H0
    mCleanBios(506) = &HF1
    mCleanBios(507) = &HFF
    mCleanBios(508) = &H80
    mCleanBios(509) = &HFF
    mCleanBios(510) = &HF1
    mCleanBios(511) = &HFF
    mCleanBiosReady = True
End Sub

'================================================
' Bios_GetEmbeddedCleanPtr
'================================================
Public Function Bios_GetEmbeddedCleanPtr() As Long
    If Not mCleanBiosReady Then InitCleanBiosData
    Bios_GetEmbeddedCleanPtr = VarPtr(mCleanBios(0))
End Function

'================================================
' Bios_JoinPath
'================================================
Public Function Bios_JoinPath(ByVal sBaseDir As String, ByVal sRel As String) As String
    If Len(sBaseDir) = 0 Then
        Bios_JoinPath = sRel
    ElseIf Right$(sBaseDir, 1) = "\" Then
        Bios_JoinPath = sBaseDir & sRel
    Else
        Bios_JoinPath = sBaseDir & "\" & sRel
    End If
End Function

'================================================
' Bios_LoadAutomatic
' Automatic order: official Atari dump, Orion, embedded clean BIOS.
' File candidates must be exactly 512 bytes and match their known CRC32.
'================================================
Public Function Bios_LoadAutomatic(ByVal sBaseDir As String, ByRef sLoadedPath As String, ByRef sErr As String) As Boolean
    Dim p As String
    sErr = ""
    sLoadedPath = ""
    p = Bios_JoinPath(sBaseDir, "bios\lynxboot.img")
    If Util_FileExists(p) Then
        If Bus_LoadBiosExpected(p, BIOS_CRC32, sErr) Then
            sLoadedPath = p
            gLoadedBiosPath = p
            Bios_LoadAutomatic = True
            Exit Function
        End If
    End If
    p = Bios_JoinPath(sBaseDir, "bios\lynxboot-orion.img")
    If Util_FileExists(p) Then
        If Bus_LoadBiosExpected(p, BIOS_ORION_CRC32, sErr) Then
            sLoadedPath = p
            gLoadedBiosPath = p
            Bios_LoadAutomatic = True
            Exit Function
        End If
    End If
    If Bus_LoadEmbeddedCleanBios(sErr) Then
        sLoadedPath = "(embedded clean BIOS)"
        gLoadedBiosPath = sLoadedPath
        sErr = ""
        Bios_LoadAutomatic = True
    End If
End Function

'================================================
' Bios_LoadSelected
' Explicit /bios path wins; an empty path uses the automatic fallback order.
'================================================
Public Function Bios_LoadSelected(ByVal sExplicitPath As String, ByVal sBaseDir As String, ByRef sErr As String) As Boolean
    Dim sLoaded As String
    If Len(sExplicitPath) > 0 Then
        If Emu_LoadBios(sExplicitPath) Then
            sErr = ""
            Bios_LoadSelected = True
        Else
            sErr = gLastError
        End If
        Exit Function
    End If
    Bios_LoadSelected = Bios_LoadAutomatic(sBaseDir, sLoaded, sErr)
End Function
