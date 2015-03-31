/*
Navicat MySQL Data Transfer

Source Server         : 192.168.1.110
Source Server Version : 50537
Source Host           : 192.168.1.110:3306
Source Database       : server

Target Server Type    : MYSQL
Target Server Version : 50537
File Encoding         : 65001

Date: 2014-10-01 03:39:15
*/

SET FOREIGN_KEY_CHECKS=0;

-- ----------------------------
-- Table structure for ACCOUNT_CHAR_SHARE
-- ----------------------------
DROP TABLE IF EXISTS `ACCOUNT_CHAR_SHARE`;
CREATE TABLE `ACCOUNT_CHAR_SHARE` (
  `ID_ACCOUNT_OWNER` int(10) DEFAULT NULL,
  `ID_ACCOUNT_SHARED` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SHARE_DATE` date DEFAULT NULL,
  `SHARE_TIME` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`ID_ACCOUNT_SHARED`,`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for ACCOUNT_INFO
-- ----------------------------
DROP TABLE IF EXISTS `ACCOUNT_INFO`;
CREATE TABLE `ACCOUNT_INFO` (
  `ID_ACCOUNT` int(10) NOT NULL AUTO_INCREMENT,
  `NAME` varchar(30) DEFAULT NULL,
  `EMAIL` varchar(50) DEFAULT NULL,
  `PASSWORD` varchar(32) DEFAULT NULL,
  `SECRET_QUESTION` varchar(50) DEFAULT NULL,
  `ANSWER` varchar(50) DEFAULT NULL,
  `ACTIVATION_CODE` int(10) DEFAULT NULL,
  `STATUS` tinyint(4) DEFAULT NULL,
  `BAN_DETAIL` varchar(100) DEFAULT NULL,
  `CREATION_DATE` date DEFAULT NULL,
  `CREATION_TIME` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`ID_ACCOUNT`)
) ENGINE=InnoDB AUTO_INCREMENT=3 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for CODES
-- ----------------------------
DROP TABLE IF EXISTS `CODES`;
CREATE TABLE `CODES` (
  `DESCRIP` varchar(20) DEFAULT NULL,
  `CODE` smallint(6) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for CRITIC_EVENTS
-- ----------------------------
DROP TABLE IF EXISTS `CRITIC_EVENTS`;
CREATE TABLE `CRITIC_EVENTS` (
  `ID_EVENT` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `DESCRIP` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_EVENT`)
) ENGINE=InnoDB AUTO_INCREMENT=7 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for ERRORES
-- ----------------------------
DROP TABLE IF EXISTS `ERRORES`;
CREATE TABLE `ERRORES` (
  `ID_ERROR` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `DESCRIP` varchar(10000) DEFAULT NULL,
  PRIMARY KEY (`ID_ERROR`)
) ENGINE=InnoDB AUTO_INCREMENT=209 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_CODEX
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_CODEX`;
CREATE TABLE `GUILD_CODEX` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `CODEX_INDEX` tinyint(4) DEFAULT NULL,
  `CODEX` varchar(30) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_INFO
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_INFO`;
CREATE TABLE `GUILD_INFO` (
  `ID_GUILD` int(10) NOT NULL AUTO_INCREMENT,
  `NAME` varchar(30) DEFAULT NULL,
  `SPECIAL_NAME` varchar(30) DEFAULT NULL,
  `FOUNDER_ID` int(10) DEFAULT NULL,
  `LEADER_ID` int(10) DEFAULT NULL,
  `DESCRIPTION` varchar(100) DEFAULT NULL,
  `ANTIFACTIONS` tinyint(4) DEFAULT NULL,
  `ALIGNEMENT` tinyint(4) DEFAULT NULL,
  `NEWS` varchar(100) DEFAULT NULL,
  `CREATION_DATE` date DEFAULT NULL,
  `WEB` varchar(30) DEFAULT NULL,
  `ELECTIONS_OPENED` tinyint(4) DEFAULT NULL,
  `ELECTIONS_END_DATE` date DEFAULT NULL,
  `POINTS` int(10) DEFAULT NULL,
  `LEVEL` int(3) DEFAULT NULL,
  `APROVAL_POINTS` int(6) DEFAULT NULL,
  PRIMARY KEY (`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=3 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_MEMBER
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_MEMBER`;
CREATE TABLE `GUILD_MEMBER` (
  `ID_MEMBER` int(10) NOT NULL AUTO_INCREMENT,
  `ID_GUILD` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) DEFAULT NULL,
  PRIMARY KEY (`ID_MEMBER`,`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=3 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_PROPOSAL
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_PROPOSAL`;
CREATE TABLE `GUILD_PROPOSAL` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_GUILD_PROPOSAL` int(10) DEFAULT NULL,
  `PROPOSAL_DETAIL` varchar(100) DEFAULT NULL,
  `RELATION` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_RELATION
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_RELATION`;
CREATE TABLE `GUILD_RELATION` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_GUILD_RELATION` int(10) DEFAULT NULL,
  `RELATION` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_REQUEST
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_REQUEST`;
CREATE TABLE `GUILD_REQUEST` (
  `ID_REQUEST` int(10) NOT NULL AUTO_INCREMENT,
  `ID_GUILD` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) DEFAULT NULL,
  `REQUEST_DETAIL` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_REQUEST`,`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=4 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for GUILD_VOTATION
-- ----------------------------
DROP TABLE IF EXISTS `GUILD_VOTATION`;
CREATE TABLE `GUILD_VOTATION` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `ID_VOTED_USER` int(10) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for PUNISHMENT_TYPE
-- ----------------------------
DROP TABLE IF EXISTS `PUNISHMENT_TYPE`;
CREATE TABLE `PUNISHMENT_TYPE` (
  `ID` int(11) NOT NULL AUTO_INCREMENT,
  `DESCRIPTION` varchar(50) DEFAULT NULL,
  `BASE_TYPE` tinyint(6) DEFAULT NULL,
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=16 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for PUNISHMENT_TYPE_RULES
-- ----------------------------
DROP TABLE IF EXISTS `PUNISHMENT_TYPE_RULES`;
CREATE TABLE `PUNISHMENT_TYPE_RULES` (
  `ID` int(11) NOT NULL AUTO_INCREMENT,
  `ID_PUNISHMENT_TYPE` int(11) DEFAULT NULL,
  `PUNISHMENT_COUNT` smallint(6) NOT NULL COMMENT 'En este campo se guarda la cantidad de penas de un tipo determinado para que se aplique la regla.',
  `PUNISHMENT_SEVERITY` int(255) DEFAULT NULL COMMENT 'Cantidad de dias / horas que se aplican a esta pena',
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=9 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for STATICTICS
-- ----------------------------
DROP TABLE IF EXISTS `STATICTICS`;
CREATE TABLE `STATICTICS` (
  `ID_STATICTIC` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `DESCRIP` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_STATICTIC`)
) ENGINE=InnoDB AUTO_INCREMENT=215 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_ATTRIBUTES
-- ----------------------------
DROP TABLE IF EXISTS `USER_ATTRIBUTES`;
CREATE TABLE `USER_ATTRIBUTES` (
  `ID_USER` int(10) DEFAULT NULL,
  `STRENGHT` tinyint(4) DEFAULT NULL,
  `DEXERITY` tinyint(4) DEFAULT NULL,
  `INTELLIGENCE` tinyint(4) DEFAULT NULL,
  `CHARISM` tinyint(4) DEFAULT NULL,
  `HEALTH` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_BAN_DETAIL
-- ----------------------------
DROP TABLE IF EXISTS `USER_BAN_DETAIL`;
CREATE TABLE `USER_BAN_DETAIL` (
  `ID_BAN` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `BANED_BY` varchar(30) DEFAULT NULL,
  `DETAIL` varchar(50) DEFAULT NULL,
  PRIMARY KEY (`ID_BAN`)
) ENGINE=InnoDB AUTO_INCREMENT=22 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_BANK
-- ----------------------------
DROP TABLE IF EXISTS `USER_BANK`;
CREATE TABLE `USER_BANK` (
  `ID_USER` int(10) DEFAULT NULL,
  `SLOT` tinyint(4) DEFAULT NULL,
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_CONECTIONS
-- ----------------------------
DROP TABLE IF EXISTS `USER_CONECTIONS`;
CREATE TABLE `USER_CONECTIONS` (
  `ID_EVENT` int(20) NOT NULL AUTO_INCREMENT,
  `CONN_DATE` date DEFAULT NULL,
  `CONN_TIME` varchar(20) DEFAULT NULL,
  `USER_NAME` varchar(20) DEFAULT NULL,
  `USER_INDEX` int(5) DEFAULT NULL,
  `DESCRIP` varchar(50) DEFAULT NULL,
  `IP` varchar(15) DEFAULT NULL,
  PRIMARY KEY (`ID_EVENT`)
) ENGINE=InnoDB AUTO_INCREMENT=395 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_FACTION
-- ----------------------------
DROP TABLE IF EXISTS `USER_FACTION`;
CREATE TABLE `USER_FACTION` (
  `ID_USER` int(10) DEFAULT NULL,
  `ARMY` tinyint(4) DEFAULT NULL,
  `CHAOS` tinyint(4) DEFAULT NULL,
  `CITY_KILLED` mediumint(9) DEFAULT NULL,
  `CRI_KILLED` mediumint(9) DEFAULT NULL,
  `CHAOS_ARMOUR_GIVEN` tinyint(4) DEFAULT NULL,
  `ARMY_ARMOUR_GIVEN` tinyint(4) DEFAULT NULL,
  `CHAOS_EXP_GIVEN` tinyint(4) DEFAULT NULL,
  `ARMY_EXP_GIVEN` tinyint(4) DEFAULT NULL,
  `CHAOS_REWARD_GIVEN` tinyint(4) DEFAULT NULL,
  `ARMY_REWARD_GIVEN` tinyint(4) DEFAULT NULL,
  `NUM_SIGNS` tinyint(4) DEFAULT NULL,
  `SIGNING_LEVEL` tinyint(4) DEFAULT NULL,
  `SIGNING_DATE` varchar(30) DEFAULT NULL,
  `SIGNING_KILLED` mediumint(9) DEFAULT NULL,
  `NEXT_REWARD` int(11) DEFAULT NULL,
  `ROYAL_COUNCIL` tinyint(4) DEFAULT NULL,
  `CHAOS_COUNCIL` tinyint(4) DEFAULT NULL,
  `EXPELLER` varchar(20) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_FLAGS
-- ----------------------------
DROP TABLE IF EXISTS `USER_FLAGS`;
CREATE TABLE `USER_FLAGS` (
  `ID_USER` int(10) DEFAULT NULL,
  `MUERTO` tinyint(4) DEFAULT NULL,
  `ESCONDIDO` tinyint(4) DEFAULT NULL,
  `HAMBRE` tinyint(3) unsigned DEFAULT NULL,
  `SED` tinyint(3) unsigned DEFAULT NULL,
  `DESNUDO` tinyint(4) DEFAULT NULL,
  `BAN` tinyint(4) DEFAULT NULL,
  `NAVEGANDO` tinyint(4) DEFAULT NULL,
  `ENVENENADO` tinyint(4) DEFAULT NULL,
  `PARALIZADO` tinyint(4) DEFAULT NULL,
  `LAST_MAP` smallint(6) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_GUILD_PETITIONS_RECORD
-- ----------------------------
DROP TABLE IF EXISTS `USER_GUILD_PETITIONS_RECORD`;
CREATE TABLE `USER_GUILD_PETITIONS_RECORD` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `GUILD_ID` mediumint(9) NOT NULL DEFAULT '0',
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`GUILD_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_GUILD_RECORD
-- ----------------------------
DROP TABLE IF EXISTS `USER_GUILD_RECORD`;
CREATE TABLE `USER_GUILD_RECORD` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `GUILD_ID` mediumint(9) NOT NULL DEFAULT '0',
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`GUILD_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_INFO
-- ----------------------------
DROP TABLE IF EXISTS `USER_INFO`;
CREATE TABLE `USER_INFO` (
  `ID_USER` int(10) NOT NULL AUTO_INCREMENT,
  `NAME` varchar(30) DEFAULT NULL,
  `EMAIL` varchar(50) DEFAULT NULL,
  `PASSWORD` varchar(32) DEFAULT NULL,
  `GENDER` tinyint(4) DEFAULT NULL,
  `RACE` tinyint(4) DEFAULT NULL,
  `CLASS` tinyint(4) DEFAULT NULL,
  `HOME` tinyint(4) DEFAULT NULL,
  `DESCRIP` varchar(50) DEFAULT NULL,
  `PUNISHMENT` tinyint(4) DEFAULT NULL,
  `SKILLS_ASSIGNED` tinyint(4) DEFAULT NULL,
  `HEADING` tinyint(4) DEFAULT NULL,
  `HEAD` mediumint(9) DEFAULT NULL,
  `BODY` mediumint(9) DEFAULT NULL,
  `WEAPON_ANIM` mediumint(9) DEFAULT NULL,
  `SHIELD_ANIM` mediumint(9) DEFAULT NULL,
  `HELMET_ANIM` mediumint(9) DEFAULT NULL,
  `UP_TIME` int(11) DEFAULT NULL,
  `LAST_IP` varchar(20) DEFAULT NULL,
  `LAST_POS` varchar(11) DEFAULT NULL,
  `WEAPON_SLOT` tinyint(4) DEFAULT NULL,
  `ARMOUR_SLOT` tinyint(4) DEFAULT NULL,
  `HELMET_SLOT` tinyint(4) DEFAULT NULL,
  `SHIELD_SLOT` tinyint(4) DEFAULT NULL,
  `BOAT_SLOT` tinyint(4) DEFAULT NULL,
  `MUNITION_SLOT` tinyint(4) DEFAULT NULL,
  `SACKPACK_SLOT` tinyint(4) DEFAULT NULL,
  `RING_SLOT` tinyint(4) DEFAULT NULL,
  `GUILD_INDEX` mediumint(9) DEFAULT NULL,
  `REQUESTING_GUILD` mediumint(9) DEFAULT NULL,
  `GUILD_REJECT_DETAIL` varchar(100) DEFAULT NULL,
  `BANNED` tinyint(4) DEFAULT NULL,
  `LOGGED` tinyint(4) DEFAULT NULL,
  `TRAINNING_TIME` int(11) DEFAULT NULL,
  `ID_ACCOUNT` int(10) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB AUTO_INCREMENT=11 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_INVENTORY
-- ----------------------------
DROP TABLE IF EXISTS `USER_INVENTORY`;
CREATE TABLE `USER_INVENTORY` (
  `ID_USER` int(10) DEFAULT NULL,
  `SLOT` tinyint(4) DEFAULT NULL,
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  `EQUIPPED` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_MESSAGES
-- ----------------------------
DROP TABLE IF EXISTS `USER_MESSAGES`;
CREATE TABLE `USER_MESSAGES` (
  `ID_USER` int(10) DEFAULT NULL,
  `MSG_INDEX` smallint(6) DEFAULT NULL,
  `MESSAGE` varchar(100) DEFAULT NULL,
  `UNREAD` smallint(6) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_PETS
-- ----------------------------
DROP TABLE IF EXISTS `USER_PETS`;
CREATE TABLE `USER_PETS` (
  `ID_USER` int(10) DEFAULT NULL,
  `NUM_PET` tinyint(4) DEFAULT NULL,
  `NPC_INDEX` mediumint(9) DEFAULT NULL,
  `NPC_TYPE` mediumint(9) DEFAULT NULL,
  `NPC_LIFE` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_POLLS
-- ----------------------------
DROP TABLE IF EXISTS `USER_POLLS`;
CREATE TABLE `USER_POLLS` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `POLL_ID` mediumint(9) NOT NULL DEFAULT '0',
  `POLL_OPTION` tinyint(4) DEFAULT NULL,
  `EMAIL` varchar(50) DEFAULT NULL,
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`POLL_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_PUNISHMENT
-- ----------------------------
DROP TABLE IF EXISTS `USER_PUNISHMENT`;
CREATE TABLE `USER_PUNISHMENT` (
  `ID_PUNISHMENT` int(10) NOT NULL AUTO_INCREMENT,
  `ID_USER` int(10) DEFAULT NULL,
  `ID_PUNISHER` int(10) DEFAULT NULL,
  `ID_PUNISHMENT_TYPE` int(10) DEFAULT NULL,
  `EVENT_DATE` datetime DEFAULT NULL,
  `END_DATE` datetime DEFAULT NULL,
  `REASON` varchar(255) DEFAULT NULL,
  `ADMIN_NOTES` varchar(255) DEFAULT NULL,
  PRIMARY KEY (`ID_PUNISHMENT`)
) ENGINE=InnoDB AUTO_INCREMENT=18 DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_QUEST_INFO
-- ----------------------------
DROP TABLE IF EXISTS `USER_QUEST_INFO`;
CREATE TABLE `USER_QUEST_INFO` (
  `ID_USER` int(10) DEFAULT NULL,
  `SLOT` tinyint(4) DEFAULT NULL,
  `QUEST_ID` mediumint(9) DEFAULT NULL,
  `STAGE_ID` mediumint(9) DEFAULT NULL,
  `QUEST_TIME` mediumint(9) DEFAULT NULL,
  `STAGE_TIME` mediumint(9) DEFAULT NULL,
  `QUEST_TIME_LIMIT` mediumint(9) DEFAULT NULL,
  `STAGE_TIME_LIMIT` mediumint(9) DEFAULT NULL,
  `CITIZENS_KILLED` mediumint(9) DEFAULT NULL,
  `PKS_KILLED` mediumint(9) DEFAULT NULL,
  `ARMIES_KILLED` mediumint(9) DEFAULT NULL,
  `CHAOS_KILLED` mediumint(9) DEFAULT NULL,
  `NPC_KILLED1` mediumint(9) DEFAULT NULL,
  `NPC_KILLED2` mediumint(9) DEFAULT NULL,
  `NPC_KILLED3` mediumint(9) DEFAULT NULL,
  `NPC_KILLED4` mediumint(9) DEFAULT NULL,
  `NPC_KILLED5` mediumint(9) DEFAULT NULL,
  `DATE_TIME` varchar(30) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_QUEST_INVENTORY
-- ----------------------------
DROP TABLE IF EXISTS `USER_QUEST_INVENTORY`;
CREATE TABLE `USER_QUEST_INVENTORY` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_QUEST_RECORD
-- ----------------------------
DROP TABLE IF EXISTS `USER_QUEST_RECORD`;
CREATE TABLE `USER_QUEST_RECORD` (
  `ID_USER` int(10) DEFAULT NULL,
  `QUEST_ID` mediumint(9) DEFAULT NULL,
  `DATE_TIME` varchar(30) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_REPUTATION
-- ----------------------------
DROP TABLE IF EXISTS `USER_REPUTATION`;
CREATE TABLE `USER_REPUTATION` (
  `ID_USER` int(10) DEFAULT NULL,
  `ASSASIN` mediumint(9) DEFAULT NULL,
  `BANDIT` mediumint(9) DEFAULT NULL,
  `BOURGEOIS` mediumint(9) DEFAULT NULL,
  `THIEF` mediumint(9) DEFAULT NULL,
  `NOBLE` mediumint(9) DEFAULT NULL,
  `RABBLE` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_SKILLS
-- ----------------------------
DROP TABLE IF EXISTS `USER_SKILLS`;
CREATE TABLE `USER_SKILLS` (
  `ID_USER` int(10) DEFAULT NULL,
  `SKILL` tinyint(4) DEFAULT NULL,
  `AMOUNT` tinyint(4) DEFAULT NULL,
  `SKILL_EXP_NEXT_LEVEL` mediumint(9) DEFAULT NULL,
  `SKILL_EXP` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_SPELLS
-- ----------------------------
DROP TABLE IF EXISTS `USER_SPELLS`;
CREATE TABLE `USER_SPELLS` (
  `ID_USER` int(10) DEFAULT NULL,
  `SLOT` tinyint(4) DEFAULT NULL,
  `SPELL_INDEX` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Table structure for USER_STATS
-- ----------------------------
DROP TABLE IF EXISTS `USER_STATS`;
CREATE TABLE `USER_STATS` (
  `ID_USER` int(10) DEFAULT NULL,
  `ORO` int(11) DEFAULT NULL,
  `ORO_BANCO` int(11) DEFAULT NULL,
  `HP_MAX` smallint(6) DEFAULT NULL,
  `HP_MIN` smallint(6) DEFAULT NULL,
  `STAMINA_MAX` smallint(6) DEFAULT NULL,
  `STAMINA_MIN` smallint(6) DEFAULT NULL,
  `MANA_MAX` smallint(6) DEFAULT NULL,
  `MANA_MIN` smallint(6) DEFAULT NULL,
  `HIT_MAX` smallint(6) DEFAULT NULL,
  `HIT_MIN` smallint(6) DEFAULT NULL,
  `AGUA_MAX` smallint(6) DEFAULT NULL,
  `AGUA_MIN` smallint(6) DEFAULT NULL,
  `HAMBRE_MAX` smallint(6) DEFAULT NULL,
  `HAMBRE_MIN` smallint(6) DEFAULT NULL,
  `SKILLS` smallint(6) DEFAULT NULL,
  `EXP` int(11) DEFAULT NULL,
  `NIVEL` tinyint(4) DEFAULT NULL,
  `EXP_NEXT` int(11) DEFAULT NULL,
  `USERS_KILLED` mediumint(9) DEFAULT NULL,
  `NPCS_KILLED` mediumint(9) DEFAULT NULL,
  `PLAYER_POINTS` int(11) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

-- ----------------------------
-- Procedure structure for getAccountById
-- ----------------------------
DROP PROCEDURE IF EXISTS `getAccountById`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getAccountById`(account_id int)
BEGIN

	SELECT  ID_ACCOUNT,
					NAME,
					EMAIL,
					PASSWORD,
					SECRET_QUESTION,
					ANSWER,
					ACTIVATION_CODE,
					STATUS,
					BAN_DETAIL,
					CREATION_DATE
					/*LAST_IP,*/
					/*LAST_LOGIN_DATE*/
	FROM ACCOUNT_INFO 
	WHERE ID_ACCOUNT = account_id
	LIMIT 1;
	
END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getAccountByLogin
-- ----------------------------
DROP PROCEDURE IF EXISTS `getAccountByLogin`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getAccountByLogin`(username varchar(20),
 passwd varchar(32))
BEGIN

	DECLARE id int;
	set @id := 0;

	SELECT  @id := ID_ACCOUNT,
					ID_ACCOUNT,
					NAME,
					EMAIL,
					PASSWORD,
					SECRET_QUESTION,
					ANSWER,
					ACTIVATION_CODE,
					STATUS,
					BAN_DETAIL,
					CREATION_DATE
	FROM ACCOUNT_INFO 
	WHERE NAME = username 
		AND PASSWORD = passwd 
	LIMIT 1;
	

	SELECT  ID_USER,
					NAME,
					EMAIL,
					PASSWORD,
					GENDER,
					RACE,
					CLASS,
					HOME,
					DESCRIP,
					PUNISHMENT,
					SKILLS_ASSIGNED,
					HEADING,
					HEAD,
					BODY,
					WEAPON_ANIM,
					SHIELD_ANIM,
					HELMET_ANIM,
					UP_TIME,
					LAST_IP,
					LAST_POS,
					WEAPON_SLOT,
					ARMOUR_SLOT,
					HELMET_SLOT,
					SHIELD_SLOT,
					BOAT_SLOT,
					MUNITION_SLOT,
					SACKPACK_SLOT,
					RING_SLOT,
					GUILD_INDEX,
					REQUESTING_GUILD,
					GUILD_REJECT_DETAIL,
					BANNED,
					LOGGED,
					TRAINNING_TIME,
					ID_ACCOUNT
	FROM USER_INFO 
	WHERE ID_ACCOUNT = @id;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getAccountWithCharsById
-- ----------------------------
DROP PROCEDURE IF EXISTS `getAccountWithCharsById`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getAccountWithCharsById`(idaccount int)
BEGIN

	SELECT  ID_ACCOUNT,
					NAME,
					EMAIL,
					PASSWORD,
					SECRET_QUESTION,
					ANSWER,
					ACTIVATION_CODE,
					STATUS,
					BAN_DETAIL,
					CREATION_DATE
	FROM ACCOUNT_INFO 
	WHERE ID_ACCOUNT = idaccount LIMIT 1;
	
	SELECT  UI.ID_USER,
					UI.NAME,
					EMAIL,
					PASSWORD,
					GENDER,
					RACE,
					CLASS,
					HOME,
					DESCRIP,
					PUNISHMENT,
					SKILLS_ASSIGNED,
					HEADING,
					HEAD,
					BODY,
					WEAPON_ANIM,
					SHIELD_ANIM,
					HELMET_ANIM,
					UP_TIME,
					LAST_IP,
					LAST_POS,
					WEAPON_SLOT,
					ARMOUR_SLOT,
					HELMET_SLOT,
					SHIELD_SLOT,
					BOAT_SLOT,
					MUNITION_SLOT,
					SACKPACK_SLOT,
					RING_SLOT,
					GUILD_INDEX,
					REQUESTING_GUILD,
					GUILD_REJECT_DETAIL,
					BANNED,
					LOGGED,
					TRAINNING_TIME,
					ID_ACCOUNT,
					US.NIVEL AS LEVEL,
					GI.ID_GUILD,
					GI.`NAME` AS GUILD_NAME
	FROM USER_INFO UI
	INNER JOIN USER_STATS US
		ON UI.ID_USER = US.ID_USER
	LEFT JOIN GUILD_INFO GI
		ON GI.ID_GUILD = UI.GUILD_INDEX
	WHERE ID_ACCOUNT = idaccount;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getCharById
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharById`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharById`(charid int, accountid int)
BEGIN

	SELECT  UI.ID_USER,
			UI.NAME,
			UI.GENDER,
			UI.RACE,
			UI.CLASS,
			UI.HOME,
			UI.DESCRIP,
			UI.HEADING,
			UI.BODY,
			UI.WEAPON_ANIM,
			UI.SHIELD_ANIM,
			UI.HELMET_ANIM,
			UI.UP_TIME,
			UI.LAST_IP,
			UI.LAST_POS,
			UI.BANNED,
			UI.LOGGED,
			US.NIVEL,
			US.HP_MIN,
			US.HP_MAX,
			US.MANA_MIN,
			US.MANA_MAX,
			UA.STRENGHT,
			UA.DEXERITY as DEXTERITY,
			UA.INTELLIGENCE,
			UA.CHARISM,
			UA.HEALTH
	FROM USER_INFO  UI
	LEFT JOIN USER_STATS US
		ON UI.ID_USER = US.ID_USER
	LEFT JOIN USER_ATTRIBUTES UA
		ON UI.ID_USER = UA.ID_USER
	WHERE 	UI.ID_USER = charid 
		AND UI.ID_ACCOUNT = accountid 
	LIMIT 1;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getCharInventory
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharInventory`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharInventory`(charid int, accountid int)
BEGIN

	SELECT 	UI.ID_USER,
			UI.SLOT,
			UI.OBJ_INDEX,
			UI.AMOUNT,
			UI.EQUIPPED
	FROM USER_INVENTORY UI
	INNER JOIN USER_INFO  UINF
		ON UI.ID_USER = UINF.ID_USER
	WHERE UI.ID_USER = charid
		AND UINF.ID_ACCOUNT = accountid;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getCharPenalties
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharPenalties`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharPenalties`(charid int)
BEGIN

	SELECT 	ID_PUNISHMENT,
					ID_USER,
					EVENT_DATE,
					EVENT_TIME,
					PUNISHER_NAME,
					DESCRIP
	FROM USER_PUNISHMENT
	WHERE ID_USER = charid;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getCharsByAccount
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharsByAccount`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharsByAccount`(idaccount int)
BEGIN

	SELECT  UI.ID_USER,
			UI.NAME,
			UI.GENDER,
			UI.RACE,
			UI.CLASS,
			UI.HOME,
			UI.DESCRIP,
			UI.HEADING,
			UI.BODY,
			UI.WEAPON_ANIM,
			UI.SHIELD_ANIM,
			UI.HELMET_ANIM,
			UI.UP_TIME,
			UI.LAST_IP,
			UI.LAST_POS,
			UI.BANNED,
			UI.LOGGED,
			US.NIVEL,
			US.HP_MIN,
			US.HP_MAX,
			US.MANA_MIN,
			US.MANA_MAX,
			UA.STRENGHT,
			UA.DEXERITY as DEXTERITY,
			UA.INTELLIGENCE,
			UA.CHARISM,
			UA.HEALTH
	FROM user_info  UI
	LEFT JOIN user_stats US
		ON UI.ID_USER = US.ID_USER
	LEFT JOIN user_attributes UA
		ON UI.ID_USER = UA.ID_USER
	WHERE ID_ACCOUNT = idaccount;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for getCharSkills
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharSkills`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharSkills`(charid int)
BEGIN
	
	SELECT 	ID_USER,
					SKILL,
					AMOUNT,
					SKILL_EXP_NEXT_LEVEL,
					SKILL_EXP
	FROM USER_SKILLS 
	WHERE ID_USER = charid;

END
;;
DELIMITER ;

-- ----------------------------
-- Procedure structure for validateLogin
-- ----------------------------
DROP PROCEDURE IF EXISTS `validateLogin`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `validateLogin`(username varchar(20),
								 passwd varchar(32))
BEGIN
	
	SET @value = (SELECT  1 as Test
				FROM ACCOUNT_INFO 
				WHERE NAME = username 
					AND PASSWORD = passwd LIMIT 1);

	SELECT IFNULL(@value,0) AS valid;

END
;;
DELIMITER ;
