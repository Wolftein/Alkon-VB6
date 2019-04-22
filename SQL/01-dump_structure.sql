-- MySQL dump 10.13  Distrib 5.7.17, for Win64 (x86_64)
--
-- Host: localhost    Database: aoserver_dev
-- ------------------------------------------------------
-- Server version	8.0.1-dmr-log

/*!40101 SET @OLD_CHARACTER_SET_CLIENT=@@CHARACTER_SET_CLIENT */;
/*!40101 SET @OLD_CHARACTER_SET_RESULTS=@@CHARACTER_SET_RESULTS */;
/*!40101 SET @OLD_COLLATION_CONNECTION=@@COLLATION_CONNECTION */;
/*!40101 SET NAMES utf8mb4 */;
/*!40103 SET @OLD_TIME_ZONE=@@TIME_ZONE */;
/*!40103 SET TIME_ZONE='+00:00' */;
/*!40014 SET @OLD_UNIQUE_CHECKS=@@UNIQUE_CHECKS, UNIQUE_CHECKS=0 */;
/*!40014 SET @OLD_FOREIGN_KEY_CHECKS=@@FOREIGN_KEY_CHECKS, FOREIGN_KEY_CHECKS=0 */;
/*!40101 SET @OLD_SQL_MODE=@@SQL_MODE, SQL_MODE='NO_AUTO_VALUE_ON_ZERO' */;
/*!40111 SET @OLD_SQL_NOTES=@@SQL_NOTES, SQL_NOTES=0 */;

--
-- Table structure for table `account_bank`
--

DROP TABLE IF EXISTS `account_bank`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `account_bank` (
  `ID_ACCOUNT` int(10) NOT NULL DEFAULT '0',
  `PASSWORD` varchar(32) DEFAULT NULL,
  `ORO` int(11) DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_ACCOUNT`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `account_char_share`
--

DROP TABLE IF EXISTS `account_char_share`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `account_char_share` (
  `ID_ACCOUNT_OWNER` int(10) DEFAULT NULL,
  `ID_ACCOUNT_SHARED` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SHARE_DATE` date DEFAULT NULL,
  `SHARE_TIME` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`ID_ACCOUNT_SHARED`,`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `account_friends`
--

DROP TABLE IF EXISTS `account_friends`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `account_friends` (
  `ID_ACCOUNT` int(10) NOT NULL DEFAULT '0',
  `FRIEND_AMOUNT` tinyint(3) DEFAULT '0',
  `FRIEND_ID` int(10) NOT NULL DEFAULT '0',
  `FRIEND_NAME` varchar(30) DEFAULT NULL,
  `FRIEND_STATE` tinyint(1) DEFAULT '0',
  PRIMARY KEY (`ID_ACCOUNT`,`FRIEND_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `account_info`
--

DROP TABLE IF EXISTS `account_info`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `account_info` (
  `ID_ACCOUNT` int(10) NOT NULL AUTO_INCREMENT,
  `NAME` varchar(30) DEFAULT NULL,
  `EMAIL` varchar(50) DEFAULT NULL,
  `PASSWORD` varchar(32) DEFAULT NULL,
  `SECRET_QUESTION` varchar(50) DEFAULT NULL,
  `ANSWER` varchar(50) DEFAULT NULL,
  `ACTIVATION_CODE` varchar(32) DEFAULT NULL,
  `STATUS` tinyint(4) DEFAULT NULL,
  `BAN_DETAIL` varchar(100) DEFAULT NULL,
  `CREATION_DATE` date DEFAULT NULL,
  `CREATION_TIME` varchar(20) DEFAULT NULL,
  `PROFILE_NAME` varchar(30) DEFAULT NULL,
  `BANK_GOLD` bigint(20) DEFAULT '0',
  `BANK_PASSWORD` varchar(32) DEFAULT NULL,
  PRIMARY KEY (`ID_ACCOUNT`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `codes`
--

DROP TABLE IF EXISTS `codes`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `codes` (
  `DESCRIP` varchar(20) NOT NULL,
  `CODE` smallint(6) DEFAULT NULL,
  PRIMARY KEY (`DESCRIP`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `critic_events`
--

DROP TABLE IF EXISTS `critic_events`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `critic_events` (
  `ID_EVENT` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `DESCRIP` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_EVENT`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `errores`
--

DROP TABLE IF EXISTS `errores`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `errores` (
  `ID_ERROR` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `DESCRIP` varchar(10000) DEFAULT NULL,
  PRIMARY KEY (`ID_ERROR`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_codex`
--

DROP TABLE IF EXISTS `guild_codex`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_codex` (
  `ID_GUILD` int(10) NOT NULL DEFAULT '0',
  `CODEX_INDEX` tinyint(4) NOT NULL DEFAULT '0',
  `CODEX` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_GUILD`,`CODEX_INDEX`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_info`
--

DROP TABLE IF EXISTS `guild_info`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_info` (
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
  `GUILD_SIZE` smallint(3) DEFAULT '0',
  PRIMARY KEY (`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_member`
--

DROP TABLE IF EXISTS `guild_member`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_member` (
  `ID_MEMBER` int(10) NOT NULL AUTO_INCREMENT,
  `ID_GUILD` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) DEFAULT NULL,
  PRIMARY KEY (`ID_MEMBER`,`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_proposal`
--

DROP TABLE IF EXISTS `guild_proposal`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_proposal` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_GUILD_PROPOSAL` int(10) DEFAULT NULL,
  `PROPOSAL_DETAIL` varchar(100) DEFAULT NULL,
  `RELATION` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_relation`
--

DROP TABLE IF EXISTS `guild_relation`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_relation` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_GUILD_RELATION` int(10) DEFAULT NULL,
  `RELATION` tinyint(4) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_request`
--

DROP TABLE IF EXISTS `guild_request`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_request` (
  `ID_REQUEST` int(10) NOT NULL AUTO_INCREMENT,
  `ID_GUILD` int(10) NOT NULL DEFAULT '0',
  `ID_USER` int(10) DEFAULT NULL,
  `REQUEST_DETAIL` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_REQUEST`,`ID_GUILD`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `guild_votation`
--

DROP TABLE IF EXISTS `guild_votation`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `guild_votation` (
  `ID_GUILD` int(10) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `ID_VOTED_USER` int(10) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `nicknames_blacklist`
--

DROP TABLE IF EXISTS `nicknames_blacklist`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `nicknames_blacklist` (
  `NAME` varchar(30) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `passive_spells`
--

DROP TABLE IF EXISTS `passive_spells`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `passive_spells` (
  `ID_PASSIVE` int(11) NOT NULL,
  `DESC` varchar(45) DEFAULT NULL,
  PRIMARY KEY (`ID_PASSIVE`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `premium_emails`
--

DROP TABLE IF EXISTS `premium_emails`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `premium_emails` (
  `ID` int(10) NOT NULL AUTO_INCREMENT,
  `EMAIL` varchar(50) DEFAULT NULL,
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `punishment_basetype`
--

DROP TABLE IF EXISTS `punishment_basetype`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `punishment_basetype` (
  `ID` tinyint(4) NOT NULL AUTO_INCREMENT,
  `DESCRIPTION` varchar(50) DEFAULT NULL,
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `punishment_type`
--

DROP TABLE IF EXISTS `punishment_type`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `punishment_type` (
  `ID` int(11) NOT NULL AUTO_INCREMENT,
  `DESCRIPTION` varchar(50) DEFAULT NULL,
  `BASE_TYPE` tinyint(6) DEFAULT NULL,
  `ENABLED` bit(1) DEFAULT NULL,
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `punishment_type_rules`
--

DROP TABLE IF EXISTS `punishment_type_rules`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `punishment_type_rules` (
  `ID` int(11) NOT NULL AUTO_INCREMENT,
  `ID_PUNISHMENT_TYPE` int(11) DEFAULT NULL,
  `PUNISHMENT_COUNT` smallint(6) NOT NULL COMMENT 'En este campo se guarda la cantidad de penas de un tipo determinado para que se aplique la regla.',
  `PUNISHMENT_SEVERITY` int(255) DEFAULT NULL COMMENT 'Cantidad de dias / horas que se aplican a esta pena',
  `ADD_BAN` bit(1) DEFAULT b'0',
  `ADD_JAIL` bit(1) DEFAULT b'0',
  `NEXT_PUNISHMENT_ID` int(11) DEFAULT '-1',
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=85 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `statictics`
--

DROP TABLE IF EXISTS `statictics`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `statictics` (
  `ID_STATICTIC` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `DESCRIP` varchar(100) DEFAULT NULL,
  PRIMARY KEY (`ID_STATICTIC`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `store_items`
--

DROP TABLE IF EXISTS `store_items`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `store_items` (
  `ID` int(20) NOT NULL AUTO_INCREMENT,
  `ID_CHAR` int(20) NOT NULL,
  `ID_ITEM_WEBSITE` int(20) NOT NULL,
  `ITEM_NUMBER` varchar(45) NOT NULL,
  `ITEM_SLOT` varchar(45) NOT NULL,
  `AMOUNT` int(20) NOT NULL,
  `UNIT_PRICE` int(20) NOT NULL,
  `FROM_INVENTORY` bit(1) NOT NULL,
  PRIMARY KEY (`ID`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `temp_memory`
--

DROP TABLE IF EXISTS `temp_memory`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `temp_memory` (
  `slot` int(11) NOT NULL,
  PRIMARY KEY (`slot`)
) ENGINE=MEMORY DEFAULT CHARSET=latin1;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_attributes`
--

DROP TABLE IF EXISTS `user_attributes`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_attributes` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `STRENGHT` tinyint(4) DEFAULT NULL,
  `DEXERITY` tinyint(4) DEFAULT NULL,
  `INTELLIGENCE` tinyint(4) DEFAULT NULL,
  `CHARISM` tinyint(4) DEFAULT NULL,
  `HEALTH` tinyint(4) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_ban_detail`
--

DROP TABLE IF EXISTS `user_ban_detail`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_ban_detail` (
  `ID_BAN` int(10) NOT NULL AUTO_INCREMENT,
  `EVENT_DATE` date DEFAULT NULL,
  `EVENT_TIME` varchar(20) DEFAULT NULL,
  `ID_USER` int(10) DEFAULT NULL,
  `BANED_BY` varchar(30) DEFAULT NULL,
  `DETAIL` varchar(50) DEFAULT NULL,
  PRIMARY KEY (`ID_BAN`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_bank`
--

DROP TABLE IF EXISTS `user_bank`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_bank` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_conections`
--

DROP TABLE IF EXISTS `user_conections`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_conections` (
  `ID_EVENT` int(20) NOT NULL AUTO_INCREMENT,
  `CONN_DATE` date DEFAULT NULL,
  `CONN_TIME` varchar(20) DEFAULT NULL,
  `USER_NAME` varchar(30) DEFAULT NULL,
  `USER_INDEX` int(10) DEFAULT NULL,
  `DESCRIP` varchar(100) DEFAULT NULL,
  `IP` varchar(15) DEFAULT NULL,
  PRIMARY KEY (`ID_EVENT`),
  KEY `IND_USERID` (`USER_INDEX`),
  FULLTEXT KEY `IND_NAME` (`USER_NAME`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_faction`
--

DROP TABLE IF EXISTS `user_faction`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_faction` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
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
  `NUM_SIGNS` int(11) DEFAULT NULL,
  `SIGNING_LEVEL` tinyint(4) DEFAULT NULL,
  `SIGNING_DATE` varchar(30) DEFAULT NULL,
  `SIGNING_KILLED` mediumint(9) DEFAULT NULL,
  `NEXT_REWARD` int(11) DEFAULT NULL,
  `ROYAL_COUNCIL` tinyint(4) DEFAULT NULL,
  `CHAOS_COUNCIL` tinyint(4) DEFAULT NULL,
  `EXPELLER` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_flags`
--

DROP TABLE IF EXISTS `user_flags`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_flags` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `MUERTO` tinyint(4) DEFAULT NULL,
  `ESCONDIDO` tinyint(4) DEFAULT NULL,
  `HAMBRE` tinyint(3) unsigned DEFAULT NULL,
  `SED` tinyint(3) unsigned DEFAULT NULL,
  `DESNUDO` tinyint(4) DEFAULT NULL,
  `BAN` tinyint(4) DEFAULT NULL,
  `NAVEGANDO` tinyint(4) DEFAULT NULL,
  `ENVENENADO` tinyint(4) DEFAULT NULL,
  `PARALIZADO` tinyint(4) DEFAULT NULL,
  `LAST_MAP` smallint(6) DEFAULT NULL,
  `LAST_TAMED_PET` mediumint(9) DEFAULT '0',
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_guild_petitions_record`
--

DROP TABLE IF EXISTS `user_guild_petitions_record`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_guild_petitions_record` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `GUILD_ID` mediumint(9) NOT NULL DEFAULT '0',
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`GUILD_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_guild_record`
--

DROP TABLE IF EXISTS `user_guild_record`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_guild_record` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `GUILD_ID` mediumint(9) NOT NULL DEFAULT '0',
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`GUILD_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_info`
--

DROP TABLE IF EXISTS `user_info`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_info` (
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
  `ID_BAN_PUNISHMENT` int(11) DEFAULT NULL,
  `LOGGED` tinyint(4) DEFAULT NULL,
  `TRAINNING_TIME` int(11) DEFAULT NULL,
  `ID_ACCOUNT` int(10) DEFAULT NULL,
  `PRIVILEGE` tinyint(4) DEFAULT '0',
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_inventory`
--

DROP TABLE IF EXISTS `user_inventory`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_inventory` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  `EQUIPPED` tinyint(4) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_messages`
--

DROP TABLE IF EXISTS `user_messages`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_messages` (
  `ID_USER` int(10) DEFAULT NULL,
  `MSG_INDEX` smallint(6) DEFAULT NULL,
  `MESSAGE` varchar(100) DEFAULT NULL,
  `UNREAD` smallint(6) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_passive_spells`
--

DROP TABLE IF EXISTS `user_passive_spells`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_passive_spells` (
  `ID_USER` int(11) NOT NULL DEFAULT '0',
  `ID_PASSIVE` int(11) NOT NULL DEFAULT '0',
  `SLOT` int(11) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`ID_PASSIVE`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_pets`
--

DROP TABLE IF EXISTS `user_pets`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_pets` (
  `ID_USER` int(10) DEFAULT NULL,
  `NUM_PET` tinyint(4) DEFAULT NULL,
  `NPC_INDEX` mediumint(9) DEFAULT NULL,
  `NPC_TYPE` mediumint(9) DEFAULT NULL,
  `NPC_LIFE` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_polls`
--

DROP TABLE IF EXISTS `user_polls`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_polls` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `POLL_ID` mediumint(9) NOT NULL DEFAULT '0',
  `POLL_OPTION` tinyint(4) DEFAULT NULL,
  `EMAIL` varchar(50) DEFAULT NULL,
  `DATE_TIME` varchar(30) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`POLL_ID`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_punishment`
--

DROP TABLE IF EXISTS `user_punishment`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_punishment` (
  `ID_PUNISHMENT` int(10) NOT NULL AUTO_INCREMENT,
  `ID_USER` int(10) DEFAULT NULL,
  `ID_PUNISHER` int(10) DEFAULT NULL,
  `ID_PUNISHMENT_TYPE` int(10) DEFAULT NULL,
  `EVENT_DATE` datetime DEFAULT NULL,
  `END_DATE` datetime DEFAULT NULL,
  `REASON` varchar(255) DEFAULT NULL,
  `ADMIN_NOTES` varchar(255) DEFAULT NULL,
  PRIMARY KEY (`ID_PUNISHMENT`)
) ENGINE=InnoDB AUTO_INCREMENT=0 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_quest_info`
--

DROP TABLE IF EXISTS `user_quest_info`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_quest_info` (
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
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_quest_inventory`
--

DROP TABLE IF EXISTS `user_quest_inventory`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_quest_inventory` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `OBJ_INDEX` mediumint(9) DEFAULT NULL,
  `AMOUNT` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_quest_record`
--

DROP TABLE IF EXISTS `user_quest_record`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_quest_record` (
  `ID_USER` int(10) DEFAULT NULL,
  `QUEST_ID` mediumint(9) DEFAULT NULL,
  `DATE_TIME` varchar(30) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_reputation`
--

DROP TABLE IF EXISTS `user_reputation`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_reputation` (
  `ID_USER` int(10) DEFAULT NULL,
  `ASSASIN` mediumint(9) DEFAULT NULL,
  `BANDIT` mediumint(9) DEFAULT NULL,
  `BOURGEOIS` mediumint(9) DEFAULT NULL,
  `THIEF` mediumint(9) DEFAULT NULL,
  `NOBLE` mediumint(9) DEFAULT NULL,
  `RABBLE` mediumint(9) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_skills`
--

DROP TABLE IF EXISTS `user_skills`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_skills` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SKILL` tinyint(4) NOT NULL DEFAULT '0',
  `NATURAL_AMOUNT` tinyint(4) DEFAULT NULL,
  `ASSIGNED_AMOUNT` tinyint(4) DEFAULT NULL,
  `SKILL_EXP_NEXT_LEVEL` mediumint(9) DEFAULT NULL,
  `SKILL_EXP` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SKILL`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_spells`
--

DROP TABLE IF EXISTS `user_spells`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_spells` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
  `SLOT` tinyint(4) NOT NULL DEFAULT '0',
  `SPELL_INDEX` mediumint(9) DEFAULT NULL,
  PRIMARY KEY (`ID_USER`,`SLOT`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Table structure for table `user_stats`
--

DROP TABLE IF EXISTS `user_stats`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8mb4 */;
CREATE TABLE `user_stats` (
  `ID_USER` int(10) NOT NULL DEFAULT '0',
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
  `EXP` bigint(20) DEFAULT NULL,
  `NIVEL` tinyint(4) DEFAULT NULL,
  `EXP_NEXT` int(11) DEFAULT NULL,
  `USERS_KILLED` mediumint(9) DEFAULT NULL,
  `NPCS_KILLED` mediumint(9) DEFAULT NULL,
  `PLAYER_POINTS` int(11) DEFAULT NULL,
  `MASTERY_POINTS` int(11) DEFAULT '0',
  `DUELOS_GANADOS` mediumint(6) DEFAULT '0',
  `DUELOS_PERDIDOS` mediumint(6) DEFAULT '0',
  `ORO_DUELOS` int(11) DEFAULT '0',
  PRIMARY KEY (`ID_USER`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;
/*!40103 SET TIME_ZONE=@OLD_TIME_ZONE */;

/*!40101 SET SQL_MODE=@OLD_SQL_MODE */;
/*!40014 SET FOREIGN_KEY_CHECKS=@OLD_FOREIGN_KEY_CHECKS */;
/*!40014 SET UNIQUE_CHECKS=@OLD_UNIQUE_CHECKS */;
/*!40101 SET CHARACTER_SET_CLIENT=@OLD_CHARACTER_SET_CLIENT */;
/*!40101 SET CHARACTER_SET_RESULTS=@OLD_CHARACTER_SET_RESULTS */;
/*!40101 SET COLLATION_CONNECTION=@OLD_COLLATION_CONNECTION */;
/*!40111 SET SQL_NOTES=@OLD_SQL_NOTES */;

-- Dump completed on 2018-02-09 14:23:11
