/*
Navicat MySQL Data Transfer

Source Server         : 192.168.1.110
Source Server Version : 50537
Source Host           : 192.168.1.110:3306
Source Database       : server

Target Server Type    : MYSQL
Target Server Version : 50537
File Encoding         : 65001

Date: 2014-10-07 21:05:31
*/

SET FOREIGN_KEY_CHECKS=0;

-- ----------------------------
-- Table structure for PUNISHMENT_BASETYPE
-- ----------------------------
DROP TABLE IF EXISTS `PUNISHMENT_BASETYPE`;
CREATE TABLE `PUNISHMENT_BASETYPE` (
  `ID` tinyint(4) DEFAULT NULL,
  `DESCRIPTION` varchar(50) DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;
