DELIMITER $$
CREATE OR REPLACE PROCEDURE `sp_LoadChar`(in userID int)
MainLabel:BEGIN

    DECLARE IsBanned INT(11);

		-- User Info (joinable) tables
		-- USER_INFO / USER_STATS / USER_FLAGS 
		-- USER_ATTRIBUTES / USER_FACTION / USER_REPUTATION¨
	SELECT
		 @IsBanned := UINF.ID_BAN_PUNISHMENT,
		UINF.ID_USER,
		UINF.NAME,
		UINF.GENDER,
		UINF.RACE,
		UINF.CLASS,
		UINF.HOME,
		UINF.DESCRIP,
		UINF.PUNISHMENT,
		UINF.HEADING,
		UINF.HEAD,
		UINF.BODY,
		UINF.WEAPON_ANIM,
		UINF.SHIELD_ANIM,
		UINF.HELMET_ANIM,
		UINF.UP_TIME,
		UINF.LAST_POS,
		UINF.WEAPON_SLOT,
		UINF.ARMOUR_SLOT,
		UINF.HELMET_SLOT,
		UINF.SHIELD_SLOT,
		UINF.BOAT_SLOT,
		UINF.MUNITION_SLOT,
		UINF.SACKPACK_SLOT,
		UINF.RING_SLOT,
		UINF.TRAINNING_TIME,
		USTAT.ORO,
		USTAT.ORO_BANCO,
		USTAT.HP_MAX,
		USTAT.HP_MIN,
		USTAT.STAMINA_MAX,
		USTAT.STAMINA_MIN,
		USTAT.MANA_MAX,
		USTAT.MANA_MIN,
		USTAT.HIT_MAX,
		USTAT.HIT_MIN,
		USTAT.AGUA_MAX,
		USTAT.AGUA_MIN,
		USTAT.HAMBRE_MAX,
		USTAT.HAMBRE_MIN,
		USTAT.SKILLS,
		USTAT.EXP,
		USTAT.NIVEL,
		USTAT.EXP_NEXT,
		USTAT.USERS_KILLED,
		USTAT.NPCS_KILLED,
		USTAT.MASTERY_POINTS,
		USTAT.DUELOS_GANADOS,
		USTAT.DUELOS_PERDIDOS,
		USTAT.ORO_DUELOS,
		UINF.GUILD_INDEX,
		UINF.REQUESTING_GUILD,
		IFNULL(UINF.GUILD_REJECT_DETAIL, '') AS GUILD_REJECT_DETAIL,
		UFLAG.MUERTO,
		UFLAG.ESCONDIDO,
		UFLAG.HAMBRE,
		UFLAG.SED,
		UFLAG.DESNUDO,
		UFLAG.BAN,
		UFLAG.NAVEGANDO,
		UFLAG.ENVENENADO,
		UFLAG.PARALIZADO,
		UFLAG.LAST_MAP,
		UFLAG.LAST_TAMED_PET,
		UATTR.STRENGHT,
		UATTR.DEXERITY,
		UATTR.INTELLIGENCE,
		UATTR.CHARISM,
		UATTR.HEALTH,
		UREP.ASSASIN,
		UREP.BANDIT,
		UREP.BOURGEOIS,
		UREP.THIEF,
		UREP.NOBLE,
		UREP.RABBLE,
		UFACT.ARMY,
		UFACT.CHAOS,
		UFACT.CITY_KILLED,
		UFACT.CRI_KILLED,
		UFACT.CHAOS_ARMOUR_GIVEN,
		UFACT.ARMY_ARMOUR_GIVEN,
		UFACT.CHAOS_EXP_GIVEN,
		UFACT.ARMY_EXP_GIVEN,
		UFACT.CHAOS_REWARD_GIVEN,
		UFACT.ARMY_REWARD_GIVEN,
		UFACT.NUM_SIGNS,
		UFACT.SIGNING_LEVEL,
		UFACT.SIGNING_DATE,
		UFACT.SIGNING_KILLED,
		UFACT.NEXT_REWARD,
		UFACT.ROYAL_COUNCIL,
		UFACT.CHAOS_COUNCIL,
		UINF.ID_BAN_PUNISHMENT,
		IFNULL(USPUNISHER.NAME, '') AS PUNISHED_BY,
		IFNULL(PUNTYP.Description, '') AS PUNISHMENT_REASON,
		IFNULL(UPUNI.END_DATE, '2025-12-30 00:00:00') AS PUNISHMENT_END_DATE
	FROM
		USER_INFO UINF
			INNER JOIN USER_STATS USTAT
				ON UINF.ID_USER = USTAT.ID_USER
			INNER JOIN USER_FLAGS UFLAG
				ON UINF.ID_USER = UFLAG.ID_USER
			INNER JOIN USER_ATTRIBUTES UATTR
				ON UINF.ID_USER = UATTR.ID_USER
			INNER JOIN USER_REPUTATION UREP
				ON UINF.ID_USER = UREP.ID_USER
			INNER JOIN USER_FACTION UFACT
				ON UINF.ID_USER = UFACT.ID_USER
			LEFT JOIN USER_PUNISHMENT UPUNI
				ON UINF.ID_BAN_PUNISHMENT = UPUNI.ID_PUNISHMENT
			LEFT JOIN PUNISHMENT_TYPE PUNTYP
				ON UPUNI.ID_PUNISHMENT_TYPE = PUNTYP.ID
			LEFT JOIN USER_INFO USPUNISHER
				ON USPUNISHER.ID_USER = UPUNI.ID_PUNISHER
	WHERE
		UINF.ID_USER = userID;

	-- If the user is banned, we just return as we don't need the rest of the tables.
	IF @IsBanned > 0 THEN
		LEAVE MainLabel;
	END IF;

	-- User Inventory
	SELECT
		SLOT,
		OBJ_INDEX,
		AMOUNT,
		EQUIPPED
	FROM
		USER_INVENTORY
	WHERE ID_USER = userID;

	-- User Bank
	SELECT
		SLOT, OBJ_INDEX, AMOUNT
	FROM
		USER_BANK
	WHERE
		ID_USER = userID;

	-- User Spells
	SELECT
		SLOT, SPELL_INDEX
	FROM
		USER_SPELLS
	WHERE
		ID_USER = userID;

	-- User Skills
	SELECT
		SKILL,
		NATURAL_AMOUNT,
		ASSIGNED_AMOUNT,
		SKILL_EXP_NEXT_LEVEL,
		SKILL_EXP
	FROM
		USER_SKILLS
	WHERE
		ID_USER = userID;

	-- User Pets
	SELECT
		NUM_PET, NPC_INDEX, NPC_TYPE, NPC_LIFE
	FROM
		USER_PETS
	WHERE
		ID_USER = userID;

	-- Passive Skills
	SELECT
		ID_PASSIVE, SLOT
	FROM
		USER_PASSIVE_SPELLS
	WHERE
		ID_USER = userID;

	-- User Quest
	SELECT SLOT,
			QUEST_ID,
			STAGE_ID,
			QUEST_TIME,
			STAGE_TIME,
			QUEST_TIME_LIMIT,
			STAGE_TIME_LIMIT,
			CITIZENS_KILLED,
			PKS_KILLED,
			ARMIES_KILLED,
			CHAOS_KILLED,
			NPC_KILLED1,
			NPC_KILLED2,
			NPC_KILLED3,
			NPC_KILLED4,
			NPC_KILLED5,
			EVENT_DATE
	FROM USER_QUEST_INFO
	WHERE ID_USER = userID;

	-- User Quest Inventory
	SELECT
		  SLOT,
		  OBJ_INDEX,
		  AMOUNT
	FROM USER_QUEST_INVENTORY
	  WHERE ID_USER = userID;

	-- User Quest Stages
	  SELECT
		  QUEST_ID
	  FROM
		  USER_QUEST_RECORD
	  WHERE ID_USER = UserID;
		
	END$$

	DELIMITER ;


	DELIMITER $$
	CREATE OR REPLACE PROCEDURE `sp_DeleteChar` (in userID int)
	BEGIN
		-- IglorioN: Stored procedure to delete all character info in database
		
		DELETE FROM account_char_share
	WHERE 
		ID_USER = userID;
		
		DELETE FROM guild_member 
	WHERE
		ID_USER = userID;
		
		DELETE FROM guild_request 
	WHERE
		ID_USER = userID;
		
		DELETE FROM guild_votation 
	WHERE
		ID_USER = userID;
		
		DELETE FROM statictics 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_attributes 
	WHERE
		ID_USER = userID;
		
		
		DELETE FROM user_bank 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_ban_detail 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_faction 
	WHERE
		ID_USER = userID;
		
		DELETE FROM USER_FLAGS 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_guild_petitions_record 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_guild_record 
	WHERE
		ID_USER = userID;  
		
		DELETE FROM user_info 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_inventory 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_messages 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_pets 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_polls 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_punishment 
	WHERE
		ID_USER = userID;
		
		
		DELETE FROM user_quest_info 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_quest_inventory 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_quest_record 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_reputation 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_skills 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_spells 
	WHERE
		ID_USER = userID;
		
		DELETE FROM user_stats 
	WHERE
		ID_USER = userID;      
		
END$$

DELIMITER ;


DELIMITER $$
	CREATE OR REPLACE PROCEDURE sp_SetCharacterLoggedIn(IN userID int, IN userIP varchar(15), IN isConnectionEvent boolean, IN currentConnectionEventId int)
	BEGIN

		-- Set's the user as connected or disconnected

		IF isConnectionEvent = true THEN
			UPDATE USER_INFO
			SET LOGGED = 1
			WHERE ID_USER = userID;

			INSERT INTO user_connections (CONNECTION_DATE, ID_USER, IP)
			VALUES (NOW(), userID, userIP);

			SELECT LAST_INSERT_ID() as ID_EVENT;
		ELSE

			UPDATE user_info
			SET LOGGED = 0
			WHERE ID_USER = userID;

			if (currentConnectionEventId != 0) THEN
				UPDATE user_connections
				SET DISCONNECTION_DATE = NOW()
				WHERE ID_EVENT = currentConnectionEventId;
			END IF;

			SELECT currentConnectionEventId as ID_EVENT;

		END IF;


	END $$
DELIMITER ;

DELIMITER $$
CREATE OR REPLACE PROCEDURE sp_SaveCharacterHeader(IN userID int, IN Gender tinyint, IN Race tinyint, IN Class tinyint,
                                        IN Home tinyint, IN `Desc` VARCHAR(50), IN Punishment tinyint,
                                        IN Heading tinyint, IN Head mediumint, IN Body mediumint,
                                        IN WeaponAnim mediumint, IN ShieldAnim mediumint, IN HelmetAnim mediumint,
                                        IN Uptime int, IN LastIP varchar(20), IN LastPoss varchar(11),
                                        IN WeaponSlot tinyint, IN ArmorSlot tinyint, IN HelmetSlot tinyint,
                                        IN ShieldSlot tinyint, IN BoatSlot tinyint, IN AmmoSlot tinyint,
                                        IN BackpackSlot tinyint, IN RingSlot tinyint, IN GuildId mediumint,
                                        IN RequestingGuild mediumint, IN GuildRejectionDetail varchar(100),
                                        IN Banned tinyint, IN LastPunishmentId int, IN Logged tinyint,
                                        IN TrainingTime int, IN AccountId int, IN IsDead tinyint, IN IsHidding tinyint,
                                        IN Hunger tinyint, IN Thirst tinyint, IN Naked tinyint, IN Sailing tinyint,
                                        IN Poisoned tinyint, IN Paralized tinyint, IN LastMap smallint,
                                        IN LastTammedPet mediumint, IN Gold int, IN GoldBank int, IN HpMax smallint,
                                        IN HpMin smallint, IN StaminaMax smallint, IN StaminaMin smallint,
                                        IN ManaMax smallint, IN ManaMin smallint, IN HitMax smallint,
                                        IN HitMin smallint, IN ThirstMax smallint, IN ThirstMin smallint,
                                        IN HungerMax smallint, IN HungerMin smallint, IN Skills smallint, IN Exp bigint,
                                        IN Level tinyint, IN ExpNextLevel bigint, IN UsersKilled mediumint,
                                        IN NpcsKilled mediumint, IN PlayerPoints int, IN MasteryPoints int,
                                        IN DuelsWon mediumint, IN DuelsLost mediumint, IN DuelsGoldWon int,
                                        IN IsArmy tinyint, IN IsChaos tinyint, IN CitizensKilled mediumint,
                                        IN CriminalsKilled mediumint, IN ChaosArmorGiven tinyint,
                                        IN ArmyArmorGiven tinyint, IN ChaosExpGiven tinyint, IN ArmyExpGiven tinyint,
                                        IN NumSigns int, IN SigningLevel tinyint, IN SigningDate datetime,
                                        IN SigningKilled mediumint, IN NextReward int, IN IsRoyalCouncil tinyint,
                                        IN IsChaosCouncil tinyint, IN Expeller VARCHAR(20))
BEGIN


    



END$$
DELIMITER ;

DELIMITER $$
CREATE OR REPLACE procedure sp_SaveCharacterHeader(IN UserID int, IN UserName varchar(30), IN Gender tinyint,
                                                        IN Race tinyint, IN Class tinyint, IN Home tinyint,
                                                        IN CharDescription varchar(50), IN Punishment tinyint,
                                                        IN Heading tinyint, IN Head mediumint, IN Body mediumint,
                                                        IN WeaponAnim mediumint, IN ShieldAnim mediumint,
                                                        IN HelmetAnim mediumint, IN Uptime int, IN LastIP varchar(20),
                                                        IN LastPoss varchar(11), IN WeaponSlot tinyint,
                                                        IN ArmorSlot tinyint, IN HelmetSlot tinyint,
                                                        IN ShieldSlot tinyint, IN BoatSlot tinyint, IN AmmoSlot tinyint,
                                                        IN BackpackSlot tinyint, IN RingSlot tinyint,
                                                        IN GuildId mediumint, IN RequestingGuild mediumint,
                                                        IN IsBanned tinyint, IN LastPunishmentId int,
                                                        IN TrainingTime int, IN AccountId int, IN IsDead tinyint,
                                                        IN IsHidding tinyint, IN Hunger tinyint, IN Thirst tinyint,
                                                        IN Naked tinyint, IN Sailing tinyint, IN Poisoned tinyint,
                                                        IN Paralized tinyint, IN LastMap smallint,
                                                        IN LastTammedPet mediumint, IN Gold int, IN GoldBank int,
                                                        IN HpMax smallint, IN HpMin smallint, IN StaminaMax smallint,
                                                        IN StaminaMin smallint, IN ManaMax smallint,
                                                        IN ManaMin smallint, IN HitMax smallint, IN HitMin smallint,
                                                        IN ThirstMax smallint, IN ThirstMin smallint,
                                                        IN HungerMax smallint, IN HungerMin smallint,
                                                        IN Skills smallint, IN Exp bigint, IN Level tinyint,
                                                        IN ExpNextLevel bigint, IN UsersKilled mediumint,
                                                        IN NpcsKilled mediumint, IN PlayerPoints int,
                                                        IN MasteryPoints int, IN DuelsWon mediumint,
                                                        IN DuelsLost mediumint, IN DuelsGoldWon int, IN IsArmy tinyint,
                                                        IN IsChaos tinyint, IN CitizensKilled mediumint,
                                                        IN CriminalsKilled mediumint, IN ChaosArmorGiven tinyint,
                                                        IN ArmyArmorGiven tinyint, IN ChaosExpGiven tinyint,
                                                        IN ArmyExpGiven tinyint, IN ChaosRewardGiven tinyint,
                                                        IN ArmyRewardGiven tinyint, IN NumSigns int,
                                                        IN SigningLevel tinyint, IN SigningDate datetime,
                                                        IN SigningKilled mediumint, IN NextReward int,
                                                        IN IsRoyalCouncil tinyint, IN IsChaosCouncil tinyint,
                                                        IN AssassinReputation int, IN BanditReputation int,
                                                        IN BourgeoisReputation int, IN ThiefReputation int,
                                                        IN NobleReputation int, IN PlebReputation int)
MainLabel:BEGIN


DECLARE NewCharacterId INT;
    
	IF (UserID = 0) THEN
		-- Creation of a character
		INSERT INTO user_info (
			`NAME`, GENDER, RACE, CLASS, HOME, DESCRIP, PUNISHMENT, HEADING, HEAD, BODY,WEAPON_ANIM,
			SHIELD_ANIM, HELMET_ANIM, UP_TIME, LAST_IP, LAST_POS, WEAPON_SLOT, ARMOUR_SLOT, HELMET_SLOT,
			SHIELD_SLOT, BOAT_SLOT, MUNITION_SLOT, SACKPACK_SLOT, RING_SLOT, GUILD_INDEX, REQUESTING_GUILD,
			BANNED, ID_BAN_PUNISHMENT, TRAINNING_TIME, ID_ACCOUNT, CREATION_DATE
			)
		VALUES (
				UserName, Gender, Race, Class, Home, CharDescription, Punishment, heading, Head, Body, WeaponAnim,
				ShieldAnim, HelmetAnim, Uptime, LastIP, LastPoss, WeaponSlot, ArmorSlot, HelmetSlot, 
				ShieldSlot, BoatSlot, AmmoSlot, BackpackSlot, RingSlot, GuildId, RequestingGuild, 
				IsBanned, LastPunishmentId, TrainingTime, AccountId, NOW()
				);
    
		-- Get the new character ID based on the last inserted row in USER_INDEX
		SET NewCharacterId := LAST_INSERT_ID();
        
        INSERT INTO USER_FLAGS (`ID_USER`,`MUERTO`,`ESCONDIDO`,`HAMBRE`,`SED`,`DESNUDO`,`NAVEGANDO`,`ENVENENADO`,
								`PARALIZADO`,`LAST_MAP`,`LAST_TAMED_PET`)
						VALUES (NewCharacterId,
								IsDead,
                                IsHidding,
                                Hunger,
                                Thirst,
                                Naked,
                                Sailing,
                                Poisoned,
                                Paralized,
                                LastMap,
                                LastTammedPet);
                                
                                
		INSERT INTO USER_STATS (`ID_USER`,`ORO`,`ORO_BANCO`,`HP_MAX`,`HP_MIN`,`STAMINA_MAX`,`STAMINA_MIN`,`MANA_MAX`,
								`MANA_MIN`,`HIT_MAX`,`HIT_MIN`,`AGUA_MAX`,`AGUA_MIN`,`HAMBRE_MAX`,`HAMBRE_MIN`,
								`SKILLS`,`EXP`,`NIVEL`,`EXP_NEXT`,`USERS_KILLED`,`NPCS_KILLED`,`PLAYER_POINTS`,
								`MASTERY_POINTS`,`DUELOS_GANADOS`,`DUELOS_PERDIDOS`,`ORO_DUELOS`)
					VALUES		(NewCharacterId,
								Gold,
                                GoldBank,
                                HpMax,
                                HpMin,
                                StaminaMax,
                                StaminaMin,
                                ManaMax,
                                ManaMin,
                                HitMax,
                                HitMin,
                                ThirstMax,
                                ThirstMin,
                                HungerMax,
                                HungerMin,
                                Skills,
                                Exp,
                                Level,
                                ExpNextLevel,
                                UsersKilled,
                                NpcsKilled,
                                PlayerPoints,
                                MasteryPoints,
                                DuelsWon,
                                DuelsLost,
                                DuelsGoldWon);
                                
		INSERT INTO USER_FACTION (`ID_USER`,`ARMY`,`CHAOS`,`CITY_KILLED`,`CRI_KILLED`,`CHAOS_ARMOUR_GIVEN`,`ARMY_ARMOUR_GIVEN`,
									`CHAOS_EXP_GIVEN`,`ARMY_EXP_GIVEN`,`CHAOS_REWARD_GIVEN`,`ARMY_REWARD_GIVEN`,
									`NUM_SIGNS`,`SIGNING_LEVEL`,`SIGNING_DATE`,`SIGNING_KILLED`,`NEXT_REWARD`,
									`ROYAL_COUNCIL`,`CHAOS_COUNCIL`)
						VALUES		(NewCharacterId,
									IsArmy,
                                    IsChaos,
                                    CitizensKilled,
                                    CriminalsKilled,
                                    ChaosArmorGiven,
                                    ArmyArmorGiven,
                                    ChaosExpGiven,
                                    ArmyExpGiven,
                                    ChaosRewardGiven,
                                    ArmyRewardGiven,
                                    NumSigns,
                                    SigningLevel,
                                    SigningDate,
                                    SigningKilled,
                                    NextReward,
                                    IsRoyalCouncil,
                                    IsChaosCouncil);
                                    
                                    
		INSERT INTO `user_reputation`(
					`ID_USER`,
					`ASSASIN`,
					`BANDIT`,
					`BOURGEOIS`,
					`THIEF`,
					`NOBLE`,
					`RABBLE`)
		VALUES(
					NewCharacterId,
					AssassinReputation,
					BanditReputation,
					BourgeoisReputation,
					ThiefReputation,
					NobleReputation,
					PlebReputation);

	ELSE
		-- Update of an existing character
		-- USER_INFO
		UPDATE `user_info`
		SET
			`NAME` = UserName,
			`GENDER` = Gender,
			`RACE` = Race,
			`CLASS` = Class,
			`HOME` = Home,
			`DESCRIP` = CharDescription,
			`PUNISHMENT` = Punishment,
			`HEADING` = Heading,
			`HEAD` = Head,
			`BODY` = Body,
			`WEAPON_ANIM` = WeaponAnim,
			`SHIELD_ANIM` = ShieldAnim,
			`HELMET_ANIM` = HelmetAnim,
			`UP_TIME` = Uptime,
			`LAST_IP` = LastIP,
			`LAST_POS` = LastPoss,
			`WEAPON_SLOT` = WeaponSlot,
			`ARMOUR_SLOT` = ArmorSlot,
			`HELMET_SLOT` = HelmetSlot,
			`SHIELD_SLOT` = ShieldSlot,
			`BOAT_SLOT` = BoatSlot,
			`MUNITION_SLOT` = AmmoSlot,
			`SACKPACK_SLOT` = BackpackSlot,
			`RING_SLOT` = RingSlot,
			`GUILD_INDEX` = GuildId,
			`REQUESTING_GUILD` = RequestingGuild,
			`BANNED` = IsBanned,
			`ID_BAN_PUNISHMENT` = LastPunishmentId,
			`TRAINNING_TIME` = TrainingTime,
			`ID_ACCOUNT` = AccountId
		WHERE `ID_USER` = UserID;
        
        UPDATE `user_flags`
		SET
			`MUERTO` = IsDead,
			`ESCONDIDO` = IsHidding,
			`HAMBRE` = Hunger,
			`SED` = Thirst,
			`DESNUDO` = Naked,
			`NAVEGANDO` = Sailing,
			`ENVENENADO` = Poisoned,
			`PARALIZADO` = Paralized,
			`LAST_MAP` = LastMap,
			`LAST_TAMED_PET` = LastTammedPet
		WHERE `ID_USER` = UserID;
        
        UPDATE `user_stats`
		SET
			`ORO` = Gold,
			`ORO_BANCO` = GoldBank,
			`HP_MAX` = HpMax,
			`HP_MIN` = HpMin,
			`STAMINA_MAX` = StaminaMax,
			`STAMINA_MIN` = StaminaMin,
			`MANA_MAX` = ManaMax,
			`MANA_MIN` = ManaMin,
			`HIT_MAX` = HitMax,
			`HIT_MIN` = HitMin,
			`AGUA_MAX` = ThirstMax,
			`AGUA_MIN` = ThirstMin,
			`HAMBRE_MAX` = HungerMax,
			`HAMBRE_MIN` = HungerMin,
			`SKILLS` = Skills,
			`EXP` = Exp,
			`NIVEL` = Level,
			`EXP_NEXT` = ExpNextLevel,
			`USERS_KILLED` = UsersKilled,
			`NPCS_KILLED` = NpcsKilled,
			`PLAYER_POINTS` = PlayerPoints,
			`MASTERY_POINTS` = MasteryPoints,
			`DUELOS_GANADOS` = DuelsWon,
			`DUELOS_PERDIDOS` = DuelsLost,
			`ORO_DUELOS` = DuelsGoldWon
		WHERE `ID_USER` = UserID;

		UPDATE `user_faction`
		SET
			`ARMY` = IsArmy,
			`CHAOS` = IsChaos,
			`CITY_KILLED` = CitizensKilled,
			`CRI_KILLED` = CriminalsKilled,
			`CHAOS_ARMOUR_GIVEN` = ChaosArmorGiven,
			`ARMY_ARMOUR_GIVEN` = ArmyArmorGiven,
			`CHAOS_EXP_GIVEN` = ChaosExpGiven,
			`ARMY_EXP_GIVEN` = ArmyExpGiven,
			`CHAOS_REWARD_GIVEN` = ChaosRewardGiven,
			`ARMY_REWARD_GIVEN` = ArmyRewardGiven,
			`NUM_SIGNS` = NumSigns,
			`SIGNING_LEVEL` = SigningLevel,
			`SIGNING_DATE` = SigningDate,
			`SIGNING_KILLED` = SigningKilled,
			`NEXT_REWARD` = NextReward,
			`ROYAL_COUNCIL` = IsRoyalCouncil,
			`CHAOS_COUNCIL` = IsChaosCouncil
		WHERE `ID_USER` = UserID;
        
        UPDATE `user_reputation`
		SET
			`ASSASIN` = AssassinReputation,
			`BANDIT` = BanditReputation,
			`BOURGEOIS` = BourgeoisReputation,
			`THIEF` = ThiefReputation,
			`NOBLE` = NobleReputation,
			`RABBLE` = PlebReputation
		WHERE ID_USER = UserID;

		SET NewCharacterId := UserID;
	END IF;
    
    
    SELECT NewCharacterId as ID_USER;



END$$
DELIMITER ;