# ---------------------------------------------------------------------------------------------
# Copyright (c) Bentley Systems, Incorporated. All rights reserved.
# See COPYRIGHT.md in the repository root for full copyright notice
# ---------------------------------------------------------------------------------------------
class OsErrorBase(Exception):
    """
    Base class for all custom OpenSTAAD-related errors.

    All specific error types should inherit from this class.

    :param message: Description of the error.
    :type message: str
    :param code: Error code associated with the error.
    :type code: int
    """

    def __init__(self, message, code):
        super().__init__(f"[{code}] {message}")
        self.code = code


# General Errors


class OsError(OsErrorBase):
    """
    Raised for a general, unspecified OpenSTAAD error.
    """

    def __init__(self):
        super().__init__("General error.", -1)


class OsInvalidModelPath(OsErrorBase):
    """
    Raised when an invalid model path is provided.
    """

    def __init__(self):
        super().__init__("Invalid model path.", -2)


class OsInvalidArgument(OsErrorBase):
    """
    Raised when an invalid argument is provided to an OpenSTAAD function.
    """

    def __init__(self):
        super().__init__("Invalid argument.", -100)


class OsModelNotOpened(OsErrorBase):
    """
    Raised when a STAAD model is not opened.
    """

    def __init__(self):
        super().__init__("STAAD model is not opened.", -101)


class OsMultidimArrayExpected(OsErrorBase):
    """
    Raised when a multidimensional array is expected but not provided.
    """

    def __init__(self):
        super().__init__("Multidimensional array expected.", -106)


class OsArrayExpected(OsErrorBase):
    """
    Raised when an array is expected but not provided.
    """

    def __init__(self):
        super().__init__("Array expected.", -107)


class OsArraySizeSmall(OsErrorBase):
    """
    Raised when an array is too small for the operation.
    """

    def __init__(self):
        super().__init__("Array size too small.", -108)


class OsArraySizeZero(OsErrorBase):
    """
    Raised when an array of size zero is encountered.
    """

    def __init__(self):
        super().__init__("Array size is zero.", -109)


class OsNoBeamPlateSolidSelected(OsErrorBase):
    """
    Raised when no beam, plate, or solid is selected in the model.
    """

    def __init__(self):
        super().__init__("No beam, plate, or solid selected.", -110)


class OsDoubleExpected(OsErrorBase):
    """
    Raised when a double (float) value is expected but not provided.
    """

    def __init__(self):
        super().__init__("Double value expected.", -112)


class OsIntegerExpected(OsErrorBase):
    """
    Raised when an integer value is expected but not provided.
    """

    def __init__(self):
        super().__init__("Integer value expected.", -113)


class OsOleException(OsErrorBase):
    """
    Raised when an OLE exception occurs.
    """

    def __init__(self):
        super().__init__("OLE exception occurred.", -114)


class OsLicenseNotSupported(OsErrorBase):
    """
    Raised when the license does not support OpenSTAAD Professional functions.
    """

    def __init__(self):
        super().__init__(
            "License does not include support for OpenSTAAD Professional functions.",
            -115,
        )


class OsArraySizeLessThanReqd(OsErrorBase):
    """
    Raised when an array is smaller than the required size.
    """

    def __init__(self):
        super().__init__("Array size less than required.", -125)


# File Errors


class OsFileAlreadyExists(OsErrorBase):
    """
    Raised when a file already exists and the operation cannot proceed.
    """

    def __init__(self):
        super().__init__("File already exists.", -1003)


# Node Errors


class OsNodeNotFound(OsErrorBase):
    """
    Raised when a node is not found in the model.
    """

    def __init__(self):
        super().__init__("Node not found.", -2001)


class OsErrorAddNode(OsErrorBase):
    """
    Raised when an error occurs while adding a node.
    """

    def __init__(self):
        super().__init__("Error adding node.", -2004)


class OsNoNodeSelected(OsErrorBase):
    """
    Raised when no node is selected in the model.
    """

    def __init__(self):
        super().__init__("No node selected.", -2005)


class OsInvalidNodeNo(OsErrorBase):
    """
    Raised when an invalid node number is provided.
    """

    def __init__(self):
        super().__init__("Invalid node number.", -2006)


# Beam Errors


class OsBeamNotFound(OsErrorBase):
    """
    Raised when a beam is not found in the model.
    """

    def __init__(self):
        super().__init__("Beam not found.", -3001)


class OsBeamAlreadyExists(OsErrorBase):
    """
    Raised when a beam already exists and the operation cannot proceed.
    """

    def __init__(self):
        super().__init__("Beam already exists.", -3002)


class OsIdenticalBeamAlreadyExists(OsErrorBase):
    """
    Raised when an identical beam already exists in the model.
    """

    def __init__(self):
        super().__init__("Identical beam already exists.", -3003)


class OsErrorAddBeam(OsErrorBase):
    """
    Raised when an error occurs while adding a beam.
    """

    def __init__(self):
        super().__init__("Error adding beam.", -3004)


class OsNoBeamSelected(OsErrorBase):
    """
    Raised when no beam is selected in the model.
    """

    def __init__(self):
        super().__init__("No beam selected.", -3005)


class OsInvalidMemberNo(OsErrorBase):
    """
    Raised when an invalid member number ID is provided.
    """

    def __init__(self):
        super().__init__("Invalid member number ID(s).", -3006)


# Plate Errors


class OsPlateNotFound(OsErrorBase):
    """
    Raised when a plate is not found in the model.
    """

    def __init__(self):
        super().__init__("Plate not found.", -4001)


class OsErrorAddPlate(OsErrorBase):
    """
    Raised when an error occurs while adding a plate.
    """

    def __init__(self):
        super().__init__("Error adding plate.", -4004)


class OsNoPlateSelected(OsErrorBase):
    """
    Raised when no plate is selected in the model.
    """

    def __init__(self):
        super().__init__("No plate selected.", -4005)


class OsInvalidPlateNo(OsErrorBase):
    """
    Raised when an invalid plate number is provided.
    """

    def __init__(self):
        super().__init__("Invalid plate number.", -4006)


class OsInvalidPlateNoFound(OsErrorBase):
    """
    Raised when an invalid plate number is found in the model.
    """

    def __init__(self):
        super().__init__("Invalid plate number found.", -4008)


class OsNoValidPlateNoFound(OsErrorBase):
    """
    Raised when no valid plate number is found in the model.
    """

    def __init__(self):
        super().__init__("No valid plate number found.", -4009)


# Solid Errors


class OsSolidNotFound(OsErrorBase):
    """
    Raised when a solid is not found in the model.
    """

    def __init__(self):
        super().__init__("Solid not found.", -5001)


class OsErrorAddSolid(OsErrorBase):
    """
    Raised when an error occurs while adding a solid.
    """

    def __init__(self):
        super().__init__("Error adding solid.", -5004)


class OsNoSolidSelected(OsErrorBase):
    """
    Raised when no solid is selected in the model.
    """

    def __init__(self):
        super().__init__("No solid selected.", -5005)


class OsMeshNotFound(OsErrorBase):
    """
    Raised when a mesh is not found in the model.
    """

    def __init__(self):
        super().__init__("Mesh not found.", -5603)


class OsPMemberNotFound(OsErrorBase):
    """
    Raised when a physical member is not found in the model.
    """

    def __init__(self):
        super().__init__("Physical member not found.", -5701)


class OsPMemberAlreadyExists(OsErrorBase):
    """
    Raised when a physical member already exists in the model.
    """

    def __init__(self):
        super().__init__("Physical member already exists.", -5702)


class OsIdenticalPMemberAlreadyExists(OsErrorBase):
    """
    Raised when an identical physical member already exists in the model.
    """

    def __init__(self):
        super().__init__("Identical physical member already exists.", -5703)


class OsErrorAddPMember(OsErrorBase):
    """
    Raised when an error occurs while adding a physical member.
    """

    def __init__(self):
        super().__init__("Error adding physical member.", -5704)


class OsNoPMemberSelected(OsErrorBase):
    """
    Raised when no physical member is selected in the model.
    """

    def __init__(self):
        super().__init__("No physical member selected.", -5705)


class OsInvalidPMemberNo(OsErrorBase):
    """
    Raised when an invalid physical member number is provided.
    """

    def __init__(self):
        super().__init__("Invalid physical member number.", -5706)


class OsInvalidPropRef(OsErrorBase):
    """
    Raised when an invalid property reference is provided.
    """

    def __init__(self):
        super().__init__("Invalid property reference.", -6001)


class OsLibErrorPropAssign(OsErrorBase):
    """
    Raised when a library error occurs while assigning a property.
    """

    def __init__(self):
        super().__init__("Library error: property assign.", -6002)


class OsLibErrorCreateProp(OsErrorBase):
    """
    Raised when a library error occurs while creating a property.
    """

    def __init__(self):
        super().__init__("Library error creating property.", -6003)


class OsProfileNotFound(OsErrorBase):
    """
    Raised when a profile is not found in the property library.
    """

    def __init__(self):
        super().__init__("Profile not found.", -6004)


class OsProfileDataNotFound(OsErrorBase):
    """
    Raised when profile data is not found in the property library.
    """

    def __init__(self):
        super().__init__("Profile data not found.", -6005)


class OsInvalidSectionType(OsErrorBase):
    """
    Raised when an invalid section type is provided.
    """

    def __init__(self):
        super().__init__("Invalid section type.", -6006)


class OsInvalidAssignType(OsErrorBase):
    """
    Raised when an invalid assign type is provided.
    """

    def __init__(self):
        super().__init__("Invalid assign type.", -6008)


class OsLibErrorBetaAssign(OsErrorBase):
    """
    Raised when a library error occurs while assigning beta.
    """

    def __init__(self):
        super().__init__("Library error assigning beta.", -6009)


class OsLibErrorCreateTrussSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member truss specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member truss specification.", -6010
        )


class OsLibErrorCreateInactiveSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member inactive specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member inactive specification.", -6011
        )


class OsLibErrorCreateTensionSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member tension specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member tension specification.", -6012
        )


class OsLibErrorCreateCompressionSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member compression specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member compression specification.", -6013
        )


class OsLibErrorCreateIgnoreStiffSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating an ignore stiffness specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create ignore stiffness specification.", -6014
        )


class OsLibErrorCreateCableSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member cable specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member cable specification.", -6015
        )


class OsLibErrorAssignSpec(OsErrorBase):
    """
    Raised when a library error occurs while assigning a specification.
    """

    def __init__(self):
        super().__init__("Library error: unable to assign specification.", -6017)


class OsLibErrorCreatePlaneStressSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating an element plane stress specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create element plane stress specification.", -6018
        )


class OsLibErrorCreateInplaneRotnSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating an element inplane rotation specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create element inplane rotation specification.",
            -6019,
        )


class OsLibErrorCreateReleaseSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a member release specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create member release specification.", -6020
        )


class OsLibErrorCreateElementNodeReleaseSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating an element node release specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create element node release specification.", -6021
        )


class OsNoPropAttached(OsErrorBase):
    """
    Raised when no property is attached to an element.
    """

    def __init__(self):
        super().__init__("No property attached.", -6022)


class OsMaterialNotFound(OsErrorBase):
    """
    Raised when a material is not found in the property library.
    """

    def __init__(self):
        super().__init__("Material not found.", -6023)


class OsNoPropDefined(OsErrorBase):
    """
    Raised when no property is defined in the model.
    """

    def __init__(self):
        super().__init__("No property defined.", -6025)


class OsInvalidEnd(OsErrorBase):
    """
    Raised when an invalid member end is specified.
    """

    def __init__(self):
        super().__init__("Invalid end specified.", -6026)


class OsNoOffsetInfo(OsErrorBase):
    """
    Raised when no offset information is found for the node index.
    """

    def __init__(self):
        super().__init__("No offset information found for the node index.", -6027)


class OsLibErrorCreateControlDependentSpec(OsErrorBase):
    """
    Raised when a library error occurs while creating a control/dependent specification.
    """

    def __init__(self):
        super().__init__(
            "Library error: unable to create control/dependent specification.", -6029
        )


class OsUptCreateFailed(OsErrorBase):
    """
    Raised when UPT (User Provided Table) creation fails.
    """

    def __init__(self):
        super().__init__("UPT creation failed.", -6031)


class OsAddUptSectionFailed(OsErrorBase):
    """
    Raised when adding a UPT section fails.
    """

    def __init__(self):
        super().__init__("Add UPT section failed.", -6032)


class OsUptSectionExists(OsErrorBase):
    """
    Raised when a UPT section already exists.
    """

    def __init__(self):
        super().__init__("UPT section already exists.", -6045)


class OsInvalidAttrValPair(OsErrorBase):
    """
    Raised when an invalid attribute-value pair is provided.
    """

    def __init__(self):
        super().__init__("Invalid attribute-value pair is provided.", -6049)


class OsUptNotFound(OsErrorBase):
    """
    Raised when a UPT (User Provided Table) cannot be found.
    """

    def __init__(self):
        super().__init__("Cannot find UPT. Unknown table type specified.", -6036)


# Group Errors
class OsGroupAlreadyExists(OsErrorBase):
    """
    Raised when a group already exists in the model.
    """

    def __init__(self):
        super().__init__("Group already exists.", -7001)


# Spring Errors
class OsSpringNotDefinedAtNode(OsErrorBase):
    """
    Raised when a spring is not defined at a node.
    """

    def __init__(self):
        super().__init__("Spring not defined at node.", -7504)


# Load Errors
class OsInvalidLoadDirection(OsErrorBase):
    """
    Raised when an invalid load direction is provided.
    """

    def __init__(self):
        super().__init__("Invalid load direction.", -8001)


class OsLoadCaseNotFound(OsErrorBase):
    """
    Raised when a load case is not found in the model.
    """

    def __init__(self):
        super().__init__("Load case not found.", -8002)


class OsCreateLoadFailed(OsErrorBase):
    """
    Raised when creating a load fails.
    """

    def __init__(self):
        super().__init__("Create load failed.", -8004)


class OsLibErrorAssignLoad(OsErrorBase):
    """
    Raised when a library error occurs while assigning a load.
    """

    def __init__(self):
        super().__init__("Library error: unable to assign load.", -8005)


class OsLoadExists(OsErrorBase):
    """
    Raised when a load already exists in the model.
    """

    def __init__(self):
        super().__init__("Load already exists.", -8029)


class OsInvalidSeismicDef(OsErrorBase):
    """
    Raised when an invalid seismic definition is provided.
    """

    def __init__(self):
        super().__init__("Invalid seismic definition.", -8034)


class OsInvalidWindDirection(OsErrorBase):
    """
    Raised when an invalid wind direction is provided.
    """

    def __init__(self):
        super().__init__("Invalid wind direction.", -8038)


class OsInvalidLoadDefId(OsErrorBase):
    """
    Raised when an invalid load definition ID is provided.
    """

    def __init__(self):
        super().__init__("Invalid load definition ID.", -8039)


class OsInvalidLoadCombName(OsErrorBase):
    """
    Raised when an invalid load combination name is provided.
    """

    def __init__(self):
        super().__init__("Invalid load combination name.", -8040)


class OsInvalidLoadCombCategory(OsErrorBase):
    """
    Raised when an invalid load combination category is provided.
    """

    def __init__(self):
        super().__init__("Invalid load combination category.", -8041)


# Enclosed Zone Errors
class OsEnclosedZoneNotFound(OsErrorBase):
    """
    Raised when an enclosed zone is not found.
    """

    def __init__(self):
        super().__init__("Enclosed zone not found.", -8043)


class OsCreateEnclosedZoneFailed(OsErrorBase):
    """
    Raised when creating an enclosed zone fails.
    """

    def __init__(self):
        super().__init__("Failed to create enclosed zone.", -8044)


class OsAddOpeningFailed(OsErrorBase):
    """
    Raised when adding an opening to an enclosed zone fails.
    """

    def __init__(self):
        super().__init__("Failed to add opening to enclosed zone.", -8045)


class OsIgnoreMemberPanelFailed(OsErrorBase):
    """
    Raised when ignoring members for panel formation fails.
    """

    def __init__(self):
        super().__init__("Failed to ignore members for panel formation.", -8046)


class OsIgnoreMemberLoadFailed(OsErrorBase):
    """
    Raised when ignoring members for load transfer fails.
    """

    def __init__(self):
        super().__init__("Failed to ignore members for load transfer.", -8047)


class OsEnclosedZoneAlreadyExists(OsErrorBase):
    """
    Raised when an enclosed zone with the given name already exists.
    """

    def __init__(self):
        super().__init__("Enclosed zone already exists.", -8048)


class OsAddEnclosedZoneLoadFailed(OsErrorBase):
    """
    Raised when adding a load to an enclosed zone fails.
    """

    def __init__(self):
        super().__init__("Failed to add load to enclosed zone.", -8049)


# Floor Boundary Errors
class OsIndexOutOfRange(OsErrorBase):
    """
    Raised when an index is out of range.
    """

    def __init__(self):
        super().__init__("Index out of range.", -130)


class OsArgumentOutOfRange(OsErrorBase):
    """
    Raised when an argument is out of range.
    """

    def __init__(self):
        super().__init__("Argument out of range.", -131)


class OsBoundaryInsufficientNodes(OsErrorBase):
    """
    Raised when insufficient nodes are provided for the floor boundary.
    """

    def __init__(self):
        super().__init__("Insufficient nodes for the floor boundary.", -8101)


class OsBoundaryInsufficientBeams(OsErrorBase):
    """
    Raised when insufficient beams are found for the floor boundary.
    """

    def __init__(self):
        super().__init__("Insufficient beams for the floor boundary.", -8102)


class OsBoundaryNonCoplanar(OsErrorBase):
    """
    Raised when floor boundary nodes are not coplanar.
    """

    def __init__(self):
        super().__init__("Floor boundary nodes are not coplanar.", -8103)


class OsBoundaryAllNodesCollinear(OsErrorBase):
    """
    Raised when all floor boundary nodes are collinear.
    """

    def __init__(self):
        super().__init__("All floor boundary nodes are collinear.", -8104)


class OsBoundaryMissingNodeReference(OsErrorBase):
    """
    Raised when a node reference is missing in the floor boundary.
    """

    def __init__(self):
        super().__init__(
            "Beams have missing node reference in the floor boundary.", -8105
        )


class OsBoundaryHasDeadEndEdges(OsErrorBase):
    """
    Raised when the floor boundary has dead-end edges.
    """

    def __init__(self):
        super().__init__("Floor boundary has dead-end edges.", -8106)


class OsBoundaryNoBeamsFound(OsErrorBase):
    """
    Raised when no beams are found for the floor boundary.
    """

    def __init__(self):
        super().__init__("No beams found for the floor boundary.", -8107)


class OsBoundaryNotFound(OsErrorBase):
    """
    Raised when the floor boundary cannot be identified.
    """

    def __init__(self):
        super().__init__("Floor boundary cannot be identified.", -8108)


# Results Errors
class OsBeamForcesNotLoaded(OsErrorBase):
    """
    Raised when beam forces are not loaded in the results.
    """

    def __init__(self):
        super().__init__("Beam forces not loaded.", -9004)


class OsNoGnlResultSet(OsErrorBase):
    """
    Raised when no GNL (Geometric Nonlinear) result set is found.
    """

    def __init__(self):
        super().__init__("No GNL result set.", -9911)


class OsResultNotFound(OsErrorBase):
    """
    Raised when a result is not found or could not be loaded.
    """

    def __init__(self):
        super().__init__("Result is not found or could not be loaded.", -9915)


# Export Errors
class OsExportSuccessWithWarnings(OsErrorBase):
    """
    Raised when an export is successful but with warnings.
    """

    def __init__(self):
        super().__init__("Export is successful with warnings.", -14501)


class OsExportFailed(OsErrorBase):
    """
    Raised when an export has failed.
    """

    def __init__(self):
        super().__init__("Export has failed.", -14502)


# Miscellaneous
class OsMemberUpdated(OsErrorBase):
    """
    Raised when a member is updated in the model.
    """

    def __init__(self):
        super().__init__("Member updated.", 3007)


def raise_os_error_if_error_code(code):
    """
    Given an error code, return and raise the corresponding OS error exception.
    If the code is not found, raises a generic OsErrorBase.
    """
    code_map = {
        -1: OsError,
        -2: OsInvalidModelPath,
        -100: OsInvalidArgument,
        -101: OsModelNotOpened,
        -106: OsMultidimArrayExpected,
        -107: OsArrayExpected,
        -108: OsArraySizeSmall,
        -109: OsArraySizeZero,
        -110: OsNoBeamPlateSolidSelected,
        -112: OsDoubleExpected,
        -113: OsIntegerExpected,
        -114: OsOleException,
        -115: OsLicenseNotSupported,
        -125: OsArraySizeLessThanReqd,
        -1003: OsFileAlreadyExists,
        -2001: OsNodeNotFound,
        -2004: OsErrorAddNode,
        -2005: OsNoNodeSelected,
        -2006: OsInvalidNodeNo,
        -3001: OsBeamNotFound,
        -3002: OsBeamAlreadyExists,
        -3003: OsIdenticalBeamAlreadyExists,
        -3004: OsErrorAddBeam,
        -3005: OsNoBeamSelected,
        -3006: OsInvalidMemberNo,
        -4001: OsPlateNotFound,
        -4004: OsErrorAddPlate,
        -4005: OsNoPlateSelected,
        -4006: OsInvalidPlateNo,
        -4008: OsInvalidPlateNoFound,
        -4009: OsNoValidPlateNoFound,
        -5001: OsSolidNotFound,
        -5004: OsErrorAddSolid,
        -5005: OsNoSolidSelected,
        -5603: OsMeshNotFound,
        -5701: OsPMemberNotFound,
        -5702: OsPMemberAlreadyExists,
        -5703: OsIdenticalPMemberAlreadyExists,
        -5704: OsErrorAddPMember,
        -5705: OsNoPMemberSelected,
        -5706: OsInvalidPMemberNo,
        -6001: OsInvalidPropRef,
        -6002: OsLibErrorPropAssign,
        -6003: OsLibErrorCreateProp,
        -6004: OsProfileNotFound,
        -6005: OsProfileDataNotFound,
        -6006: OsInvalidSectionType,
        -6008: OsInvalidAssignType,
        -6009: OsLibErrorBetaAssign,
        -6010: OsLibErrorCreateTrussSpec,
        -6011: OsLibErrorCreateInactiveSpec,
        -6012: OsLibErrorCreateTensionSpec,
        -6013: OsLibErrorCreateCompressionSpec,
        -6014: OsLibErrorCreateIgnoreStiffSpec,
        -6015: OsLibErrorCreateCableSpec,
        -6017: OsLibErrorAssignSpec,
        -6018: OsLibErrorCreatePlaneStressSpec,
        -6019: OsLibErrorCreateInplaneRotnSpec,
        -6020: OsLibErrorCreateReleaseSpec,
        -6021: OsLibErrorCreateElementNodeReleaseSpec,
        -6022: OsNoPropAttached,
        -6023: OsMaterialNotFound,
        -6025: OsNoPropDefined,
        -6026: OsInvalidEnd,
        -6027: OsNoOffsetInfo,
        -6029: OsLibErrorCreateControlDependentSpec,
        -6031: OsUptCreateFailed,
        -6032: OsAddUptSectionFailed,
        -6036: OsUptNotFound,
        -6045: OsUptSectionExists,
        -6049: OsInvalidAttrValPair,
        -7001: OsGroupAlreadyExists,
        -7504: OsSpringNotDefinedAtNode,
        -8001: OsInvalidLoadDirection,
        -8002: OsLoadCaseNotFound,
        -8004: OsCreateLoadFailed,
        -8005: OsLibErrorAssignLoad,
        -8029: OsLoadExists,
        -8034: OsInvalidSeismicDef,
        -8038: OsInvalidWindDirection,
        -8039: OsInvalidLoadDefId,
        -8040: OsInvalidLoadCombName,
        -8041: OsInvalidLoadCombCategory,
        -8043: OsEnclosedZoneNotFound,
        -8044: OsCreateEnclosedZoneFailed,
        -8045: OsAddOpeningFailed,
        -8046: OsIgnoreMemberPanelFailed,
        -8047: OsIgnoreMemberLoadFailed,
        -8048: OsEnclosedZoneAlreadyExists,
        -8049: OsAddEnclosedZoneLoadFailed,
        -130: OsIndexOutOfRange,
        -131: OsArgumentOutOfRange,
        -8101: OsBoundaryInsufficientNodes,
        -8102: OsBoundaryInsufficientBeams,
        -8103: OsBoundaryNonCoplanar,
        -8104: OsBoundaryAllNodesCollinear,
        -8105: OsBoundaryMissingNodeReference,
        -8106: OsBoundaryHasDeadEndEdges,
        -8107: OsBoundaryNoBeamsFound,
        -8108: OsBoundaryNotFound,
        -9004: OsBeamForcesNotLoaded,
        -9911: OsNoGnlResultSet,
        -9915: OsResultNotFound,
        -14501: OsExportSuccessWithWarnings,
        -14502: OsExportFailed,
    }
    error_cls = code_map.get(code, None)
    if error_cls is not None:
        raise error_cls()
