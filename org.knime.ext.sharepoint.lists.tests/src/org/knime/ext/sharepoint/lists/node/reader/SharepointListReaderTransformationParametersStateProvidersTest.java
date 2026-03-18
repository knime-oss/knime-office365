/*
 * ------------------------------------------------------------------------
 *
 *  Copyright by KNIME AG, Zurich, Switzerland
 *  Website: http://www.knime.com; Email: contact@knime.com
 *
 *  This program is free software; you can redistribute it and/or modify
 *  it under the terms of the GNU General Public License, Version 3, as
 *  published by the Free Software Foundation.
 *
 *  This program is distributed in the hope that it will be useful, but
 *  WITHOUT ANY WARRANTY; without even the implied warranty of
 *  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
 *  GNU General Public License for more details.
 *
 *  You should have received a copy of the GNU General Public License
 *  along with this program; if not, see <http://www.gnu.org/licenses>.
 *
 *  Additional permission under GNU GPL version 3 section 7:
 *
 *  KNIME interoperates with ECLIPSE solely via ECLIPSE's plug-in APIs.
 *  Hence, KNIME and ECLIPSE are both independent programs and are not
 *  derived from each other. Should, however, the interpretation of the
 *  GNU GPL Version 3 ("License") under any applicable laws result in
 *  KNIME and ECLIPSE being a combined program, KNIME AG herewith grants
 *  you the additional permission to use and propagate KNIME together with
 *  ECLIPSE with only the license terms in place for ECLIPSE applying to
 *  ECLIPSE and the GNU GPL Version 3 applying for KNIME, provided the
 *  license terms of ECLIPSE themselves allow for the respective use and
 *  propagation of ECLIPSE together with KNIME.
 *
 *  Additional permission relating to nodes for KNIME that extend the Node
 *  Extension (and in particular that are based on subclasses of NodeModel,
 *  NodeDialog, and NodeView) and that only interoperate with KNIME through
 *  standard APIs ("Nodes"):
 *  Nodes are deemed to be separate and independent programs and to not be
 *  covered works.  Notwithstanding anything to the contrary in the
 *  License, the License does not apply to Nodes, you are not required to
 *  license Nodes under the License, and you are granted a license to
 *  prepare and propagate Nodes, in each case even if such Nodes are
 *  propagated with or for interoperation with KNIME.  The owner of a Node
 *  may freely choose the license terms applicable to such Node, including
 *  when such Node is propagated with or for interoperation with KNIME.
 * ---------------------------------------------------------------------
 *
 */
package org.knime.ext.sharepoint.lists.node.reader;

import static org.assertj.core.api.Assertions.assertThat;
import static org.knime.base.node.io.filehandling.webui.testing.reader2.TransformationParametersStateProviderTestUtils.assertTableSpec;
import static org.knime.base.node.io.filehandling.webui.testing.reader2.TransformationParametersStateProviderTestUtils.assertTransformationElementSettings;

import java.util.Arrays;
import java.util.Comparator;
import java.util.List;
import java.util.function.Function;
import java.util.function.UnaryOperator;
import java.util.stream.IntStream;
import java.util.stream.Stream;

import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;
import org.knime.base.node.io.filehandling.webui.reader.DataTypeStringSerializer;
import org.knime.base.node.io.filehandling.webui.reader2.ColumnSpecSettings;
import org.knime.base.node.io.filehandling.webui.reader2.DataTypeSerializer;
import org.knime.base.node.io.filehandling.webui.reader2.ReaderSpecific.ExternalDataTypeSerializer;
import org.knime.base.node.io.filehandling.webui.reader2.TableSpecSettings;
import org.knime.base.node.io.filehandling.webui.reader2.TransformationElementSettings;
import org.knime.base.node.io.filehandling.webui.testing.LocalWorkflowContextTest;
import org.knime.base.node.io.filehandling.webui.testing.reader2.TransformationParametersStateProviderTestUtils.TransformationParametersUpdatesTestDataTypeBased;
import org.knime.core.data.DataType;
import org.knime.core.data.def.DoubleCell;
import org.knime.core.data.def.IntCell;
import org.knime.core.data.def.StringCell;
import org.knime.core.data.xml.XMLCell;
import org.knime.core.node.port.PortObject;
import org.knime.core.node.port.PortObjectSpec;
import org.knime.core.node.port.PortType;
import org.knime.core.webui.node.dialog.defaultdialog.NodeParametersInputImpl;
import org.knime.core.webui.node.dialog.defaultdialog.internal.widget.ArrayWidgetInternal;
import org.knime.core.webui.node.dialog.defaultdialog.setting.datatype.convert.ProductionPathUtils;
import org.knime.core.webui.node.dialog.defaultdialog.util.updates.IndexedValue;
import org.knime.credentials.base.CredentialPortObject;
import org.knime.credentials.base.CredentialPortObjectSpec;
import org.knime.credentials.base.oauth.api.JWTCredential;
import org.knime.ext.sharepoint.lists.node.SharepointListParametersTestUtils;
import org.knime.ext.sharepoint.lists.node.reader.SharepointListReaderTransformationParametersStateProviders.TypedReaderTableSpecsProvider;
import org.knime.ext.sharepoint.lists.node.reader.framework.SharepointListReadingClientMock;
import org.knime.filehandling.core.node.table.reader.ProductionPathProvider;
import org.knime.filehandling.core.node.table.reader.config.tablespec.ProductionPathSerializer;
import org.knime.node.parameters.NodeParametersInput;
import org.knime.node.parameters.widget.choices.StringChoice;
import org.knime.testing.node.dialog.updates.DialogUpdateSimulator;
import org.knime.testing.node.dialog.updates.UpdateSimulator;
import org.knime.testing.node.dialog.updates.UpdateSimulator.UpdateSimulatorResult;
import org.mockito.ArgumentMatchers;
import org.mockito.MockedStatic;
import org.mockito.Mockito;

/**
 * Tests for the state providers in {@link SharepointListReaderTransformationParameters}. This is mostly copied &
 * adapted from the {@link TransformationParametersUpdatesTestDataTypeBased}, but with the code from the abstract base &
 * util classes inlined to adapt to the incompatible types outside the reader framework.
 *
 * @author Thomas Reifenberger, TNG Technology Consulting GmbH, Germany
 */
@SuppressWarnings({"restriction", "unchecked", "squid:S5960"}) // not production code
final class SharepointListReaderTransformationParametersStateProvidersTest extends LocalWorkflowContextTest {

    private static final String COLUMN_TRANS_KEY = "columnTransformation";

    // --- Inlined from TransformationParametersUpdatesTestClassBased / TransformationParametersUpdatesTest ---

    private static final String DOUBLE_COL = "doubleCol";

    private static final String STRING_COL = "stringCol";

    private static final String DEFAULT_COLUMNTYPE = "<default-columntype>";

    private SharepointListReaderNodeParameters m_settings;

    private UpdateSimulator m_simulator;

    private static NodeParametersInput createNodeParametersInput() {
        final var inputSpec = new CredentialPortObjectSpec(JWTCredential.TYPE, null) {
            @Override
            public boolean isPresent() {
                return true; // make test assume there is a credential so the specs are calculated
            }
        };
        final var inputPortObject = new CredentialPortObject(inputSpec);
        return NodeParametersInputImpl.createDefaultNodeSettingsContext(new PortType[]{CredentialPortObject.TYPE},
            new PortObjectSpec[]{inputSpec}, null, null, new PortObject[]{inputPortObject});
    }

    private SharepointListReaderTransformationParameters getTransformationSettings() {
        return getTransformationSettings(m_settings);
    }

    private static ExternalDataTypeSerializer<DataType> getExternalDataTypeSerializer() {
        return new DataTypeSerializer() {
        };
    }

    private static DataType getIntType() {
        return IntCell.TYPE;
    }

    private static DataType getStringType() {
        return StringCell.TYPE;
    }

    private static DataType getDoubleType() {
        return DoubleCell.TYPE;
    }

    private MockedStatic<TypedReaderTableSpecsProvider> m_tableSpecProviderMock;

    @BeforeEach
    void setUpSettings() throws Exception {
        var clientMock = SharepointListReadingClientMock.createMock();
        m_tableSpecProviderMock = Mockito.mockStatic(TypedReaderTableSpecsProvider.class, Mockito.CALLS_REAL_METHODS);
        m_tableSpecProviderMock.when(() -> TypedReaderTableSpecsProvider
            .createClient(ArgumentMatchers.any(CredentialPortObjectSpec.class), ArgumentMatchers.anyInt(),
                    ArgumentMatchers.anyInt()))
            .thenReturn(clientMock);

        m_settings = constructNewSettings();
        m_simulator = new DialogUpdateSimulator(m_settings, createNodeParametersInput());
    }

    @AfterEach
    void teardown() {
        m_tableSpecProviderMock.close();
    }

    @Test
    void testTableSpecSettingsProvider() {
        testTableSpecSettingsProvider(UpdateSimulator::simulateAfterOpenDialog);
    }

    private void testTableSpecSettingsProvider(final Function<UpdateSimulator, UpdateSimulatorResult> simulate) {
        final var simulatorResult = simulate.apply(m_simulator);
        final var specs = getTableSpecsValueUpdate(simulatorResult);
        assertDoubleAndStringColumn(specs);
    }

    private static void assertDoubleAndStringColumn(final TableSpecSettings[] specs) {
        final var serializer = getExternalDataTypeSerializer();
        assertTableSpec(specs, new String[]{DOUBLE_COL, STRING_COL},
            List.of(serializer.toSerializableType(getDoubleType()), serializer.toSerializableType(getStringType())));
    }

    @Test
    void testTransformationElementSettingsProvider() {
        testTransformationElementSettingsProvider(UpdateSimulator::simulateAfterOpenDialog);
    }

    void testTransformationElementSettingsProvider(final Function<UpdateSimulator, UpdateSimulatorResult> simulate) {
        final var transformationElements = getUpdatedTransformationElementSettings(simulate);
        assertStandardTransformationElementSettings(transformationElements);
    }

    private static void assertStandardTransformationElementSettings(final Object transformationElements) {
        assertTransformationElementSettings(transformationElements, new String[]{DOUBLE_COL, STRING_COL, null},
            new boolean[]{true, true, true}, new String[]{DOUBLE_COL, STRING_COL, null},
            new String[]{getDefaultPathIdentifier(getDoubleType()), getDefaultPathIdentifier(getStringType()),
                DEFAULT_COLUMNTYPE});
    }

    @Test
    @SuppressWarnings("deprecation")
    void testTransformationElementSettingsProviderUnknownColumns() {
        setTransformationElementSettingsWithUnknown(getTransformationSettings(), StringCell.TYPE);
        final var transformationElements = getUpdatedTransformationElementSettings();
        assertTransformationElementSettings(transformationElements, new String[]{DOUBLE_COL, STRING_COL, null},
            new boolean[]{false, false, false}, new String[]{DOUBLE_COL, STRING_COL, null}, //
            new String[]{ //
                getPathIdentifier(getDoubleType(), StringCell.TYPE), //
                getDefaultPathIdentifier(getStringType()), //
                DataTypeStringSerializer.typeToString(StringCell.TYPE) //
            }, new String[]{ //
                getDefaultPathIdentifier(getDoubleType()), //
                getDefaultPathIdentifier(getStringType()), //
                DEFAULT_COLUMNTYPE //
            });
    }

    @Test
    void testTransformationElementSettingsProviderExistingColumns() {
        final var externalDataTypeSerializer = getExternalDataTypeSerializer();
        setExistingTableSpecs(getTransformationSettings(), List.of(DOUBLE_COL, STRING_COL),
            List.of(externalDataTypeSerializer.toSerializableType(getDoubleType()),
                externalDataTypeSerializer.toSerializableType(getStringType())));
        setTransformationElementSettingsWithExisting(getTransformationSettings(), new String[]{STRING_COL, DOUBLE_COL},
            new boolean[]{false, false}, new String[]{"Renamed stringCol", "Renamed doubleCol"}, new String[]{//
                getPathIdentifier(getStringType(), XMLCell.TYPE), //
                getPathIdentifier(getIntType(), DoubleCell.TYPE) //
            }, //
            new String[]{ //
                getDefaultPathIdentifier(getStringType()), //
                getDefaultPathIdentifier(getIntType())//
            });
        final var transformationElements = getUpdatedTransformationElementSettings();
        assertTransformationElementSettings(transformationElements, new String[]{STRING_COL, DOUBLE_COL, null},
            new boolean[]{false, true, true}, new String[]{"Renamed stringCol", DOUBLE_COL, null}, new String[]{ //
                getPathIdentifier(getStringType(), XMLCell.TYPE), //
                getDefaultPathIdentifier(getDoubleType()), //
                DEFAULT_COLUMNTYPE//
            }, //
            new String[]{//
                getDefaultPathIdentifier(getStringType()), //
                getDefaultPathIdentifier(getDoubleType()), //
                DEFAULT_COLUMNTYPE//
            });
    }

    private static String getDefaultPathIdentifier(final DataType typeClass) {
        return ProductionPathUtils.getPathIdentifier(getProductionPathProvider().getDefaultProductionPath(typeClass),
            getProductionPathSerializer());
    }

    private static String getPathIdentifier(final DataType typeClass, final DataType targetDataType) {
        final var productionPath = getProductionPathProvider().getAvailableProductionPaths(typeClass).stream()
            .filter(path -> path.getDestinationType().equals(targetDataType)).findFirst().orElseThrow();
        return ProductionPathUtils.getPathIdentifier(productionPath, getProductionPathSerializer());
    }

    private Object getUpdatedTransformationElementSettings() {
        return getUpdatedTransformationElementSettings(UpdateSimulator::simulateAfterOpenDialog);
    }

    private Object
        getUpdatedTransformationElementSettings(final Function<UpdateSimulator, UpdateSimulatorResult> simulate) {
        final var simulatorResult = simulate.apply(m_simulator);
        return getTransformationElementsValueUpdate(simulatorResult);
    }

    @Test
    void testTypeChoicesProvider() {
        final var simulatorResult = getSimulatorResultForUpdatesInElementSettingsArray();
        final var typeChoicesProviderResult = simulatorResult.getMultiUiStateUpdateAt(List
            .of(List.of(combineWithPathToTransformationSettings(COLUMN_TRANS_KEY)), List.of("productionPath")),
            "possibleValues");
        assertSizeAndIndices(typeChoicesProviderResult, 3);
        assertThat(typeChoicesProviderResult.get(0).value()).isEqualTo(typeChoices(getDoubleType()));
        assertThat(typeChoicesProviderResult.get(1).value()).isEqualTo(typeChoices(getStringType()));
        assertThat(((List<StringChoice>)typeChoicesProviderResult.get(2).value()).get(0).id())
            .isEqualTo(DEFAULT_COLUMNTYPE);
    }

    @Test
    void testTitlesAndSubTitles() {
        final var simulatorResult = getSimulatorResultForUpdatesInElementSettingsArray();
        final var titles = simulatorResult.getMultiUiStateUpdateAt(
            List.of(List.of(combineWithPathToTransformationSettings(COLUMN_TRANS_KEY))), "arrayElementTitle");
        final var subTitles = simulatorResult.getMultiUiStateUpdateAt(
            List.of(List.of(combineWithPathToTransformationSettings(COLUMN_TRANS_KEY))), "elementSubTitle");
        assertSizeAndIndices(titles, 3);
        assertSizeAndIndices(subTitles, 3);
        assertThat(titles.get(0).value()).isEqualTo(DOUBLE_COL);
        assertThat(titles.get(1).value()).isEqualTo(STRING_COL);
        assertThat(titles.get(2).value()).isEqualTo("Any unknown column");
        assertThat(subTitles.get(0).value()).isEqualTo(DoubleCell.TYPE.toPrettyString());
        assertThat(subTitles.get(1).value()).isEqualTo(StringCell.TYPE.toPrettyString());
        assertThat(subTitles.get(2).value()).isEqualTo("Default columntype");
    }

    @Test
    void testElementReset() {
        simulateSetTransformationElementSettings();
        final var simulatorResult = m_simulator.simulateButtonClick(ArrayWidgetInternal.ElementResetButton.class);
        final var typeReset = getMultiResultInTransformationElementSettings(simulatorResult, "productionPath");
        final var columnNameReset = getMultiResultInTransformationElementSettings(simulatorResult, "columnRename");
        assertSizeAndIndices(typeReset, 3);
        assertSizeAndIndices(columnNameReset, 3);
        assertThat(typeReset.get(0).value()).isEqualTo(getDefaultPathIdentifier(getDoubleType()));
        assertThat(typeReset.get(1).value()).isEqualTo(getDefaultPathIdentifier(getStringType()));
        assertThat(typeReset.get(2).value()).isEqualTo(DEFAULT_COLUMNTYPE);
        assertThat(columnNameReset.get(0).value()).isEqualTo(DOUBLE_COL);
        assertThat(columnNameReset.get(1).value()).isEqualTo(STRING_COL);
        assertThat(columnNameReset.get(2).value()).isNull();
    }

    private List<IndexedValue<Integer>> getMultiResultInTransformationElementSettings(
        final UpdateSimulatorResult simulatorResult, final String fieldName) {
        return simulatorResult.getMultiValueUpdatesInArrayAt(List
            .of(Arrays.asList(combineWithPathToTransformationSettings(COLUMN_TRANS_KEY)), List.of(fieldName)));
    }

    private static void assertSizeAndIndices(final List<IndexedValue<Integer>> listOfIndexedValues,
        final int expectedSize) {
        assertThat(listOfIndexedValues).hasSize(expectedSize);
        for (var i = 0; i < expectedSize; i++) {
            assertThat(listOfIndexedValues.get(i).indices()).isEqualTo(List.of(i));
        }
    }

    private UpdateSimulatorResult getSimulatorResultForUpdatesInElementSettingsArray() {
        final var setElementSettings = simulateSetTransformationElementSettings();
        return setElementSettings.apply(m_simulator);
    }

    private Function<UpdateSimulator, UpdateSimulatorResult> simulateSetTransformationElementSettings() {
        final var transformationElements = getUpdatedTransformationElementSettings();
        return setTransformationElementSettings(getTransformationSettings(), transformationElements,
            this::combineWithPathToTransformationSettings);
    }

    private static List<StringChoice> typeChoices(final DataType type) {
        final var productionPaths = getProductionPathProvider().getAvailableProductionPaths(type);
        return productionPaths.stream()
            .map(path -> new StringChoice(ProductionPathUtils.getPathIdentifier(path, getProductionPathSerializer()),
                path.getDestinationType().toPrettyString()))
            .sorted(Comparator.comparing(StringChoice::text)).toList();
    }

    private TableSpecSettings[] getTableSpecsValueUpdate(final UpdateSimulatorResult simulatorResult) {
        return (TableSpecSettings[])simulatorResult.getValueUpdateAt(combineWithPathToTransformationSettings("specs"));
    }

    private TransformationElementSettings[]
        getTransformationElementsValueUpdate(final UpdateSimulatorResult simulatorResult) {
        return (TransformationElementSettings[])simulatorResult
            .getValueUpdateAt(combineWithPathToTransformationSettings(COLUMN_TRANS_KEY));
    }

    private String[] combineWithPathToTransformationSettings(final String... nestedFields) {
        return Stream.concat(getPathToTransformationSettings().stream(), Arrays.stream(nestedFields))
            .toArray(String[]::new);
    }

    // --- End inlined code ---

    static final List<List<String>> TRIGGER_PATHS = List.of( //
        List.of("parameters", "settings", "site"), //
        List.of("parameters", "settings", "list", "list", "existingList") //
    );

    private static SharepointListReaderTransformationParameters
        getTransformationSettings(final SharepointListReaderNodeParameters params) {
        return params.m_transformationParameters;
    }

    private static ProductionPathProvider<DataType> getProductionPathProvider() {
        return SharepointListReaderSpecific.getProductionPathProvider();
    }

    private static ProductionPathSerializer getProductionPathSerializer() {
        return new SharepointListReaderTransformationParameters().getProductionPathSerializer();
    }

    private static List<String> getPathToTransformationSettings() {
        return List.of("transformationParameters");
    }

    private static SharepointListReaderNodeParameters constructNewSettings() {
        var settings = new SharepointListReaderNodeParameters();
        settings.m_parameters.m_settings.m_list = SharepointListParametersTestUtils.createForReader();
        return settings;
    }

    static void setExistingTableSpecs(final SharepointListReaderTransformationParameters transformationSettings,
        final List<String> columnNames, final List<String> columnTypes) {
        final var columnSpecSettings = IntStream.range(0, columnNames.size())
            .mapToObj(i -> new ColumnSpecSettings(columnNames.get(i), columnTypes.get(i), true))
            .toArray(ColumnSpecSettings[]::new);
        transformationSettings.m_specs = new TableSpecSettings[]{new TableSpecSettings("0", columnSpecSettings)};
    }

    private static void setTransformationElementSettingsWithUnknown(
        final SharepointListReaderTransformationParameters transformationSettings,
        final DataType unknownColumnsDataType) {

        final var unknownElement = TransformationElementSettings.createUnknownElement();
        unknownElement.m_includeInOutput = false;
        unknownElement.m_productionPath = DataTypeSerializer.typeToString(unknownColumnsDataType);

        transformationSettings.m_columnTransformation =
            new TransformationElementSettings[]{createDummyElement("previousColumn"), unknownElement};
    }

    private static void setTransformationElementSettingsWithExisting(
        final SharepointListReaderTransformationParameters transformationSettings, final String[] columnNames,
        final boolean[] includeInOutputs, final String[] columnRenames, final String[] types,
        final String[] originalTypes) {
        transformationSettings.m_columnTransformation = IntStream
            .range(0, columnNames.length).mapToObj(i -> new TransformationElementSettings(columnNames[i],
                includeInOutputs[i], columnRenames[i], types[i], originalTypes[i], null))
            .toArray(TransformationElementSettings[]::new);

    }

    private static Function<UpdateSimulator, UpdateSimulatorResult> setTransformationElementSettings(
        final SharepointListReaderTransformationParameters transformationSettings,
        final Object transformationElementSettings, final UnaryOperator<String[]> combineWithPathToTableSpecSettings) {
        transformationSettings.m_columnTransformation = (TransformationElementSettings[])transformationElementSettings;
        return simulator -> simulator
            .simulateValueChange(combineWithPathToTableSpecSettings.apply(new String[]{"specs"}));
    }

    private static TransformationElementSettings createDummyElement(final String name) {
        return new TransformationElementSettings(name, true, null, null, null, null);
    }

    @ParameterizedTest
    @MethodSource("getDependencyTriggerReferences")
    void testTableSpecSettingsProvider(final List<String> triggerPath) {
        testTableSpecSettingsProvider(sim -> sim.simulateValueChange(triggerPath));
    }

    static Stream<Arguments> getDependencyTriggerReferences() {
        return TRIGGER_PATHS.stream().map(Arguments::of);
    }

}
