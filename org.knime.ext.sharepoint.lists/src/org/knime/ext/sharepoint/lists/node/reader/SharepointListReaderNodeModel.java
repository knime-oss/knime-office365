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
 * History
 *   Nov 4, 2020 (Tobias): created
 */
package org.knime.ext.sharepoint.lists.node.reader;

import static org.knime.core.node.defaultnodesettings.SettingsModel.CFGKEY_INTERNAL;

import java.io.File;
import java.io.IOException;
import java.util.Collections;

import org.knime.core.data.DataType;
import org.knime.core.node.BufferedDataTable;
import org.knime.core.node.ExecutionContext;
import org.knime.core.node.ExecutionMonitor;
import org.knime.core.node.InvalidSettingsException;
import org.knime.core.node.NodeSettings;
import org.knime.core.node.NodeSettingsRO;
import org.knime.core.node.port.PortObject;
import org.knime.core.node.port.PortObjectSpec;
import org.knime.core.node.port.PortType;
import org.knime.core.node.streamable.OutputPortRole;
import org.knime.core.node.streamable.PartitionInfo;
import org.knime.core.node.streamable.PortInput;
import org.knime.core.node.streamable.PortObjectInput;
import org.knime.core.node.streamable.PortOutput;
import org.knime.core.node.streamable.RowOutput;
import org.knime.core.node.streamable.StreamableOperator;
import org.knime.node.parameters.legacy.nodeimpl.WebUINodeModel;
import org.knime.credentials.base.CredentialPortObject;
import org.knime.credentials.base.CredentialPortObjectSpec;
import org.knime.credentials.base.NoSuchCredentialException;
import org.knime.ext.sharepoint.GraphApiUtil;
import org.knime.ext.sharepoint.GraphCredentialUtil;
import org.knime.ext.sharepoint.lists.node.reader.framework.SharepointListReader;
import org.knime.ext.sharepoint.lists.node.reader.framework.SharepointListReadingClient;
import org.knime.ext.sharepoint.lists.node.reader.mapping.SharepointListReadAdapterFactory;
import org.knime.filehandling.core.node.table.reader.DefaultMultiTableReadFactory;
import org.knime.filehandling.core.node.table.reader.DefaultSourceGroup;
import org.knime.filehandling.core.node.table.reader.MultiTableReader;
import org.knime.filehandling.core.node.table.reader.ProductionPathProvider;
import org.knime.filehandling.core.node.table.reader.SourceGroup;
import org.knime.filehandling.core.node.table.reader.config.tablespec.ConfigID;
import org.knime.filehandling.core.node.table.reader.config.tablespec.ConfigIDSerializationUtil;
import org.knime.filehandling.core.node.table.reader.rowkey.DefaultRowKeyGeneratorContextFactory;

/**
 * Node model implementation of the "SharePoint List Reader" node.
 *
 * @author Jannik Löscher, KNIME GmbH, Konstanz, Germany
 * @author Lars Schweikardt, KNIME GmbH, Konstanz, Germany
 */
@SuppressWarnings({ "deprecation", "restriction" })
final class SharepointListReaderNodeModel extends WebUINodeModel<SharepointListReaderNodeParameters> {

    ConfigID m_configId;
    private static final String CFG_ID_KEY = "configId" + CFGKEY_INTERNAL;
    static final String IGRAPH_SERVICE_CLIENT_SOURCE_GROUP = "igraph_service_client_source_group";
    /**
     * A supplier is used to avoid any issues should this node model ever be used in
     * parallel. However, this also means that the specs are recalculated for each
     * generated reader.
     */
    private final MultiTableReader< //
            SharepointListReadingClient, SharepointListReaderParameters, DataType> m_tableReader;

    SharepointListReaderNodeModel() {
        super(new PortType[] { CredentialPortObject.TYPE }, new PortType[] { BufferedDataTable.TYPE },
                SharepointListReaderNodeParameters.class);
        final var multiTableReadFactory = createReadFactory();
        m_tableReader = new MultiTableReader<>(multiTableReadFactory);
        try {
            m_configId = ConfigIDSerializationUtil.loadID(CFG_ID_KEY, SharepointListReaderConfigSerializer.INSTANCE,
                    new NodeSettings("empty"));
        } catch (InvalidSettingsException ex) {
            throw new IllegalStateException(ex);
        }
    }

    static DefaultMultiTableReadFactory< //
            SharepointListReadingClient, SharepointListReaderParameters, DataType, Object> //
            createReadFactory() {
        final var readAdapterFactory = SharepointListReadAdapterFactory.INSTANCE;
        final var productionPathProvider = createProductionPathProvider();
        return new DefaultMultiTableReadFactory<>(//
                SharepointListReadAdapterFactory.TYPE_HIERARCHY, // <DataType, DataType>
                new DefaultRowKeyGeneratorContextFactory<>(Object::toString, "Table"), // <SharepointListClient, Object>
                new SharepointListReader(), // <SharepointListClient, Parameters, DataType, Object>
                productionPathProvider, // <DataType>
                readAdapterFactory::createReadAdapter); // <DataType, Object>
    }

    static ProductionPathProvider<DataType> createProductionPathProvider() {
        final var readAdapterFactory = SharepointListReadAdapterFactory.INSTANCE;
        return readAdapterFactory.createProductionPathProvider();
    }

    @Override
    protected PortObjectSpec[] configure(final PortObjectSpec[] inSpecs,
            final SharepointListReaderNodeParameters params) throws InvalidSettingsException {
        final var credSpec = (CredentialPortObjectSpec) inSpecs[0];
        if (credSpec != null) {
            GraphCredentialUtil.validateCredentialPortObjectSpecOnConfigure(credSpec);
        }

        var config = createMultiTableReadConfig(params);

        if (config.hasTableSpecConfig()) {
            if (config.getTableSpecConfig().getConfigID().isCompatible(config.getConfigID())) {
                return new PortObjectSpec[] { config.getTableSpecConfig().getDataTableSpec() };
            }

            setWarningMessage(
                    "The node configuration changed and the table spec will be recalculated during execution.");
        }

        return null; // NOSONAR, we aren't allowed to do I/O in configure therefore we can't
                     // calculate the output spec
    }

    @Override
    protected PortObject[] execute(final PortObject[] portObjects, final ExecutionContext exec,
            final SharepointListReaderNodeParameters params) throws Exception {

        final var credSpec = ((CredentialPortObject) portObjects[0]).getSpec();

        final var sourceGroup = createSourceGroup(credSpec, params.m_parameters);
        final var config = createMultiTableReadConfig(params);
        return new PortObject[] { m_tableReader.readTable(sourceGroup, config, exec) };
    }

    @Override
    public StreamableOperator createStreamableOperator(final PartitionInfo partitionInfo,
            final PortObjectSpec[] inSpecs, final SharepointListReaderNodeParameters params)
            throws InvalidSettingsException {

        return new StreamableOperator() {
            @Override
            public void runFinal(final PortInput[] inputs, final PortOutput[] outputs, final ExecutionContext exec)
                    throws Exception {

                final var credentialPortObjectSpec = (CredentialPortObjectSpec) ((PortObjectInput) inputs[0])
                        .getPortObject().getSpec();

                final var sourceGroup = createSourceGroup(credentialPortObjectSpec, params.m_parameters);
                final var config = createMultiTableReadConfig(params);
                m_tableReader.fillRowOutput(sourceGroup, config, (RowOutput) outputs[0], exec);
            }
        };
    }

    /**
     * Creates a MultiTableReadConfig from the node parameters.
     */
    private SharepointListReaderMultiTableReadConfig createMultiTableReadConfig(
            final SharepointListReaderNodeParameters params) {
        final var config = new SharepointListReaderMultiTableReadConfig();

        params.saveToConfig(config, m_configId);
        return config;
    }

    private static SourceGroup<SharepointListReadingClient> createSourceGroup(final CredentialPortObjectSpec credSpec,
            final SharepointListReaderParameters params) throws NoSuchCredentialException, IOException {

        final var graphClient = GraphApiUtil.createClient(//
                GraphCredentialUtil.createAuthenticationProvider(credSpec), //
                params.m_timeout.getConnectionTimeoutMillis(), //
                params.m_timeout.getReadTimeoutMillis());

        return new DefaultSourceGroup<>(IGRAPH_SERVICE_CLIENT_SOURCE_GROUP,
                Collections.singleton(new SharepointListReadingClient(graphClient)));
    }

    @Override
    public OutputPortRole[] getOutputPortRoles() {
        return new OutputPortRole[] { OutputPortRole.DISTRIBUTED };
    }

    @Override
    protected void loadValidatedSettingsFrom(final NodeSettingsRO settings) throws InvalidSettingsException {
        super.loadValidatedSettingsFrom(settings);
        m_configId = ConfigIDSerializationUtil.loadID(CFG_ID_KEY, SharepointListReaderConfigSerializer.INSTANCE,
                settings);
    }

    @Override
    protected void loadInternals(final File nodeInternDir, final ExecutionMonitor exec) {
        setWarningMessage("Sharepoint connection no longer available. Please re-execute the node.");
    }

    @Override
    protected void reset() {
        m_tableReader.reset();
    }
}
